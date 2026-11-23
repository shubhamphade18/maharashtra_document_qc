#!/usr/bin/env python3
"""Offline Blob SAS regression suite; all Azure APIs simulated."""
from __future__ import annotations
import copy
from dataclasses import replace
from pathlib import Path
import json
import os
import sys
from tempfile import TemporaryDirectory
from types import ModuleType, SimpleNamespace
from unittest import TestCase, main
from unittest.mock import patch
from urllib.parse import parse_qs, urlsplit
from PIL import Image

import mh_pipeline as m
from blob_sas_transport import BlobSASTransport


class FakeBlob:
    def __init__(self, storage, name):
        self.storage = storage
        self.name = name
        self.url = 'https://fakeaccount.blob.core.windows.net/mh-qc-images/' + name

    def exists(self):
        return self.name in self.storage

    def upload_blob(self, data, overwrite=False, content_settings=None, max_concurrency=1):
        if self.name in self.storage:
            raise FakeResourceExistsError()
        if content_settings.content_type != 'image/jpeg':
            raise ValueError('Missing JPEG mime')
        self.storage[self.name] = data

    def delete_blob(self, delete_snapshots=None):
        del self.storage[self.name]


class FakeService:
    blobs = {}

    def __init__(self, account_url=None, credential=None):
        self.account_name = 'fakeaccount'

    @classmethod
    def from_connection_string(cls, connection_string):
        if 'AccountKey=' not in connection_string:
            raise ValueError('No account key')
        return cls()

    def get_container_client(self, name):
        return SimpleNamespace(url='https://fakeaccount.blob.core.windows.net/' + name)

    def get_blob_client(self, container, name):
        return FakeBlob(self.blobs, name)


class FakeResourceExistsError(Exception):
    pass


class FakeBlobSasPermissions:
    def __init__(self, read=False, write=False, delete=False, list=False):
        assert read is True and write is False and delete is False and list is False
        self.read = read


def fake_generate_blob_sas(**kwargs):
    assert kwargs['permission'].read is True
    assert kwargs['expiry'] > kwargs['start']
    assert kwargs['protocol'] == 'https'
    assert kwargs['account_name'] == 'fakeaccount'
    assert kwargs['account_key'] == 'ZmFrZQ=='
    return 'sv=2023-11-03&sp=r&sig=FAKE_REDACTED_TEST_SIGNATURE'


class FakeContentSettings:
    def __init__(self, content_type):
        self.content_type = content_type


def fake_azure_modules():
    azure = ModuleType('azure'); azure.__path__ = []
    storage = ModuleType('azure.storage'); storage.__path__ = []
    blob = ModuleType('azure.storage.blob')
    blob.BlobServiceClient = FakeService
    blob.BlobSasPermissions = FakeBlobSasPermissions
    blob.generate_blob_sas = fake_generate_blob_sas
    blob.ContentSettings = FakeContentSettings
    core = ModuleType('azure.core'); core.__path__ = []
    exceptions = ModuleType('azure.core.exceptions')
    exceptions.ResourceExistsError = FakeResourceExistsError
    return {'azure': azure, 'azure.storage': storage, 'azure.storage.blob': blob,
            'azure.core': core, 'azure.core.exceptions': exceptions}


class SASOfflineTests(TestCase):
    def setUp(self):
        self.tmp = TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)
        self.patchenv = patch.dict(os.environ, {
            'AZURE_STORAGE_CONNECTION_STRING':
                'DefaultEndpointsProtocol=https;AccountName=fakeaccount;AccountKey=ZmFrZQ==;EndpointSuffix=core.windows.net',
            'AZURE_CONTAINER_NAME': 'mh-qc-images', 'AZURE_BLOB_PREFIX': 'mh-document-qc'}, clear=False)
        self.patchenv.start(); self.addCleanup(self.patchenv.stop)
        self.patchaz = patch.dict(sys.modules, fake_azure_modules())
        self.patchaz.start(); self.addCleanup(self.patchaz.stop)
        FakeService.blobs = {}
        self.image = self.root / 'sample 123456789012345678.jpg'
        Image.new('RGB', (48, 48), 'white').save(self.image, 'JPEG')
        self.config = m.Config(Path('.'), Path('.'), self.root, 'online', 20, 30_000_000,
            1800, 2, 'INSURED_LE_LAND', 'test-deployment', '', '', '', '', True)

    def test_blob_upload_read_only_sas_and_manifest(self):
        tr = BlobSASTransport(self.root)
        url = tr.url_for(self.image)
        self.assertTrue(url.startswith('https://fakeaccount.blob.core.windows.net/'))
        self.assertEqual(parse_qs(urlsplit(url).query)['sp'], ['r'])
        self.assertNotIn('123456789012345678', url)
        self.assertNotIn('sample ', url)
        self.assertEqual(len(FakeService.blobs), 1)
        data = json.loads(tr.state_path.read_text())
        self.assertNotIn('sig=', json.dumps(data))
        self.assertNotIn('ZmFrZQ==', json.dumps(data))
        # Same image in another stage does not upload a duplicate.
        tr.url_for(self.image)
        self.assertEqual(len(FakeService.blobs), 1)
        self.assertEqual(tr.cleanup(), 1)
        self.assertEqual(len(FakeService.blobs), 0)

    def test_restart_reuses_run_namespace(self):
        tr = BlobSASTransport(self.root)
        first = tr.url_for(self.image)
        new = BlobSASTransport(self.root)
        second = new.url_for(self.image)
        self.assertEqual(urlsplit(first).path, urlsplit(second).path)
        self.assertEqual(len(FakeService.blobs), 1)

    def test_all_messages_resolve_to_blob_sas_not_base64(self):
        tr = BlobSASTransport(self.root)
        cfg = replace(self.config, image_transport='blob_sas')
        task = {'id':'test-task', 'messages':m.messages('sys', 'prompt', [m.image_part(self.image), m.image_part(self.image)])}
        before = copy.deepcopy(task)
        value = m.prepare_task_request(task, cfg.deployment, cfg, tr)
        imgs = value['messages'][1]['content'][1:]
        self.assertEqual(len(imgs), 2)
        self.assertTrue(all(item['image_url']['url'].startswith('https://') for item in imgs))
        self.assertNotIn('base64', json.dumps(value))
        self.assertEqual(before, task, 'Must not mutate cached input task references')
        self.assertEqual(len(FakeService.blobs), 1)

    def test_inline_base64_is_explicit_only(self):
        cfg = replace(self.config, image_transport='inline_base64')
        task = {'id':'x', 'messages':m.messages('sys', 'prompt', [m.image_part(self.image)])}
        value = m.prepare_task_request(task, 'test-deployment', cfg, None)
        self.assertTrue(value['messages'][1]['content'][1]['image_url']['url'].startswith('data:image/jpeg;base64,'))

    def test_fails_closed_when_upload_fails(self):
        cfg = replace(self.config, image_transport='blob_sas')
        task = {'id':'x', 'messages':m.messages('sys', 'prompt', [m.image_part(self.image)])}
        class Fail:
            def url_for(self, path):
                raise PermissionError('Azure Storage denied')
        with self.assertRaises(PermissionError):
            m.prepare_task_request(task, 'test', cfg, Fail())

    def test_sas_not_part_of_stage_fingerprint(self):
        cfg = replace(self.config, image_transport='blob_sas')
        task = {'id':'x', 'messages':m.messages('sys', 'prompt', [m.image_part(self.image)])}
        fp = m.fingerprint_tasks([task], cfg, 1)
        tr = BlobSASTransport(self.root)
        m.prepare_task_request(task, 'test', cfg, tr)
        self.assertEqual(fp, m.fingerprint_tasks([task], cfg, 1))

    def test_batch_submission_resumes_without_refreshing_sas(self):
        cfg = replace(self.config, mode='azure_batch', batch_deployment='batch', image_transport='blob_sas')
        task = {'id':'d|mytest', 'messages':m.messages('sys', 'prompt', [m.image_part(self.image)])}
        state_dir = self.root / '_state'; state_dir.mkdir(exist_ok=True)
        fingerprint = m.fingerprint_tasks([task], cfg, 1)
        class Client:
            file_payload = None
            calls = 0
            files = None
            batches = None
            def __init__(self):
                self.files = self
                self.batches = self
            def create(self, **kw):
                if 'file' in kw:
                    self.file_payload = kw['file'].read().decode('utf-8')
                    return SimpleNamespace(id='file123')
                self.calls += 1
                return SimpleNamespace(id='batch123', status='in_progress')
            def retrieve(self, id):
                return SimpleNamespace(id=id, status='in_progress')
        client = Client()
        tr = BlobSASTransport(self.root)
        result = m.complete_azure_batch(client, [task], cfg, 1, state_dir, fingerprint, False, tr)
        self.assertIsNone(result)
        self.assertEqual(client.calls, 1)
        self.assertFalse((state_dir / 'stage1_requests.jsonl').exists())
        self.assertTrue((state_dir / 'stage1_batch_state.json').exists())
        line = json.loads(client.file_payload.strip())
        sas_url = line['body']['messages'][1]['content'][1]['image_url']['url']
        self.assertTrue(sas_url.startswith('https://'))
        self.assertIn('sp=r', sas_url)
        # Simulate process restart: submitted batch can be polled without an
        # instantiated Blob client (old SAS URL is already in Batch input).
        result = m.complete_azure_batch(client, [task], cfg, 1, state_dir, fingerprint, False, None)
        self.assertIsNone(result)
        self.assertEqual(client.calls, 1)

    def test_delete_only_own_run(self):
        tr = BlobSASTransport(self.root)
        tr.url_for(self.image)
        tr._known.add('unrelated-data/other-customer.jpg')
        with self.assertRaises(ValueError):
            tr.cleanup()


if __name__ == '__main__':
    main()
