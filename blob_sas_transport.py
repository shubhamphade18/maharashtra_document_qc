#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Private Azure Blob image transport for Azure OpenAI.

Creates an individual read-only, time-limited SAS URL for each JPEG image.
Never sends the image as base64 to GPT in the configured blob_sas mode.

Only the pipeline's own unique run namespace is ever deleted. SAS URLs (which
are bearer credentials) must not be printed, saved in Excel, or logged.
"""
from __future__ import annotations

from datetime import datetime, timedelta, timezone
import hashlib
import json
import os
from pathlib import Path
import re
from threading import RLock
from urllib.parse import urlsplit
from uuid import uuid4


class BlobSASTransport:
    def __init__(self, output_dir: Path, expiry_hours: int = 96):
        # The caller MUST run configure_ssl_trust() before constructing this
        # object. Azure SDK azure-core/requests then honors REQUESTS_CA_BUNDLE.
        from azure.storage.blob import BlobServiceClient

        conn = os.getenv('AZURE_STORAGE_CONNECTION_STRING', '').strip().strip('"').strip("'")
        account_url = os.getenv('AZURE_STORAGE_ACCOUNT_URL', '').strip().strip('"').strip("'")
        account_key = os.getenv('AZURE_STORAGE_ACCOUNT_KEY', '').strip().strip('"').strip("'")
        self.container_name = os.getenv('AZURE_CONTAINER_NAME', '').strip()
        if not self.container_name:
            raise ValueError('Set AZURE_CONTAINER_NAME in .env to an existing private container')
        if conn:
            # Named-key SAS generation requires AccountKey, not an account SAS.
            params = dict(item.split('=', 1) for item in conn.split(';') if '=' in item)
            account_key = account_key or params.get('AccountKey', '')
            self.service = BlobServiceClient.from_connection_string(conn)
        elif account_url and account_key:
            self.service = BlobServiceClient(account_url=account_url, credential=account_key)
        else:
            raise ValueError('Set AZURE_STORAGE_CONNECTION_STRING (with AccountKey), '
                             'or AZURE_STORAGE_ACCOUNT_URL and AZURE_STORAGE_ACCOUNT_KEY')
        if not account_key:
            raise ValueError('No storage AccountKey available to sign read-only blob SAS URLs. '
                             'Provide an account-key connection string or AZURE_STORAGE_ACCOUNT_KEY.')
        self.account_key = account_key
        self.account_name = self.service.account_name
        self.expiry_hours = int(expiry_hours)
        if self.expiry_hours < 1:
            raise ValueError('BLOB_SAS_EXPIRY_HOURS must be >= 1')
        endpoint = self.service.get_container_client(self.container_name).url
        if urlsplit(endpoint).scheme.lower() != 'https':
            raise ValueError('Azure Blob endpoint must use HTTPS; non-TLS storage is forbidden')
        prefix = os.getenv('AZURE_BLOB_PREFIX', 'mh-document-qc').strip().strip('/')
        if not prefix or any(seg in ('', '.', '..') for seg in prefix.split('/')) or not re.fullmatch(r'[A-Za-z0-9/_-]+', prefix):
            raise ValueError('AZURE_BLOB_PREFIX must be a safe slash-separated path')
        self.prefix = prefix
        self.output_dir = Path(output_dir)
        self.state_path = self.output_dir / '_state' / 'blob_sas_uploads.json'
        self.state_path.parent.mkdir(parents=True, exist_ok=True)
        self.lock = RLock()
        self._known = set()
        self._verified = set()
        self._load_manifest()

    def _load_manifest(self):
        if self.state_path.exists():
            state = json.loads(self.state_path.read_text(encoding='utf-8'))
            if (state.get('container') != self.container_name or
                state.get('account_name') != self.account_name or
                state.get('prefix') != self.prefix):
                raise ValueError('Azure Blob account/container/prefix changed; use a fresh OUTPUT_DIR')
            self.run_id = state['run_id']
            if not re.fullmatch(r'[0-9a-f]{32}', self.run_id):
                raise ValueError('Invalid persisted Blob run_id')
            self._known = set(state.get('blob_names', []))
        else:
            self.run_id = uuid4().hex
            self._persist()

    def _persist(self):
        # Intentionally contains NO SAS tokens, account keys, or reference names.
        obj = {'run_id': self.run_id, 'container': self.container_name,
               'account_name': self.account_name, 'prefix': self.prefix,
               'blob_names': sorted(self._known)}
        tmp = self.state_path.with_suffix('.json.tmp')
        tmp.write_text(json.dumps(obj, ensure_ascii=False, indent=2), encoding='utf-8')
        tmp.replace(self.state_path)

    def _name(self, image_bytes: bytes) -> str:
        digest = hashlib.sha256(image_bytes).hexdigest()
        return f'{self.prefix}/{self.run_id}/images/{digest}.jpg'

    def url_for(self, image_path: Path) -> str:
        """Ensure JPEG exists in Blob Storage, then return short-lived read SAS.

        No filename, application ID, or farmer name appears in Azure blob paths.
        A new SAS is signed for each new *submission*, not for cached batches.
        """
        from azure.storage.blob import BlobSasPermissions, ContentSettings, generate_blob_sas
        from azure.core.exceptions import ResourceExistsError

        path = Path(image_path)
        data = path.read_bytes()
        if not data.startswith(b'\xff\xd8\xff'):
            raise ValueError(f'Blob SAS transport expects rendered JPEG evidence, got {path.suffix}')
        blob_name = self._name(data)
        with self.lock:
            client = self.service.get_blob_client(self.container_name, blob_name)
            if blob_name not in self._verified:
                # The manifest may survive Azure lifecycle deletion. A new
                # process must confirm that a previously recorded blob exists.
                needs_upload = (blob_name not in self._known or not client.exists())
                if needs_upload:
                    try:
                        client.upload_blob(data, overwrite=False,
                                           content_settings=ContentSettings(content_type='image/jpeg'),
                                           max_concurrency=1)
                    except ResourceExistsError:
                        # Restart after an interrupted successful upload.
                        pass
                self._verified.add(blob_name)
                if blob_name not in self._known:
                    self._known.add(blob_name)
                    self._persist()
        now = datetime.now(timezone.utc)
        sas = generate_blob_sas(
            account_name=self.account_name, container_name=self.container_name,
            blob_name=blob_name, account_key=self.account_key,
            permission=BlobSasPermissions(read=True),
            start=now - timedelta(minutes=15),
            expiry=now + timedelta(hours=self.expiry_hours),
            protocol='https',
        )
        return client.url + '?' + sas

    def cleanup(self) -> int:
        """Opt-in cleanup of uploaded blobs after ALL three stages finish.

        Never call during a pending Azure Batch. Does NOT delete container or any
        data outside this unique run namespace. Keeps records of failed deletes.
        """
        removed = 0
        with self.lock:
            # Validate the COMPLETE deletion set before touching any blob.
            for name in self._known:
                if not name.startswith(f'{self.prefix}/{self.run_id}/images/'):
                    raise ValueError('Refusing to delete blob outside this pipeline run')
            for name in list(self._known):
                self.service.get_blob_client(self.container_name, name).delete_blob(delete_snapshots='include')
                self._known.remove(name)
                self._persist()
                removed += 1
        return removed
