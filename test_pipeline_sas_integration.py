#!/usr/bin/env python3
"""Entire 3-stage QC pipeline through fake Blob SAS and fake GPT; no network."""
from __future__ import annotations
from argparse import Namespace
from io import BytesIO
import json
import logging
import os
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from unittest import TestCase, main
from unittest.mock import patch
from urllib.parse import urlsplit

from PIL import Image
from openpyxl import Workbook, load_workbook
import mh_pipeline as mh
from test_blob_sas_offline import FakeService, fake_azure_modules
import sys


class FakeOpenAI:
    def __init__(self):
        self.requests = []
        self.chat = SimpleNamespace(completions=self)

    def create(self, **kwargs):
        self.requests.append(kwargs)
        system = kwargs['messages'][0]['content']
        parts = kwargs['messages'][1]['content']
        urls = [p['image_url']['url'] for p in parts if p.get('type') == 'image_url']
        assert urls and all(url.startswith('https://') for url in urls)
        assert all('data:' not in url for url in urls)
        if 'page-level document classifier' in system:
            blob_name = urlsplit(urls[0]).path.split('/mh-qc-images/', 1)[1]
            with Image.open(BytesIO(FakeService.blobs[blob_name])) as im:
                pixel = im.getpixel((im.width//2, im.height//2))
            category = 'SAHMATI' if pixel[1] > pixel[0] + 50 else 'LAND_TYPE_1'
            result = {'category': category, 'confidence': 0.99,
                      'reason':'visual fake', 'contains_namuna12': False,
                      'namuna12_start_ratio':None, 'registration_evidence':''}
        elif 'joint-owner consent QC' in system:
            result = {'is_valid_sahmati':True, 'readable':True,
                'names_match':True,'village_match':True, 'survey_match':True,
                'subdivision_match':True, 'area_match':True,
                'extracted_names':['सीता राम पाटील','राम पाटील'], 'evidence':'synthetic test'}
        elif 'target ownership/survey row' in system:
            result = {'readable':True, 'target_row_confirmed':True,
                'extracted_farmer_names':['सीता राम पाटील','राम पाटील'],
                'farmer_count':2, 'extracted_survey':'१८५',
                'extracted_subdivision':'७५१', 'extracted_village':'सांगवी',
                'extracted_area_raw':'१.००.००', 'name_match':True,
                'survey_match':True, 'subdivision_match':True,
                'village_match':True, 'common_keyword_near_target':True,
                'common_land':True, 'evidence':'synthetic test'}
        else:
            raise AssertionError('Unexpected GPT prompt: ' + system[:90])
        return SimpleNamespace(choices=[SimpleNamespace(message=SimpleNamespace(
            content=json.dumps(result, ensure_ascii=False)))])


class EntireFlowTests(TestCase):
    def test_three_stages_with_blob_sas(self):
        with TemporaryDirectory() as tmp:
            root = Path(tmp)
            files = root / 'input'; files.mkdir()
            output = root / 'output'
            app = '12345678901234567890'
            Image.new('RGB', (600, 900), (235, 235, 235)).save(files / f'{app}_land.jpg', 'JPEG')
            Image.new('RGB', (600, 900), (35, 210, 35)).save(files / f'{app}_sahmati.jpg', 'JPEG')
            wb = Workbook(); ws = wb.active
            ws.append(['Application ID', 'Farmer Name', 'Land Survey Number',
                       'Land SubDivision Number', 'Crop Village Name', 'Area Insured'])
            ws.append([app, 'Sita Ram Patil', '185', '751', 'Sangavi', 0.4])
            xlsx = root / 'reference.xlsx'
            try:
                wb.save(xlsx)
            finally:
                wb.close()
            FakeService.blobs = {}
            fake = FakeOpenAI()
            env = {
                'IMAGE_TRANSPORT': 'blob_sas', 'AZURE_BLOB_PREFIX': 'mh-document-qc',
                'AZURE_CONTAINER_NAME': 'mh-qc-images', 'BLOB_SAS_EXPIRY_HOURS': '96',
                'CORPORATE_CA_BUNDLE': '', 'PROCESSING_MODE':'online',
                'AZURE_STORAGE_CONNECTION_STRING':
                    'DefaultEndpointsProtocol=https;AccountName=fakeaccount;AccountKey=ZmFrZQ==;EndpointSuffix=core.windows.net',
            }
            args = Namespace(input=str(files), reference=str(xlsx), output=str(output),
                 mode='online', wait=False, inventory_only=False, force=False, verbose=False)
            with patch.dict(os.environ, env, clear=False), patch.dict(sys.modules, fake_azure_modules()), \
                 patch.object(mh, 'client_for', return_value=fake), patch.object(mh, 'ocr_words', return_value=[]):
                result = mh.run(args)
            self.assertEqual(result, 0)
            self.assertEqual(len(fake.requests), 4)  # 2 classification, 1 crop, 1 consent
            self.assertTrue((output / 'Detected_Documents.xlsx').exists())
            final = output / 'Maharashtra_QC_Decision.xlsx'
            self.assertTrue(final.exists())
            final_wb = load_workbook(final, read_only=True, data_only=True)
            try:
                ws = final_wb.active
                headers = [c.value for c in ws[1]]
                row = [c.value for c in ws[2]]
            finally:
                final_wb.close()
            self.assertEqual(row[headers.index('Land record Qc')], 'Common land found for multiple farmers')
            self.assertEqual(row[headers.index('Tenant Remarks')], 'All OK')
            self.assertEqual(row[headers.index('Extracted Area Numeric')], 1)
            self.assertEqual(row[headers.index('Extracted Farmer Count')], 2)
            self.assertGreaterEqual(len(FakeService.blobs), 3)
            # Newly generated Batch JSONL and Excel exports must NOT contain SAS bearer URLs.
            self.assertNotIn('sig=', json.dumps([row, headers]))
            self.assertIn('blob_names', (output / '_state/blob_sas_uploads.json').read_text())

if __name__ == '__main__':
    main()
