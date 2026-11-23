#!/usr/bin/env python3
"""Offline test: no Azure API calls, no fabricated actual QC results."""
import unittest
from dataclasses import replace
from pathlib import Path
from tempfile import TemporaryDirectory

import mh_pipeline as m


class PipelineTests(unittest.TestCase):
    def test_marathi_area(self):
        self.assertEqual(m.area_decimal('०.४९.५०'), m.Decimal('0.495'))
        self.assertEqual(m.area_decimal('१.३४.००'), m.Decimal('1.34'))
        self.assertEqual(m.area_decimal('१.०४.००'), m.Decimal('1.04'))
        self.assertIsNone(m.area_decimal('not a number'))

    def reference(self, insured='0.4'):
        fields = {'Farmer Name': 'Sita Ram Patil', 'Land Survey Number': '185',
                  'Land SubDivision Number': '751', 'Crop Village Name': 'Sangavi',
                  'Area Insured': insured}
        return m.Reference('111111111111111111111', [], fields)

    def conf(self):
        return m.Config(Path('.'), Path('.'), Path('.'), 'online', 20, 30_000_000,
                1800, 2, 'INSURED_LE_LAND', 'gpt-5.4-mini', '', '', '', '', True)

    def valid_extract(self):
        return {'readable': True, 'target_row_confirmed': True,
                'extracted_farmer_names': ['सीता राम पाटील', 'राम पाटील'],
                'farmer_count': 2, 'extracted_survey': '१८५',
                'extracted_subdivision': '७५१', 'extracted_village': 'सांगवी',
                'extracted_area_raw': '१.००.००', 'name_match': True,
                'survey_match': True, 'subdivision_match': True,
                'village_match': True, 'common_keyword_near_target': True,
                'common_land': True, 'evidence': 'Target row confirmed'}

    def test_numeric_identifier_crosscheck(self):
        self.assertTrue(m.exact_number_identifier('१८५/१', '185-01'))
        self.assertFalse(m.exact_number_identifier('185/1', '185/2'))
        self.assertFalse(m.exact_number_identifier('185', '185/1'))

    def test_shared_land_area_per_farmer(self):
        good = m.land_result(self.valid_extract(), self.reference('0.4'), self.conf())
        self.assertEqual(good['remark'], 'Common land found for multiple farmers')
        self.assertTrue(good['shared'])
        over = m.land_result(self.valid_extract(), self.reference('0.6'), self.conf())
        self.assertEqual(over['remark'], 'Over Insurance')
        self.assertEqual(over['area_numeric'], m.Decimal('1'))

    def test_no_false_approval_if_target_missing(self):
        item = self.valid_extract()
        item['target_row_confirmed'] = False
        self.assertNotEqual(m.land_result(item, self.reference(), self.conf())['remark'], 'All OK')
        item = self.valid_extract()
        item['extracted_farmer_names'] = []
        self.assertNotEqual(m.land_result(item, self.reference(), self.conf())['remark'], 'All OK')

    def test_tenant_missing_exact_messages(self):
        self.assertEqual(m.tenant_remark('a', {}, {'a': {'kind': 'SAHMATI', 'candidate_pages': []}})[0],
                         'Common land Found - Register Tenant Not Upload')
        self.assertEqual(m.tenant_remark('a', {}, {'a': {'kind': 'REGISTERED_TENANT', 'candidate_pages': []}})[0],
                         'Register Tenant Not Upload')
        self.assertEqual(m.tenant_remark('a', {}, {'a': {'kind': 'REGISTERED_TENANT', 'candidate_pages': [],
                                                      'other_tenant_uploaded': True}})[0],
                         'Registered Tenant required')

    def test_ssl_no_missing_trust_bundle(self):
        import os
        from ssl_trust import configure_ssl_trust
        old = os.environ.get('CORPORATE_CA_BUNDLE')
        try:
            os.environ['CORPORATE_CA_BUNDLE'] = 'not-an-existing-certificate.pem'
            with self.assertRaises(FileNotFoundError):
                configure_ssl_trust()
        finally:
            if old is None:
                os.environ.pop('CORPORATE_CA_BUNDLE', None)
            else:
                os.environ['CORPORATE_CA_BUNDLE'] = old


if __name__ == '__main__':
    unittest.main()
