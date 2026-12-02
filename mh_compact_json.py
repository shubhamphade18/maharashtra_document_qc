"""Compact GPT wire schema; expand indispensable checks only in Python memory.

Y/N/U mean yes/no/unknown. Strict length and alphabet prevent a malformed
vector from being partially interpreted as a positive verification.
"""
LAND_KINDS = {'LAND_TYPE_1', 'LAND_TYPE_2', 'LAND_TYPE_3'}
BANK_KINDS = {'PASSBOOK', 'BLANK_CHEQUE', 'BANK_STATEMENT'}
LAND_CHECKS = ('readable','target_row_confirmed','name_match','common_keyword_near_target','is_handwritten','has_official_stamp')
BANK_CHECKS = ('readable','name_match','bank_match','is_handwritten','has_bank_seal')
GEO_CHECKS = ('readable','is_geo_crop_photo','crop_visible','crop_identifiable','crop_match','crop_present_on_land')
SAHMATI_CHECKS = ('is_valid_sahmati','readable','names_match','village_match','survey_match','subdivision_match','area_match')
TENANT_CHECKS = ('is_registered','readable','tenant_name_match','owner_name_match','village_match','survey_match','subdivision_match','area_match')
LAND_KEYS = ('actual_document_type','document_quality_score','extracted_village_name','extracted_village_code','extracted_survey_number','extracted_khata_number','extracted_farmer_names','owner_list_complete','farmer_count','extracted_area_raw','checks')
BANK_KEYS = ('extracted_account_number','extracted_ifsc','extracted_bank_name','extracted_holder_names','checks')
GEO_KEYS = ('latitude','longitude','checks')
SAHMATI_KEYS = ('extracted_applicant_name','declared_farmer_count_raw','extracted_coowner_names','coowner_list_complete','checks')
DETECTION_KEYS = ('category','confidence','contains_namuna12','namuna12_start_ratio')


def schema(kind):
    if kind in LAND_KINDS: return LAND_KEYS, LAND_CHECKS
    if kind in BANK_KINDS: return BANK_KEYS, BANK_CHECKS
    if kind == 'GEO_IMAGE': return GEO_KEYS, GEO_CHECKS
    if kind == 'SAHMATI': return SAHMATI_KEYS, SAHMATI_CHECKS
    if kind == 'REGISTERED_TENANT': return ('checks',), TENANT_CHECKS
    if kind == 'DETECTION': return DETECTION_KEYS, ()
    return (), ()


def compact_result(kind, raw):
    """Store only requested wire fields; discard unsolicited GPT narratives."""
    if '_error' in raw: return {'_error': raw['_error']}
    keys, _ = schema(kind)
    return {k:raw[k] for k in keys if k in raw}


def expand_result(kind, raw):
    """Expand transient flags consumed by unchanged QC business functions."""
    obj = dict(raw)
    if '_error' in obj: return obj
    _, checks = schema(kind)
    if checks:
        code = obj.pop('checks', None)
        valid = isinstance(code,str) and len(code)==len(checks) and all(c in 'YNU' for c in code)
        obj.update({k:({'Y':1,'N':0,'U':-1}[c] if valid else -1)
                    for k,c in zip(checks, code if valid else 'U'*len(checks))})
    def presence(key):
        v = raw.get(key)
        if isinstance(v,str):
            return 1 if v.strip() else 0
        if type(v) in (int,float): return 1
        return -1
    if kind in LAND_KINDS:
        # Missing completeness cannot validate a partial owner list.
        obj.setdefault('owner_list_complete', -1)
        obj['common_land'] = obj['common_keyword_near_target']
        obj['area_mentioned'] = presence('extracted_area_raw')
        obj['area_readable'] = obj['area_mentioned']
    elif kind in BANK_KINDS:
        obj['account_mentioned'] = presence('extracted_account_number')
        obj['ifsc_mentioned'] = presence('extracted_ifsc')
    elif kind == 'GEO_IMAGE':
        for key in ('latitude','longitude'):
            obj[key+'_mentioned'] = presence(key)
            v = raw.get(key)
            obj[key+'_readable'] = 1 if type(v) in (int,float) else (0 if v=='' else -1)
    return obj
