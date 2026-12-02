"""Sahamati Patra evidence: declared total and independently counted names.
No reference names are ever inserted into the extracted list.
"""
import re
import unicodedata

HEADERS = [
    'Sahamati Applicant Name', 'Sahamati Extracted Co-owner Names',
    'Sahamati Declared Farmer Count', 'Sahamati Extracted Co-owner Count',
    'Sahamati Extracted Farmer Count', 'Sahamati Land Record Farmer Count',
    'Sahamati Farmer Count Match', 'Sahamati Farmer Count Reason',
    'Sahamati Count Source Page',
]


def positive_int(value):
    if type(value) is int:
        return value if value > 0 else None
    if not isinstance(value, str):
        return None
    value = unicodedata.normalize('NFKC', value).strip()
    return int(value) if value.isdecimal() and len(value) <= 9 and int(value) > 0 else None


def code(raw, key):
    v = raw.get(key)
    return v if type(v) is int and v in (-1, 0, 1) else -1


def clean_name(value):
    if not isinstance(value, str):
        return ''
    value = ' '.join(unicodedata.normalize('NFKC', value).split())
    # Reject labels, generic placeholders and signature-only rows, not real names.
    if re.fullmatch(r'(?:farmer\s*name|applicant\s*name|co[- ]?owner\s*name)(?:\s*\d+)?', value, re.I):
        return ''
    if value.casefold() in {'name', 'signature', 'thumbprint', 'unknown', 'unreadable', 'n/a', 'none', 'नाव', 'सही', 'अंगठा', 'अस्पष्ट', 'वाचता येत नाही'}:
        return ''
    if not any(ch.isalpha() for ch in value) or any(ch in value for ch in '?_[]'):
        return ''
    return value


def name_key(value):
    return ''.join(ch for ch in unicodedata.normalize('NFKC',value).casefold()
                   if ch.isalnum() or unicodedata.category(ch).startswith('M'))


def count_evidence(raw, need):
    """Counts only visible names; incomplete lists produce unknown totals.

    Match status: 1 = declared, observed and verified land totals agree;
    0 = confirmed discrepancy; -1 = not enough evidence. No change to the
    existing Tenant Remarks business rules.
    """
    raw = raw if isinstance(raw, dict) else {}
    land_count = positive_int(need.get('sahamati_land_count'))
    applicant = clean_name(raw.get('extracted_applicant_name'))
    declared = positive_int(raw.get('declared_farmer_count_raw'))
    names = []
    seen = set()
    entries = raw.get('extracted_coowner_names')
    complete = code(raw,'coowner_list_complete') == 1 and isinstance(entries,list)
    duplicate = False
    for value in entries if isinstance(entries,list) else []:
        name = clean_name(value)
        if not name:
            complete = False
            continue
        key = name_key(name)
        if applicant and key == name_key(applicant):
            # The applicant is not a consenting OTHER co-owner.
            continue
        if key in seen:
            duplicate = True
            continue
        seen.add(key)
        names.append(name)
    if duplicate:
        # Two people can share a name; do not silently assume a duplicated row.
        complete = False
    readable = code(raw,'readable') == 1 and '_error' not in raw
    coowner_count = len(names) if complete and readable else None
    total = coowner_count + 1 if coowner_count is not None and applicant else None
    valid = code(raw,'is_valid_sahmati') == 1 and readable
    linked = valid and all(code(raw,k)==1 for k in ('survey_match','subdivision_match','village_match')) and need.get('sahamati_land_link_verified') is True and 'village_match' not in need.get('missing_reference_keys',[])
    match = -1
    reasons = []
    if not valid:
        reasons.append('Consent validity/readability not confirmed')
    else:
        if declared is not None and total is not None and declared != total:
            match = 0
            reasons.append('Declared total differs from extracted applicant + co-owners')
        if linked and land_count is not None:
            if declared is not None and declared != land_count:
                match = 0
                reasons.append('Declared total differs from verified land owner count')
            if total is not None and total != land_count:
                match = 0
                reasons.append('Extracted total differs from verified land owner count')
            if match != 0 and declared is not None and total is not None:
                match = 1
                reasons.append('Declared, extracted and verified land counts agree')
        if match == -1:
            if declared is None: reasons.append('Declared count absent or unreadable')
            if total is None: reasons.append('Applicant or complete co-owner list not confirmed')
            if not linked or land_count is None: reasons.append('Verified matching land count unavailable')
    if duplicate: reasons.append('Repeated co-owner name needs review')
    return {'applicant':applicant,'names':names,'declared':declared,'coowner_count':coowner_count,
            'total':total,'land_count':land_count,'match':match,'reason':'; '.join(reasons),
            'declared_raw':raw.get('declared_farmer_count_raw'), 'list_complete':complete,
            'duplicate_name':duplicate}
