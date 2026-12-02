"""Conservative local Marathi OCR. Never infer ownership from plain text proximity."""
import re
import os
import unicodedata
from collections import defaultdict
from statistics import median


def digits(s):
    return unicodedata.normalize('NFKC', str(s or '')).translate(str.maketrans('०१२३४५६७८९','0123456789'))


def compact(s):
    return re.sub(r'[^\w\u0900-\u097f]', '', digits(s)).replace('_','').casefold()


def classify(lines):
    # Specific form headings, not an isolated occurrence of a generic word.
    content = [compact(l['text']) for l in lines if l['confidence'] >= 65]
    def has(*phrases):
        return any(compact(p) in l for p in phrases for l in content)
    seven = has('गाव नमुना सात','गाव नमुना 7','ग्राम नमुना सात','अधिकार अभिलेख पत्रक')
    eight = has('गाव नमुना आठ-अ','गाव नमुना 8-अ','गाव नमुना 8A','गाव नमुना आठ अ','जमाबंदी पत्रक','जमाबादी पत्रक')
    twelve = has('गाव नमुना बारा','गाव नमुना 12','पिकांची नोंदवही')
    if seven and eight or eight and twelve:
        return None
    if seven:
        # Legacy vs modern layout cannot be established by title alone.
        if not (has('गट क्रमांक व उपविभाग') and has('भोगवटादाराचे नाव','खाते क्र')):
            return None
        cat = 'LAND_TYPE_1'
    elif eight:
        cat = 'LAND_TYPE_2'
    elif twelve:
        # Do not classify a potentially mixed page as crop-only from OCR alone.
        return None
    else:
        return None
    # A mixed page may be missed by OCR. All prompts restrict extraction to ownership.
    return dict(category=cat, confidence=None, reason='Local OCR heading + layout',
                contains_namuna12=twelve, namuna12_start_ratio=None,
                registration_evidence='', extraction_method='OCR')


LABELS = {
    'extracted_village_code': r'(?:गाव|मौजे)\s*[:：]?\s*[^\d\n]{0,55}\(\s*(\d{5,8})\s*\)',
    'extracted_survey_number': r'(?:गट|भूमापन|सर्वे)\s*(?:क्रमांक|क्र\.?)\s*(?:व\s*उपविभाग(?:\s*क्रमांक)?)?\s*[:：]?\s*([0-9]+(?:\s*[/\-]\s*[0-9अ-ह]+)*)(?![0-9/])',
    'extracted_khata_number': r'खाते\s*(?:क्रमांक|क्र\.?)\s*[:：]?\s*(\d+)(?!\d)',
}


def header_fields(lines):
    """Only unambiguous labelled header candidates. Not target block proof."""
    result = {}
    for key, pattern in LABELS.items():
        matches = []
        for line in lines:
            for m in re.finditer(pattern, digits(line['text'])):
                value=re.sub(r'\s+', '', m.group(1))
                relevant=[c for w,c in line.get('words',[]) if re.sub(r'\s+','',digits(w)).strip('()[]:')==value]
                matches.append((value,min(relevant) if relevant else line['confidence']))
        if matches and len({v for v, _ in matches}) == 1:
            result[key] = {'value': matches[0][0], 'confidence': max(c for _,c in matches)}
    return result


def read_page(path):
    from PIL import Image, ImageOps
    import pytesseract
    custom = os.getenv('TESSERACT_CMD','').strip().strip('"')
    if custom:
        pytesseract.pytesseract.tesseract_cmd = custom
    with Image.open(path) as im:
        im = ImageOps.autocontrast(im.convert('L'))
        # Bound OCR workload; Vision still receives the full-resolution original.
        side=int(os.getenv('OCR_MAX_IMAGE_SIDE','4200'))
        if max(im.size)>side: im.thumbnail((side,side),Image.Resampling.LANCZOS)
        data = pytesseract.image_to_data(im, lang='mar+eng', config='--psm 6',
                    output_type=pytesseract.Output.DICT, timeout=int(os.getenv('OCR_TIMEOUT_SECONDS','90')))
    groups = defaultdict(list)
    for i, word in enumerate(data['text']):
        if not word.strip():
            continue
        conf = max(0,float(data['conf'][i]))
        group = tuple(data[k][i] for k in ('block_num','par_num','line_num'))
        groups[group].append((word,conf,data['top'][i]))
    lines = [{'text':' '.join(w for w,_,_ in group),
              'confidence':round(median(c for _,c,_ in group),1),
              'words':[(w,c) for w,c,_ in group],
              'y':min(y for _,_,y in group), 'y_pct':round(100*min(y for _,_,y in group)/max(1,im.height),1)} for group in groups.values()]
    return {'classification':classify(lines), 'fields':header_fields(lines), 'lines':lines}
