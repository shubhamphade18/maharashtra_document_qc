#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Maharashtra PMFBY document intelligence: 3 strictly ordered GPT stages.

1 detection (document content, not filename); 2 Land+Bank+Geo extraction/QC;
3 dependent Sahmati or registered-tenant QC. Writes exactly two Excel outputs.
Images travel via read-only Azure Blob SAS URLs by default (never inline base64).

Modes: online (three stage-ordered groups of immediate calls) or azure_batch
(actual 24-hour Azure Batch API; resumable across repeated script invocations).
Always validates TLS; see ssl_trust.py. No private keys or API credentials embedded.
"""
from __future__ import annotations

import argparse
import base64
import copy
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
import hashlib
import io
import json
import logging
import os
from pathlib import Path
import re
import sys
import time
import unicodedata
import zipfile

from dotenv import load_dotenv
from PIL import Image, ImageOps
import pymupdf
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# SSL MUST be configured before a network client (OpenAI, httpx, Azure) starts.
HERE = Path(__file__).resolve().parent
load_dotenv(HERE / '.env', override=False)
from ssl_trust import configure_ssl_trust, httpx_verify
from mh_source_crop_geometry import Doc, Page, Word, select_land_strips, stack_strips
from blob_sas_transport import BlobSASTransport

LOG = logging.getLogger('mh_qc')
LAND = {'LAND_TYPE_1', 'LAND_TYPE_2', 'LAND_TYPE_3'}
BANK = {'PASSBOOK', 'BLANK_CHEQUE', 'BANK_STATEMENT'}
EXTRACT_CATS = LAND | BANK | {'GEO_IMAGE'}
CATS = sorted(EXTRACT_CATS | {'REGISTERED_TENANT', 'OTHER_TENANT', 'SAHMATI', 'NAMUNA_12', 'SOWING', 'AADHAAR', 'OTHER'})
FINAL_HEADERS = [
    'Land record Qc', 'Tenant Remarks', 'Passbook Remarks',
    'Geo tagging related flagging', 'latitude', 'longitude',
    'Extracted Farmer Names', 'Extracted Area', 'Extracted Farmer Count',
    'Extracted Area Numeric',
]
DETECTION_HEADERS = [
    'Application ID', 'Document Path Inside ZIP', 'Page Number', 'Document Category',
    'Document Type', 'Confidence', 'Eligible For Land Extraction', 'Contains Namuna 12',
    'Namuna 12 Boundary Ratio', 'Classification Evidence', 'Page Preview Path', 'Error',
]
EVIDENCE_HEADERS = [
    'Application ID', 'Stage', 'Page Key', 'Category', 'Crop Method',
    'Target Row Geometry Verified', 'Extracted Survey', 'Extracted Subdivision',
    'Extracted Village', 'Land Area Raw', 'Decision Reason', 'Error',
]


@dataclass(frozen=True)
class SourceDoc:
    application: str
    logical_path: str
    content: bytes
    digest: str
    extension: str


@dataclass
class Reference:
    application: str
    original: list
    fields: dict


@dataclass
class PageData:
    key: str
    application: str
    doc: SourceDoc
    number: int
    image_path: Path
    native_text: str


@dataclass(frozen=True)
class Config:
    input_path: Path
    reference: Path
    output: Path
    mode: str
    max_pages: int
    max_doc_bytes: int
    max_image_side: int
    max_workers: int
    area_rule: str
    deployment: str
    batch_deployment: str
    endpoint: str
    api_key: str
    api_version: str
    save_crops: bool
    image_transport: str = 'blob_sas'
    blob_sas_expiry_hours: int = 96
    delete_uploaded_blobs: bool = False


def env_path(key: str, default: str = '') -> Path:
    s = os.getenv(key, default).strip().strip('"').strip("'")
    return Path(os.path.expandvars(s)).expanduser() if s else Path('')


def config_from_args(args) -> Config:
    if not args.input and not os.getenv('INPUT_ZIP_FOLDER', '').strip():
        raise ValueError('Set INPUT_ZIP_FOLDER in .env or pass --input')
    if not args.reference and not os.getenv('REFERENCE_EXCEL', '').strip():
        raise ValueError('Set REFERENCE_EXCEL in .env or pass --reference')
    inp = Path(args.input).expanduser() if args.input else env_path('INPUT_ZIP_FOLDER')
    ref = Path(args.reference).expanduser() if args.reference else env_path('REFERENCE_EXCEL')
    out = Path(args.output).expanduser() if args.output else env_path('OUTPUT_DIR', str(HERE / 'output'))
    mode = args.mode or os.getenv('PROCESSING_MODE', 'online')
    rule = os.getenv('AREA_RULE', 'INSURED_LE_LAND').upper()
    if rule not in {'INSURED_LE_LAND', 'INSURED_GE_LAND'}:
        raise ValueError('AREA_RULE must be INSURED_LE_LAND or INSURED_GE_LAND')
    if mode not in {'online', 'azure_batch'}:
        raise ValueError('--mode must be online or azure_batch')
    image_transport = os.getenv('IMAGE_TRANSPORT', 'blob_sas').strip().lower()
    if image_transport not in {'blob_sas', 'inline_base64'}:
        raise ValueError('IMAGE_TRANSPORT must be blob_sas or inline_base64')
    sas_hours = int(os.getenv('BLOB_SAS_EXPIRY_HOURS', '96'))
    if image_transport == 'blob_sas' and mode == 'azure_batch' and sas_hours < 48:
        raise ValueError('BLOB_SAS_EXPIRY_HOURS must be >=48 for Azure Batch jobs')
    if not inp.exists():
        raise FileNotFoundError(f'Input folder or ZIP missing: {inp}; set INPUT_ZIP_FOLDER or --input')
    if not ref.is_file():
        raise FileNotFoundError(f'Reference Excel missing: {ref}; set REFERENCE_EXCEL or --reference')
    return Config(
        inp, ref, out, mode,
        max(1, int(os.getenv('MAX_PAGES_PER_PDF', '20'))),
        max(1, int(os.getenv('MAX_DOCUMENT_MB', '30'))) * 1024 * 1024,
        max(700, int(os.getenv('MAX_IMAGE_SIDE', '2600'))),
        max(1, int(os.getenv('MAX_WORKERS', '2'))), rule,
        os.getenv('AZURE_OPENAI_DEPLOYMENT', 'gpt-5.4-mini').strip(),
        os.getenv('AZURE_OPENAI_BATCH_DEPLOYMENT_NAME', '').strip(),
        os.getenv('AZURE_OPENAI_ENDPOINT', '').strip(),
        os.getenv('AZURE_OPENAI_API_KEY', '').strip(),
        os.getenv('AZURE_OPENAI_API_VERSION', '2025-04-01-preview').strip(),
        os.getenv('SAVE_CROP_PREVIEWS', 'true').lower() in {'1', 'yes', 'true'},
        image_transport, sas_hours,
        os.getenv('DELETE_UPLOADED_BLOBS_AFTER_QC', 'false').lower() in {'1', 'yes', 'true'},
    )


def txt(value) -> str:
    return '' if value is None else str(value).strip()


def to_latin_digits(value) -> str:
    out = []
    for ch in unicodedata.normalize('NFKC', txt(value)):
        try:
            out.append(str(unicodedata.decimal(ch)))
        except (TypeError, ValueError):
            out.append(ch)
    return ''.join(out)


def norm_id(v) -> str:
    if isinstance(v, int):
        return str(v)
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return re.sub(r'\s+', '', to_latin_digits(v)).strip()


def area_decimal(raw) -> Decimal | None:
    """Marathi h.a.s / decimal: ०.४९.५०=>0.495; १.३४.००=>1.34.

    The third field represents a hundredth of an are (1/10,000 hectare).
    A two-piece input follows standard decimal notation, not h.a.s notation.
    """
    if raw is None or isinstance(raw, bool):
        return None
    s = to_latin_digits(raw).strip().replace(',', '.')
    s = re.sub(r'\s+', '', s)
    if not s:
        return None
    if re.fullmatch(r'\d+\.\d{1,2}\.\d{1,2}', s):
        a, b, c = s.split('.')
        return Decimal(a) + Decimal(b) / 100 + Decimal(c) / 10000
    if re.fullmatch(r'\d+(?:\.\d+)?', s):
        try:
            return Decimal(s)
        except InvalidOperation:
            return None
    return None


# Evidence-based normalisation. These are independent checks against GPT's booleans.
# Do not use them to assign an unverified document to the wrong farmer/survey.
_DEV_CONSONANTS = {
    'क':'k','ख':'kh','ग':'g','घ':'gh','ङ':'ng','च':'ch','छ':'chh','ज':'j','झ':'jh',
    'ञ':'ny','ट':'t','ठ':'th','ड':'d','ढ':'dh','ण':'n','त':'t','थ':'th',
    'द':'d','ध':'dh','न':'n','प':'p','फ':'ph','ब':'b','भ':'bh','म':'m',
    'य':'y','र':'r','ल':'l','व':'v','श':'sh','ष':'sh','स':'s','ह':'h',
    'ळ':'l','क्ष':'ksh','ज्ञ':'gy',
}
_DEV_VOWELS = {'अ':'a','आ':'aa','इ':'i','ई':'ee','उ':'u','ऊ':'oo','ऋ':'ri',
               'ए':'e','ऐ':'ai','ओ':'o','औ':'au'}
_DEV_MATRAS = {'ा':'aa','ि':'i','ी':'ee','ु':'u','ू':'oo','ृ':'ri','े':'e',
               'ै':'ai','ो':'o','ौ':'au','ॅ':'e','ॉ':'o'}


def _romanize_devanagari(value: str) -> str:
    value = unicodedata.normalize('NFC', txt(value))
    output = []
    i = 0
    while i < len(value):
        ch = value[i]
        if ch in _DEV_CONSONANTS:
            next_ch = value[i+1] if i+1 < len(value) else ''
            if next_ch == '्':
                output.append(_DEV_CONSONANTS[ch]); i += 2; continue
            if next_ch in _DEV_MATRAS:
                output.append(_DEV_CONSONANTS[ch] + _DEV_MATRAS[next_ch]); i += 2; continue
            # Final schwa commonly disappears in Marathi, but vowels are ignored
            # for phonetic comparisons so neither case changes the match.
            output.append(_DEV_CONSONANTS[ch] + 'a')
        elif ch in _DEV_VOWELS:
            output.append(_DEV_VOWELS[ch])
        elif ch in {'ं','ँ','ङ'}:
            output.append('n')
        elif ch in {'ः'}:
            output.append('h')
        elif ch in {'़','्'}:
            pass
        else:
            output.append(ch)
        i += 1
    return ''.join(output)


def phonetic_key(value: str) -> str:
    text = _romanize_devanagari(value).lower()
    text = text.replace('ph', 'f').replace('w','v').replace('q','k')
    # English/Marathi vowel and aspiration variations: Gita=गीता, Mahale=माले.
    return re.sub(r'[^b-df-hj-np-tv-z]', '', text).replace('h','')


def villages_equivalent(a: str, b: str) -> bool:
    x, y = phonetic_key(a), phonetic_key(b)
    return bool(x and y and x == y)


def people_equivalent(reference: str, candidate: str) -> bool:
    def keys(s):
        return [phonetic_key(t) for t in re.split(r'\s+', txt(s)) if phonetic_key(t)]
    a, b = keys(reference), keys(candidate)
    if not a or not b:
        return False
    if len(a) >= 2:
        # Full name, allowing reorder but not ignoring conflicting family tokens.
        return len(a) == len(b) and sorted(a) == sorted(b)
    return len(b) == 1 and a == b


def header_village_from_evidence(obj: dict) -> str:
    # Only the explicit गाव label is usable evidence. 'शिरपूर' can be the taluka;
    # never promote unlabelled place names into the village field.
    text = txt(obj.get('evidence')) + ' ' + txt(obj.get('qc_assessment'))
    m = re.search(r'(?:गाव|गांव)\s*[:：=]\s*([\u0900-\u097f]{2,40})', text)
    return m.group(1).strip() if m else ''


def target_area_from_native(native_text: str, ref: Reference, category: str) -> str:
    """Return only a compound area printed close below an exact target account row.

    This handles PDFs with corrupted Marathi fonts but preserved numeric cells.
    Never use overall totals, आकार assessment columns or a random visible area.
    """
    # Per supplied template: Type 1 has खाते क्र mapped to Survey, while Types
    # 2/3 have खाते क्र mapped to SubDivision.
    f = ref.fields
    target = norm_id(f.get('Land Survey Number' if category == 'LAND_TYPE_1'
                           else 'Land SubDivision Number'))
    if not re.fullmatch(r'\d{1,8}', target):
        return ''
    lines = [v.strip() for v in (native_text or '').splitlines()]
    for i, line in enumerate(lines):
        if line != target:
            continue
        # Exact number at the beginning of a record, followed by owner text,
        # then the printed H.A.S area in the same record block.
        for line2 in lines[i+1:i+7]:
            if re.fullmatch(r'\d{1,8}', line2):
                break
            if re.fullmatch(r'\d{1,4}\.\d{2}\.\d{2}', line2):
                return line2
    return ''


def inferred_land_page(page: PageData, detection: dict) -> bool:
    if detection.get('category') in LAND | {'NAMUNA_12'}:
        return True
    # Strong positive evidence from the classifier, even if it returned OTHER.
    # Filename is a *presence hint*, never proof of acceptable ownership content.
    reason = txt(detection.get('reason')).casefold()
    if 'maha bhulekh' in reason and ('7/12' in reason or 'ownership' in reason):
        return True
    logical = page.doc.logical_path.lower()
    return bool(re.search(r'land\s*record|landrecord|7[/-]12|namuna[ _-]*12', logical))


def ref_rows(xlsx: Path) -> tuple[list[str], list[Reference]]:
    wb = load_workbook(xlsx, read_only=True, data_only=True)
    ws = wb.active
    it = ws.iter_rows(values_only=True)
    headers = [txt(h) for h in next(it)]
    if 'Application ID' not in headers:
        raise ValueError("Excel does not contain exact 'Application ID' column")
    idx = headers.index('Application ID')
    records = []
    ids_seen = set()
    for cells in it:
        original = list(cells[:len(headers)])
        original += [None] * (len(headers) - len(original))
        app = norm_id(original[idx])
        if not app:
            continue
        if app in ids_seen:
            LOG.warning('Duplicate Application ID %s in reference; keeping first', app)
            continue
        ids_seen.add(app)
        # Some PMFBY reference files repeat 'Farmer Name' near the tail.
        # Keep the FIRST occurrence (the main applicant column), while keeping
        # both original columns unmodified in the exported QC workbook.
        fields = {}
        for i, header in enumerate(headers):
            if header and header not in fields:
                fields[header] = original[i]
        records.append(Reference(app, original, fields))
    wb.close()
    return headers, records


def source_app(path: str) -> str:
    matches = re.findall(r'(?<!\d)\d{17,24}(?!\d)', path)
    return matches[-1] if matches else ''


def documents(input_path: Path, allowed: set[str], limit: int):
    """Read folder/outer ZIP/nested ZIP; never extract untrusted ZIP paths."""
    seen = set()
    supported = {'.pdf', '.jpg', '.jpeg', '.png', '.tif', '.tiff', '.bmp', '.webp'}

    def descend_zip(blob: bytes, prefix: str, depth: int):
        if depth > 3:
            LOG.warning('Skipping overly nested ZIP %s', prefix)
            return
        try:
            with zipfile.ZipFile(io.BytesIO(blob)) as zf:
                for info in zf.infolist():
                    if info.is_dir() or info.file_size > limit:
                        continue
                    name = info.filename.replace('\\', '/')
                    if '..' in Path(name).parts:
                        continue
                    logical = prefix + '!' + name
                    ext = Path(name).suffix.lower()
                    if ext not in supported and ext != '.zip':
                        continue
                    app = source_app(logical)
                    if not app or app not in allowed:
                        continue
                    try:
                        data = zf.read(info)
                    except (RuntimeError, zipfile.BadZipFile) as exc:
                        LOG.warning('Cannot read %s: %s', logical, exc)
                        continue
                    if ext == '.zip':
                        yield from descend_zip(data, logical, depth + 1)
                    else:
                        digest = hashlib.sha256(data).hexdigest()
                        if (app, digest) not in seen:
                            seen.add((app, digest))
                            yield SourceDoc(app, logical, data, digest, ext)
        except zipfile.BadZipFile as exc:
            LOG.warning('Bad ZIP %s: %s', prefix, exc)

    sources = ([input_path] if input_path.is_file()
               else sorted(p for p in input_path.rglob('*') if p.is_file()))
    for path in sources:
        ext = path.suffix.lower()
        if ext != '.zip' and ext not in supported:
            continue
        if path.stat().st_size > limit * 100:
            LOG.warning('Skipping very large input %s', path)
            continue
        if ext == '.zip':
            yield from descend_zip(path.read_bytes(), path.name, 0)
        else:
            app = source_app(str(path))
            if app not in allowed:
                continue
            data = path.read_bytes()
            if len(data) > limit:
                continue
            digest = hashlib.sha256(data).hexdigest()
            if (app, digest) not in seen:
                seen.add((app, digest))
                yield SourceDoc(app, str(path), data, digest, ext)


def save_jpeg(im: Image.Image, dest: Path, max_side: int) -> None:
    im = ImageOps.exif_transpose(im).convert('RGB')
    if max(im.size) > max_side:
        im.thumbnail((max_side, max_side), Image.Resampling.LANCZOS)
    dest.parent.mkdir(parents=True, exist_ok=True)
    im.save(dest, 'JPEG', quality=89, optimize=True)


def render_pages(docs: list[SourceDoc], cfg: Config) -> list[PageData]:
    pages = []
    for doc in docs:
        try:
            if doc.extension == '.pdf':
                with pymupdf.open(stream=doc.content, filetype='pdf') as pdf:
                    for n in range(min(len(pdf), cfg.max_pages)):
                        page = pdf[n]
                        target = cfg.output / '_evidence' / 'pages' / doc.application / f'{doc.digest[:18]}_{n+1}.jpg'
                        if not target.exists():
                            ratio = min(2.3, cfg.max_image_side / max(page.rect.width, page.rect.height))
                            pix = page.get_pixmap(matrix=pymupdf.Matrix(ratio, ratio), alpha=False)
                            im = Image.frombytes('RGB', (pix.width, pix.height), pix.samples)
                            save_jpeg(im, target, cfg.max_image_side)
                        native = page.get_text('text')[:5000]
                        key = f'{doc.application}:{doc.digest[:18]}:{n+1}'
                        pages.append(PageData(key, doc.application, doc, n+1, target, native))
            else:
                target = cfg.output / '_evidence' / 'pages' / doc.application / f'{doc.digest[:18]}_1.jpg'
                if not target.exists():
                    with Image.open(io.BytesIO(doc.content)) as img:
                        save_jpeg(img, target, cfg.max_image_side)
                key = f'{doc.application}:{doc.digest[:18]}:1'
                pages.append(PageData(key, doc.application, doc, 1, target, ''))
        except Exception as exc:
            LOG.exception('Cannot render document %s: %s', doc.logical_path, exc)
    return pages


# Local placeholders keep batch fingerprints independent of expiring SAS tokens.
# They are NEVER sent to Azure OpenAI: prepare_task_request resolves every one.
LOCAL_IMAGE_PREFIX = 'mh-local-image://'


def image_part(image_path: Path) -> dict:
    return {'type': 'image_url', 'image_url': {
        'url': LOCAL_IMAGE_PREFIX + str(Path(image_path).resolve()), 'detail': 'high'}}


def prepare_task_request(task: dict, deployment: str, cfg: Config,
                         transport: BlobSASTransport | None) -> dict:
    """Convert local JPEG refs to HTTPS Blob SAS URLs just before submission.

    Works for detection, cropped Form 7 / 8-A, bank, geo, and Stage-3 tenant.
    No local path placeholders or Base64 content are sent in blob_sas mode.
    """
    payload = request_body(task, deployment)
    payload['messages'] = copy.deepcopy(payload['messages'])
    for msg in payload['messages']:
        content = msg.get('content')
        if not isinstance(content, list):
            continue
        for part in content:
            if part.get('type') != 'image_url':
                continue
            url = part.get('image_url', {}).get('url', '')
            if not isinstance(url, str) or not url.startswith(LOCAL_IMAGE_PREFIX):
                raise ValueError('Unexpected image input: refusing non-local image reference')
            path = Path(url[len(LOCAL_IMAGE_PREFIX):])
            if cfg.image_transport == 'blob_sas':
                if transport is None:
                    raise ValueError('Blob transport not initialized')
                part['image_url']['url'] = transport.url_for(path)
            else:
                raw = path.read_bytes()
                part['image_url']['url'] = ('data:image/jpeg;base64,' +
                                            base64.b64encode(raw).decode('ascii'))
    return payload


def prepared_request_bodies(tasks: list[dict], deployment: str, cfg: Config,
                            transport: BlobSASTransport | None) -> dict[str, dict]:
    """Preflight uploads first: never send half the requests if a blob fails."""
    # Upload in a limited pool; BlobSASTransport protects its manifest with a lock.
    out = {}
    with ThreadPoolExecutor(max_workers=cfg.max_workers) as pool:
        pending = {pool.submit(prepare_task_request, t, deployment, cfg, transport): t['id']
                   for t in tasks}
        for future in as_completed(pending):
            out[pending[future]] = future.result()  # fail closed if any upload fails
    return out


def messages(system: str, instructions: str, images: list[dict]) -> list[dict]:
    return [
        {'role': 'system', 'content': system + '\nReturn exactly one valid JSON object, no Markdown.'},
        {'role': 'user', 'content': [{'type': 'text', 'text': instructions}, *images]},
    ]


DETECTION_SYSTEM = '''You are a Maharashtra PMFBY page-level document classifier.
Read the ACTUAL VISUAL CONTENT; filenames are not supplied and must never be assumed.
Classes (choose ONE per page):
LAND_TYPE_1: NEW Gaav Namuna 7 / 7-12 ownership form; columns भोगवटादाराचे नाव / क्षेत्र.
LAND_TYPE_2: Gaav Namuna 8-A; account holders खातेदारांची नावे, भूमापन क्रमांक,
  लागवडी योग्य क्षेत्र / ३अ and a survey-row table.
LAND_TYPE_3: OLD Gaav Namuna 7 / 7-12 ownership form with भोगवटादाराचे नाव.
NAMUNA_12: Gaav Namuna 12 / पीकपाहणी / crop register 12 part only. This IS
  an uploaded land-record document, but it cannot establish ownership/area for
  land QC; it is ineligible for ownership extraction.
SAHMATI: सामाईक सहमतीपत्र / explicit co-owner consent signed by joint owners.
  Annexure 8 (सहपत्र-८), self-declaration (स्वयंघोषणापत्र) and sowing proofs are NOT Sahmati.
REGISTERED_TENANT: evidence of registered lease/tenant agreement, not mere declaration;
  inspect actual registration seal/details and landowner/tenant clauses.
OTHER_TENANT: unregistered tenant agreement, self declaration, sowing or alternative tenancy proof.
PASSBOOK, BLANK_CHEQUE, BANK_STATEMENT, GEO_IMAGE (actual geotagged crop field photo),
SOWING (sowing certificate, Adangal, पिकेरा, crop declaration), AADHAAR, OTHER.
Do not label a sowing certificate as land record based on its filename or survey values.
If a page contains both 7 ownership and lower Namuna 12 sections, classify eligible 7
and set contains_namuna12=true with the y-start fraction of Namuna 12.
Maha Bhulekh printouts containing a genuine 7 ownership section AND lower
Namuna 12 must be classified LAND_TYPE_1 or LAND_TYPE_3, not OTHER. Crop-only
Namuna 12 is NAMUNA_12. If visual evidence is insufficient choose OTHER.
Never invent a registration.
JSON keys: category,confidence [0..1],reason,contains_namuna12 [bool],
namuna12_start_ratio [number or null],registration_evidence [string].'''


def detection_tasks(pages: list[PageData]) -> list[dict]:
    out = []
    for page in pages:
        instr = ('Classify this specific document PAGE, not the filename. '
                 'Use printed Marathi text, layout and stamps. '
                 'Native PDF text (may be garbled): ' + page.native_text[:1600])
        out.append({'id': 'd|' + page.key, 'app': page.application, 'page_key': page.key,
                    'kind': 'DETECTION', 'messages': messages(DETECTION_SYSTEM, instr,
                    [image_part(page.image_path)])})
    return out


def parse_json(content: str) -> dict:
    s = (content or '').strip()
    if s.startswith('```'):
        s = re.sub(r'^```(?:json)?\s*|\s*```$', '', s, flags=re.IGNORECASE)
    try:
        obj = json.loads(s)
    except json.JSONDecodeError:
        obj = json.loads(s[s.find('{'):s.rfind('}') + 1])
    if not isinstance(obj, dict):
        raise ValueError('Model returned non-object JSON')
    return obj


def normalise_detection(obj: dict) -> dict:
    if '_error' in obj:
        return {'category': 'OTHER', 'confidence': 0, 'reason': obj['_error'],
                'contains_namuna12': False, 'namuna12_start_ratio': None, '_error': obj['_error']}
    cat = txt(obj.get('category')).upper().replace(' ', '_')
    if cat not in CATS:
        cat = 'OTHER'
    reason_lower = txt(obj.get('reason')).casefold()
    # Recover positive 7/12 ownership evidence wrongly classified as OTHER.
    # This does not promote crop-only Namuna 12 to ownership verification.
    if (cat == 'OTHER' and 'maha bhulekh' in reason_lower and
        ('7/12' in reason_lower or '7 ownership' in reason_lower) and
        ('ownership' in reason_lower or 'भोगवटादार' in reason_lower)):
        cat = 'LAND_TYPE_3'
    # Promote ONLY explicit shared-co-owner consent. 'सहपत्र-८' and ordinary
    # 'स्वयंघोषणापत्र' are self-declarations, NOT सामाईक सहमतीपत्र.
    if (cat == 'OTHER' and
        ('सामाईक सहमतीपत्र' in reason_lower or 'सामायिक सहमतीपत्र' in reason_lower or
         ('joint-owner consent' in reason_lower and 'co-owner' in reason_lower)) and
        'self-declaration' not in reason_lower and
        'स्वयंघोषणा' not in reason_lower):
        cat = 'SAHMATI'
    ratio = obj.get('namuna12_start_ratio')
    try:
        ratio = float(ratio) if ratio not in ('', None) else None
    except (ValueError, TypeError):
        ratio = None
    if ratio is not None and not 0.05 < ratio < 0.98:
        ratio = None
    try:
        conf = max(0, min(1, float(obj.get('confidence') or 0)))
    except (ValueError, TypeError):
        conf = 0
    return {
        'category': cat, 'confidence': conf, 'reason': txt(obj.get('reason')),
        'contains_namuna12': obj.get('contains_namuna12') is True,
        'namuna12_start_ratio': ratio,
        'registration_evidence': txt(obj.get('registration_evidence')),
    }


def ocr_words(im: Image.Image) -> list[Word]:
    """Optional local coordinates for source cropper; OCR failures are not fatal."""
    try:
        import pytesseract
        custom = os.getenv('TESSERACT_CMD', '').strip().strip('"')
        if custom:
            pytesseract.pytesseract.tesseract_cmd = custom
        data = None
        for lang in ('mar+eng', 'eng'):
            try:
                data = pytesseract.image_to_data(im, lang=lang,
                            output_type=pytesseract.Output.DICT, config='--psm 6')
                break
            except pytesseract.TesseractError:
                continue
        if data is None:
            return []
        res = []
        for i, token in enumerate(data['text']):
            if not token.strip():
                continue
            try:
                conf = float(data['conf'][i])
            except (TypeError, ValueError):
                conf = 0
            if conf < 20:
                continue
            res.append(Word(token, int(data['left'][i]), int(data['top'][i]),
                            int(data['width'][i]), int(data['height'][i]), 'ocr', conf))
        return res
    except Exception:
        return []


def crop_land_page(page: PageData, cat: str, detection: dict, ref: Reference,
                   cfg: Config) -> tuple[list[dict], dict]:
    """Only after Stage 1: geometry used solely as evidence, never as approval."""
    with Image.open(page.image_path) as original:
        im = original.convert('RGB')
    ratio = detection.get('namuna12_start_ratio')
    if detection.get('contains_namuna12') and ratio is None:
        return [], {'method': 'SKIPPED_NAMUNA12_UNBOUNDED', 'verified': False,
                    'error': 'Mixed Form 7/12; no reliable Namuna 12 boundary'}
    namuna_y = int(im.height * ratio) if ratio else None
    geom_page = Page(
        doc=Doc(page.application, page.doc.logical_path, page.doc.content),
        number=page.number, image=im,
        words=ocr_words(im),  # PDF text may exist but contain unusable Marathi glyphs.
        native_text=page.native_text, category=cat,
        namuna12_y=namuna_y,
    )
    # Source crop geometry expects the first parameter to be the Gat/Survey
    # in the heading (Form 7) or survey row (8-A), the second the Khata row/header.
    # The uploaded labelled Type-1 template maps Excel columns in reverse:
    #   Survey Number -> खाते क्र (Khata); SubDivision -> गट क्रमांक व उपविभाग (Gat).
    # Type-2 / Type-3 use Survey=Gat and SubDivision=Khata.
    if cat == 'LAND_TYPE_1':
        survey = txt(ref.fields.get('Land SubDivision Number'))
        sub = txt(ref.fields.get('Land Survey Number'))
    else:
        survey = txt(ref.fields.get('Land Survey Number'))
        sub = txt(ref.fields.get('Land SubDivision Number'))
    try:
        strips = select_land_strips(geom_page, cat, survey, sub,
                                   {'reason': 'Original source-aligned geometry'})
        header = im.crop(strips.header_box)
        row = im.crop(strips.record_box)
        merged = stack_strips(header, row)
        path = cfg.output / '_evidence' / 'crops' / page.application / (page.key.replace(':', '_') + '.jpg')
        # A real JPEG path is required for Blob SAS upload even when local preview
        # saving is disabled; store request-only copies under _state in that case.
        if not cfg.save_crops:
            path = cfg.output / '_state' / 'request_images' / page.application / (page.key.replace(':', '_') + '.jpg')
        path.parent.mkdir(parents=True, exist_ok=True)
        if not path.exists():
            merged.save(path, 'JPEG', quality=90)
        info = {'method': strips.method, 'verified': strips.target_row_verified,
                'evidence': strips.evidence, 'preview_path': str(path) if cfg.save_crops else ''}
        imgs = [image_part(path)]
        # Provide complete eligible page context so GPT can identify an owner
        # row even when the automatic crop misses the target. Do not expose
        # the Namuna 12 portion of a mixed document to the ownership extractor.
        if not detection.get('contains_namuna12'):
            imgs.append(image_part(page.image_path))
        return imgs, info
    except Exception as exc:
        if detection.get('contains_namuna12'):
            return [], {'method': 'SKIPPED_MIXED_UNSAFE_CROP', 'verified': False, 'error': str(exc)}
        return [image_part(page.image_path)], {'method': 'FULL_ELIGIBLE_PAGE_FALLBACK',
                            'verified': False, 'error': str(exc)}

LAND_FORM_FIELDS = {
    'LAND_TYPE_1': {
        'form': 'NEW Gaav Namuna 7 (type 1)',
        'farmer': 'भोगवटादाराचे नाव', 'village': 'गाव',
        'survey': 'खाते क्र', 'subdivision': 'गट क्रमांक व उपविभाग',
        'area': 'क्षेत्र',
    },
    'LAND_TYPE_2': {
        'form': 'Gaav Namuna 8-A (type 2)',
        'farmer': 'खातेदारांची नावे', 'village': 'गाव',
        'survey': 'भूमापन क्रमांक व उपविभाग क्रमांक', 'subdivision': 'खाते क्रमांक',
        'area': 'लागवडी योग्य क्षेत्र (३अ)',
    },
    'LAND_TYPE_3': {
        'form': 'OLD Gaav Namuna 7 (type 3)',
        'farmer': 'भोगवटादाराचे नाव', 'village': 'गाव',
        'survey': 'भूमापन क्रमांक व उपविभाग', 'subdivision': 'खाते क्र',
        'area': 'क्षेत्र',
    },
}

LAND_SYSTEM = '''You extract and QC the ONE target ownership/survey row on a Maharashtra
land document. The template fields differ. First identify the row using the ACTUAL
printed field headings and reference survey/subdivision; references are search hints,
NOT answers to copy. DO NOT extract एकूण/एकुन total row area, the adjacent आकार
assessment amount, another survey's area, or Namuna 12/crop history fields.
Names must come from the target owner cells, preferably in Devanagari. Match
English-to-Marathi transliterations phonetically, allowing word reordering and
minor spelling changes but NEVER ignoring distinctive conflicting names.
Count DISTINCT farmer names (deduplicate repeated printed names). Include all
owners grouped with the requested account/survey, even if target-row boundaries
are not perfectly visible. Mark same_target_owner_group true ONLY if evidence
shows those owners belong to the same account or relevant survey record.
Check सामाईक क्षेत्र or सामाईक खाते specifically attached to this target row. A word elsewhere on the
page must NOT cause common land. If IDs are swapped in a particular form, report
actual labels and mark verification false rather than assuming reference columns.
When a target row is not uniquely supported, return target_row_confirmed=false;
BUT still extract independently readable farmer names, explicitly labelled गाव,
and clearly printed area of the reference-matching खाते/भूमापन row. Do NOT
set area blank solely because target_row_confirmed is false. If only unrelated
area cells or एकूण totals are visible, leave extracted_area_raw blank and put
visible numbers in observed_area_candidates (not eligible for QC). Never copy
area/names from reference. Be precise about गाव vs तालुका: never put a taluka
in extracted_village. Output header_village as printed beside the गाव label.
NEVER claim a match based on reference values alone. Return JSON with exactly keys:
readable (bool),target_row_confirmed (bool),extracted_farmer_names (list strings),
farmer_count (integer or null),extracted_village (string),extracted_survey (string),
extracted_subdivision (string),extracted_area_raw (string),header_village (string),
observed_area_candidates (list strings),same_target_owner_group (bool or null),
name_match (bool or null),village_match (bool or null),survey_match (bool or null),
subdivision_match (bool or null),common_keyword_near_target (bool),
common_land (bool),is_handwritten (bool),has_official_stamp (bool or null),
area_mentioned (bool or null),evidence (string),qc_assessment (string).
If not visibly printed, return empty value and null flags; do not guess.'''

BANK_SYSTEM = '''You are a conservative Maharashtra bank-document QC extractor.
Read the actual image and determine whether it is a bank passbook, blank cheque
or bank statement. Never copy reference values into extracted values.
Compare farmer/owner name, bank, account number, IFSC independently only if
readable and present. Do not punish a blank cheque for not listing account holder
where it normally does not. Return JSON: readable(bool),document_kind(string),
extracted_name(string),extracted_bank(string),extracted_account(string),
extracted_ifsc(string),name_match(bool or null),bank_match(bool or null),
account_match(bool or null),ifsc_match(bool or null),
account_mentioned(bool or null),ifsc_mentioned(bool or null),
is_handwritten(bool),has_bank_seal(bool or null),evidence(string).'''

GEO_SYSTEM = '''Check if this actual document is a geo-tagged crop field photograph.
Read latitude/longitude ONLY if visibly printed on this image or explicit GPS
metadata text visible. Do not invent coordinates from an address or locality.
Return JSON: readable(bool),is_geo_crop_photo(bool),crop_visible(bool or null),
crop_identifiable(bool or null),crop_match(bool or null),crop_present_on_land(bool or null),
latitude(number or null),longitude(number or null),
latitude_mentioned(bool or null),longitude_mentioned(bool or null),
latitude_readable(bool or null),longitude_readable(bool or null),evidence(string).'''

SAHMATI_SYSTEM = '''This is Maharashtra सामाईक सहमतीपत्र / joint-owner consent QC.
Land Record extracted names, village, survey, subdivision and area are provided as
REFERENCE hints. Read THIS consent document independently. Verify the list of
co-owner/farmer names, village, survey/subdivision and area separately; matching
one name is not sufficient to claim all co-owners consented. If a reference
field is missing report null, not true. If the document is not an actual
Sahmati Patra, mark is_valid_sahmati=false. Return JSON: is_valid_sahmati(bool),
readable(bool),names_match(bool or null),village_match(bool or null),
survey_match(bool or null),subdivision_match(bool or null),area_match(bool or null),
extracted_names(list),evidence(string).'''

TENANT_SYSTEM = '''This is a Maharashtra registered tenant certificate / lease QC.
Require visible legal registration details/seal/number; a plain sowing declaration,
unregistered tenancy certificate or affidavit is NOT a registered tenant.
The Farmer Name is the TENANT name; distinguish it from the LAND OWNER name.
Compare tenant with reference Farmer Name and land owner with Land Record
extracted farmer names. Check village, survey, subdivision if shown. Return
JSON: is_registered(bool),readable(bool),tenant_name_match(bool or null),
owner_name_match(bool or null),village_match(bool or null),
survey_match(bool or null),subdivision_match(bool or null),
registration_evidence(string),evidence(string).'''


def ref_brief(ref: Reference) -> dict:
    f = ref.fields
    keys = ('Farmer Name', 'Relative Name', 'Crop Village Name', 'Land Survey Number',
            'Land SubDivision Number', 'Area Insured', 'Bank Name', 'IFSC', 'Account Number',
            'Land Record Farmer Name', 'Land Record Area')
    return {k: txt(f.get(k)) for k in keys}


def extraction_tasks(pages: list[PageData], detections: dict,
                     refs: dict[str, Reference], cfg: Config) -> tuple[list[dict], dict]:
    tasks, crop_info = [], {}
    for page in pages:
        det = detections.get(page.key) or {}
        cat = det.get('category', 'OTHER')
        if cat not in EXTRACT_CATS:
            continue
        ref = refs[page.application]
        hints = json.dumps(ref_brief(ref), ensure_ascii=False)
        imgs = [image_part(page.image_path)]
        if cat in LAND:
            imgs, info = crop_land_page(page, cat, det, ref, cfg)
            crop_info[page.key] = info
            if not imgs:
                LOG.warning('Skipping unsafe mixed 7/12 crop: %s (%s)', page.key, info)
                continue
            form = LAND_FORM_FIELDS[cat]
            prompt = (f'FORM TYPE: {form["form"]}. FIELD MAPPING EXACTLY: '
                      f'Farmer Name={form["farmer"]}; Village={form["village"]}; '
                      f'Land Survey Number={form["survey"]}; '
                      f'Land SubDivision Number={form["subdivision"]}; '
                      f'Land area={form["area"]}. '
                      'FIRST image is the header + target row stacked crop; a second '
                      'image, when present, is the original full eligible page. '
                      'Confirm target row and individual field headings, NEVER the totals row. '
                      'Read all clearly printed areas associated with the reference account row. '
                      'Distinguish गाव from तालुका. Preserve partial legible values even if '
                      'the complete target row cannot be verified. '
                      f'Excel reference (HINT ONLY): {hints}. '
                      f'Native PDF text (untrusted/glyph-corrupt): {page.native_text[:1000]}')
            sys_prompt = LAND_SYSTEM
        elif cat in BANK:
            prompt = f'Check this bank document. Excel reference hints: {hints}.'
            sys_prompt = BANK_SYSTEM
        else:
            prompt = ('Check the geotagged crop photo and only visible GPS coordinates; '
                      f'reference Crop Name (hint): {txt(ref.fields.get("Crop Name"))}; '
                      f'Village (hint): {txt(ref.fields.get("Crop Village Name"))}; '
                      f'Survey (hint): {txt(ref.fields.get("Land Survey Number"))}. '
                      'Never claim crop-location match based on a village name alone.')
            sys_prompt = GEO_SYSTEM
        tasks.append({'id': 'e|' + page.key, 'app': page.application, 'page_key': page.key,
                      'kind': cat, 'messages': messages(sys_prompt, prompt, imgs)})
    return tasks, crop_info


def bool_true(obj: dict, key: str) -> bool:
    return obj.get(key) is True


def needs_match(obj: dict, ref_val, key: str) -> bool:
    """Missing Excel reference is not an automatic mismatch, but not fabricated."""
    return True if not txt(ref_val) else bool_true(obj, key)


def exact_number_identifier(a, b) -> bool:
    """Reject distinct Gat/Khata numbers even if an LLM reports a match.

    Only enforce this when both parsed values look like independent identifiers.
    Do not guess matches from a partial identifier, and allow different slash/dash
    notation for the SAME compound identifier.
    """
    def standard(v):
        z = to_latin_digits(v).strip()
        z = re.sub(r'\s+', '', z).replace('／', '/').replace('\\', '/')
        z = z.replace('-', '/')
        if not re.fullmatch(r'[0-9a-zA-Z/]+', z):
            return None
        return '/'.join((str(int(p)) if p.isdigit() else p.casefold()) for p in z.strip('/').split('/'))
    x, y = standard(a), standard(b)
    return True if not x or not y else x == y


def land_result(obj: dict, ref: Reference, cfg: Config) -> dict:
    result = {
        'remark': 'Land Record not readable', 'farmer_names': [],
        'area_raw': '', 'area_numeric': None, 'farmer_count': None,
        'shared': False, 'name_mismatch': False, 'verified': False,
        'reason': '', 'extracted_survey': '', 'extracted_subdivision': '',
        'extracted_village': '',
    }
    if '_error' in obj:
        result.update(remark=('Land Record not readable'
                   if 'No completed Stage 2 extraction' in txt(obj['_error'])
                   else 'Document not download'), reason=txt(obj['_error']))
        return result
    names = obj.get('extracted_farmer_names') or []
    if not isinstance(names, list):
        names = []
    dedup, seen = [], set()
    for raw_name in names:
        name = txt(raw_name)
        norm = re.sub(r'\s+', ' ', name).casefold()
        if name and norm not in seen:
            dedup.append(name)
            seen.add(norm)
    names = dedup
    raw = txt(obj.get('extracted_area_raw'))
    area = area_decimal(raw)
    cnt = None
    try:
        count_raw = obj.get('farmer_count')
        if count_raw not in (None, ''):
            cnt = int(to_latin_digits(count_raw))
            if not 1 <= cnt <= 1000:
                cnt = None
    except (ValueError, TypeError):
        pass
    # GPT often leaves farmer_count null despite a legible owner list.
    if cnt is None and names:
        cnt = len(names)
    village = txt(obj.get('header_village')) or txt(obj.get('extracted_village'))
    labelled = header_village_from_evidence(obj)
    if labelled and (not village or not villages_equivalent(labelled, village)):
        village = labelled
    f = ref.fields
    v_reference = txt(f.get('Crop Village Name'))
    v_match = villages_equivalent(v_reference, village) if v_reference and village else None
    # A direct header-field comparison overrides contradictory GPT booleans.
    if v_match is None:
        v_match = obj.get('village_match') is True if not v_reference else None
    name_reference = txt(f.get('Farmer Name'))
    name_equiv = any(people_equivalent(name_reference, name) for name in names) if name_reference else None
    model_name = obj.get('name_match')
    name_match = name_equiv is True or (model_name is True and bool(names))
    # If the independent comparison is conclusive, a false GPT boolean cannot
    # negate the visible applicant name. Unmatched names do not become 'true'.
    explicit_shared = bool_true(obj, 'common_keyword_near_target') and (cnt or 0) >= 2
    group_shared = bool_true(obj, 'same_target_owner_group') and (cnt or 0) >= 2
    legacy_shared = (
        (cnt or 0) >= 2 and len(names) >= 2 and
        obj.get('survey_match') is True and
        v_match is True and name_equiv is True
    )
    shared = bool(explicit_shared or group_shared or legacy_shared)
    evidence = txt(obj.get('evidence'))
    if labelled and labelled != txt(obj.get('extracted_village')):
        evidence += f'; village corrected from explicit गाव label: {labelled}'
    if cnt is not None and not obj.get('farmer_count'):
        evidence += '; farmer count deduplicated from extracted owner names'
    result.update(
        farmer_names=names, area_raw=raw, area_numeric=area,
        farmer_count=cnt, shared=shared,
        name_mismatch=bool(names and name_reference and not name_match and
                           (obj.get('target_row_confirmed') is True or
                            obj.get('survey_match') is True)),
        extracted_survey=txt(obj.get('extracted_survey')),
        extracted_subdivision=txt(obj.get('extracted_subdivision')),
        extracted_village=village, reason=evidence,
    )
    if not bool_true(obj, 'readable'):
        # Partially legible names/areas remain in the audit, but incomplete
        # reading must not become an automatic approval.
        return result
    verified = bool_true(obj, 'target_row_confirmed')
    result['verified'] = verified
    # A confirmed relevant multi-owner list can trigger Sahmati even when the
    # exact account boundaries could not be fully established. It cannot become
    # an 'All OK' ownership decision without full target verification.
    if shared and not verified and (obj.get('survey_match') is True or group_shared):
        result['remark'] = 'Common land found for multiple farmers'
        result['reason'] += '; shared ownership inferred; exact target row not fully verified'
        return result
    if not verified:
        return result
    if not names:
        return result
    # Missing identifiers do not equal a mismatch. Preserve any extracted area.
    for header, extracted_key in (
        ('Land Survey Number', 'extracted_survey'),
        ('Land SubDivision Number', 'extracted_subdivision'),
        ('Crop Village Name', 'extracted_village'),
    ):
        if txt(f.get(header)) and not result[extracted_key]:
            return result
    for header, match_key, remark in (
        ('Land Survey Number', 'survey_match', 'Survey no Mismatch'),
        ('Land SubDivision Number', 'subdivision_match', 'Subdivision Mismatch'),
    ):
        if not needs_match(obj, f.get(header), match_key):
            result['remark'] = remark
            return result
    # Cross-check identifiers independently of GPT flags.
    for field, key, remark in (
        ('Land Survey Number', 'extracted_survey', 'Survey no Mismatch'),
        ('Land SubDivision Number', 'extracted_subdivision', 'Subdivision Mismatch'),
    ):
        if txt(f.get(field)) and not exact_number_identifier(f[field], result[key]):
            result['remark'] = remark
            return result
    if v_reference and v_match is not True:
        result['remark'] = 'Village name  Mismatch'
        return result
    if not name_match:
        result['remark'] = 'Customer name Mismatch'
        result['name_mismatch'] = True
        return result
    if area is None:
        result['remark'] = ('Area not mentioned' if obj.get('area_mentioned') is False
                            else 'Area Not Readable')
        return result
    insured = area_decimal(f.get('Area Insured'))
    if insured is None:
        result['remark'] = 'Area Not Readable'
        return result
    if obj.get('is_handwritten') is True and obj.get('has_official_stamp') is False:
        result['remark'] = 'Handwritten Land Record Found without stamp'
        return result
    allowed = area / Decimal(cnt) if shared and cnt else area
    if ((cfg.area_rule == 'INSURED_LE_LAND' and insured > allowed) or
        (cfg.area_rule == 'INSURED_GE_LAND' and insured < allowed)):
        result['remark'] = 'Over Insurance'
        result['reason'] += f'; insured={insured}, allowed={allowed}, rule={cfg.area_rule}'
        return result
    result['remark'] = ('Common land found for multiple farmers' if shared else 'All OK')
    return result


def bank_result(obj: dict, ref: Reference) -> tuple[str, str]:
    evidence = txt(obj.get('evidence'))
    if '_error' in obj:
        return 'Document not download', txt(obj['_error'])
    if not bool_true(obj, 'readable'):
        return 'Passbook uploaded but not readable', evidence
    if obj.get('is_handwritten') is True and obj.get('has_bank_seal') is False:
        return 'Hand written passbook without seal', evidence
    account = txt(obj.get('extracted_account'))
    if not account:
        return ('Account no Not mentioned' if obj.get('account_mentioned') is False
                else 'Account no Not Readable'), evidence
    digits = re.sub(r'\D', '', to_latin_digits(account))
    if len(digits) <= 7:
        return 'account no less than or equal 7 digit in passbook', evidence
    ifsc = txt(obj.get('extracted_ifsc'))
    if not ifsc:
        return ('IFSC Code Not Mentioned' if obj.get('ifsc_mentioned') is False
                else 'IFSC Code Not Readable'), evidence
    if txt(ref.fields.get('Account Number')) and obj.get('account_match') is False:
        return 'Account no changed as per passbook', evidence
    if txt(ref.fields.get('IFSC')) and obj.get('ifsc_match') is False:
        return 'IFSC changed as per passbook', evidence
    bank_name = txt(obj.get('extracted_bank'))
    if txt(ref.fields.get('Bank Name')) and bank_name and obj.get('bank_match') is False:
        return 'Bank name mismatch', evidence
    if txt(ref.fields.get('Farmer Name')) and obj.get('name_match') is False:
        return 'Customer name incorrect in passbook', evidence
    if not bank_name and txt(ref.fields.get('Bank Name')):
        return 'Passbook uploaded but not readable', evidence
    # Do not treat a null model comparison as a verified agreement.
    for field, val, comp in (
        ('Account Number', account, 'account_match'), ('IFSC', ifsc, 'ifsc_match'),
        ('Bank Name', bank_name, 'bank_match'),
    ):
        if txt(ref.fields.get(field)) and val and obj.get(comp) is not True:
            return 'Passbook uploaded but not readable', evidence
    return 'All OK', evidence


def geo_result(obj: dict) -> tuple[str, float | None, float | None, str]:
    evidence = txt(obj.get('evidence'))
    if '_error' in obj:
        return 'Document not download', None, None, txt(obj['_error'])
    if obj.get('readable') is False:
        return 'Geo Image not visible clearly', None, None, evidence
    if not bool_true(obj, 'is_geo_crop_photo'):
        return 'Unrecognized Crop', None, None, evidence
    if obj.get('crop_visible') is False:
        return 'Crop not visible clearly', None, None, evidence
    if obj.get('crop_identifiable') is False:
        return 'Unrecognized Crop', None, None, evidence
    if obj.get('crop_match') is False:
        return 'Crop mismatch', None, None, evidence
    if obj.get('crop_present_on_land') is False:
        return 'Crop not found on land', None, None, evidence
    lat, lon = obj.get('latitude'), obj.get('longitude')
    if lat in ('', None) and lon in ('', None):
        return 'Latitude & Longitude not mentioned', None, None, evidence
    if lat in ('', None):
        remark = 'Lattitude not mentioned' if obj.get('latitude_mentioned') is False else 'Latitude not visible clearly'
        return remark, None, None, evidence
    if lon in ('', None):
        remark = 'Longitude not mentioned' if obj.get('longitude_mentioned') is False else 'Longitude not visible clearly'
        return remark, None, None, evidence
    try:
        lat = float(to_latin_digits(lat))
        lon = float(to_latin_digits(lon))
        if not -90 <= lat <= 90:
            raise ValueError('bad latitude')
        if not -180 <= lon <= 180:
            raise ValueError('bad longitude')
    except (ValueError, TypeError):
        return 'Latitude & Longitude not mentioned', None, None, evidence
    return 'All OK', lat, lon, evidence


def best_land(rows: list[tuple[PageData, dict]], ref: Reference,
              cfg: Config) -> tuple[dict, PageData | None]:
    if not rows:
        return ({'remark': 'Land Record not uploaded', 'farmer_names': [],
                 'area_raw': '', 'area_numeric': None, 'farmer_count': None,
                 'shared': False, 'name_mismatch': False, 'verified': False,
                 'reason': 'No eligible 7 or 8-A page extracted'}, None)
    evaluated = [(land_result(obj, ref, cfg), page) for page, obj in rows]
    # Do not allow an unverified page to outrank a verified matching target row.
    # For duplicate verified pages prefer evidence-rich records; keep the rest
    # in the audit file for checking conflicting details.
    def score(pair):
        r, _ = pair
        return (int(r.get('verified', False)),
                int(bool(r.get('farmer_names'))),
                int(r.get('area_numeric') is not None),
                int(r.get('remark') == 'All OK'),
                int(r.get('remark') == 'Common land found for multiple farmers'))
    evaluated.sort(key=score, reverse=True)
    return evaluated[0]


def stage2_summary(pages: list[PageData], detections: dict, results: dict,
                   refs: dict[str, Reference], cfg: Config) -> tuple[dict, list[dict]]:
    by_app = defaultdict(lambda: defaultdict(list))
    audit = []
    for page in pages:
        cat = detections.get(page.key, {}).get('category')
        if cat not in EXTRACT_CATS:
            continue
        obj = results.get('e|' + page.key)
        if obj is None:
            obj = {'_error': 'No completed Stage 2 extraction request for this page'}
        if cat in LAND and '_error' not in obj:
            candidate = target_area_from_native(page.native_text, refs[page.application], cat)
            if candidate and not area_decimal(obj.get('extracted_area_raw')):
                obj = dict(obj)
                obj['extracted_area_raw'] = candidate
                obj['area_mentioned'] = True
                obj['evidence'] = txt(obj.get('evidence')) + (
                    f'; Python independently found target account-row area {candidate} '
                    f'in PDF numeric text')
        by_app[page.application][cat].append((page, obj))
    summary = {}
    detection_error_apps = {p.application for p in pages if detections.get(p.key, {}).get('_error')}
    for app, ref in refs.items():
        categorized = by_app.get(app, {})
        land_rows = [v for cat in LAND for v in categorized.get(cat, [])]
        land, land_page = best_land(land_rows, ref, cfg)
        land_present = any(inferred_land_page(p, detections.get(p.key, {}))
                           for p in pages if p.application == app)
        if land['remark'] == 'Land Record not uploaded' and land_present:
            # Presence is determined only by Python from detected/uploaded pages.
            # Namuna 12 counts as an uploaded land-record document, but is not
            # sufficient to verify 7/8-A ownership and must not enter Stage 2.
            land['remark'] = 'Land Record not readable'
            land['reason'] = ('Land record present but no usable eligible ownership '
                              'extraction (possibly crop-only Namuna 12)')
        bank_rows = [v for cat in BANK for v in categorized.get(cat, [])]
        geo_rows = categorized.get('GEO_IMAGE', [])
        if bank_rows:
            bank_candidates = [bank_result(value, ref) for _, value in bank_rows]
            bank_candidates.sort(key=lambda r: r[0] != 'All OK')
            bank_remark, bank_reason = bank_candidates[0]
        else:
            bank_remark, bank_reason = (('Document not download' if app in detection_error_apps
                                         else 'Passbook not uploaded'), '')
        if geo_rows:
            geo_candidates = [geo_result(value) for _, value in geo_rows]
            geo_candidates.sort(key=lambda r: r[0] != 'All OK')
            geo_remark, latitude, longitude, geo_reason = geo_candidates[0]
        else:
            geo_remark, latitude, longitude, geo_reason = (
                'Document not download' if app in detection_error_apps else 'Geo image not uploaded',
                None, None, '')
        summary[app] = {
            'land': land, 'land_page': land_page.key if land_page else '',
            'bank_remark': bank_remark, 'bank_reason': bank_reason,
            'geo_remark': geo_remark, 'geo_reason': geo_reason,
            'latitude': latitude, 'longitude': longitude,
        }
        for cat, rows in categorized.items():
            for page, val in rows:
                info = land_result(val, ref, cfg) if cat in LAND else {}
                audit.append({
                    'Application ID': app, 'Stage': 2, 'Page Key': page.key,
                    'Category': cat, 'Crop Method': '', 'Target Row Geometry Verified': '',
                    'Extracted Survey': info.get('extracted_survey', ''),
                    'Extracted Subdivision': info.get('extracted_subdivision', ''),
                    'Extracted Village': info.get('extracted_village', ''),
                    'Land Area Raw': info.get('area_raw', ''),
                    'Decision Reason': info.get('reason') or txt(val.get('evidence')),
                    'Error': txt(val.get('_error')),
                })
    return summary, audit


def stage3_tasks(pages: list[PageData], detections: dict, summary: dict,
                 refs: dict[str, Reference]) -> tuple[list[dict], dict]:
    pages_by_app = defaultdict(lambda: defaultdict(list))
    for page in pages:
        cat = detections.get(page.key, {}).get('category')
        if cat in {'SAHMATI', 'REGISTERED_TENANT', 'OTHER_TENANT'}:
            pages_by_app[page.application][cat].append(page)
    tasks, needs = [], {}
    for app, ref in refs.items():
        land = summary[app]['land']
        # A certified shared land or a true farmer-name mismatch is required
        # before Sahmati / registered tenant extraction may run.
        wants_sahmati = bool(land.get('shared', False) and land.get('farmer_names'))
        wants_tenant = bool(land.get('name_mismatch', False) and land.get('farmer_names'))
        if wants_sahmati:
            kind, candidates, system = 'SAHMATI', pages_by_app[app]['SAHMATI'], SAHMATI_SYSTEM
        elif wants_tenant:
            kind, candidates, system = 'REGISTERED_TENANT', pages_by_app[app]['REGISTERED_TENANT'], TENANT_SYSTEM
        else:
            needs[app] = {'kind': 'NOT_REQUIRED', 'candidate_pages': []}
            continue
        needs[app] = {'kind': kind, 'candidate_pages': [p.key for p in candidates],
                      'other_tenant_uploaded': bool(pages_by_app[app]['OTHER_TENANT'])}
        # Dependency guaranteed: use STAGE 2 EXTRACTED values; not master land names.
        hints = {
            'reference_farmer': txt(ref.fields.get('Farmer Name')),
            'land_extracted_farmer_names': land.get('farmer_names', []),
            'land_extracted_area': land.get('area_raw', ''),
            'land_extracted_area_numeric': str(land['area_numeric']) if land.get('area_numeric') is not None else '',
            'land_extracted_farmer_count': land.get('farmer_count'),
            'land_extracted_village': land.get('extracted_village', ''),
            'land_extracted_survey': land.get('extracted_survey', ''),
            'land_extracted_subdivision': land.get('extracted_subdivision', ''),
        }
        prompt = ('Extract the required fields from this document; match only against '
                  'Stage 2 independently extracted land values. Do not copy hints. '
                  'The final business output is Tenant Remark only. Hints: ' +
                  json.dumps(hints, ensure_ascii=False))
        for page in candidates:
            tasks.append({'id': 't|' + page.key, 'app': app, 'page_key': page.key,
                          'kind': kind, 'messages': messages(system, prompt,
                          [image_part(page.image_path)])})
    return tasks, needs


def tenant_remark(app: str, stage3_values: dict, needs: dict) -> tuple[str, str]:
    need = needs.get(app, {})
    kind = need.get('kind')
    if kind == 'NOT_REQUIRED' or not kind:
        return '', ''
    pages = need.get('candidate_pages', [])
    if not pages:
        if kind == 'SAHMATI':
            return 'Common land Found - Register Tenant Not Upload', 'Sahmati Patra absent'
        if need.get('other_tenant_uploaded'):
            return 'Registered Tenant required', 'Only non-registered alternative tenant proof found'
        return 'Register Tenant Not Upload', 'Registered tenant absent'
    for key in pages:
        obj = stage3_values.get('t|' + key, {})
        if '_error' in obj:
            continue
        if kind == 'SAHMATI':
            keys = ('is_valid_sahmati', 'readable', 'names_match',
                    'village_match', 'survey_match', 'subdivision_match', 'area_match')
            if all(bool_true(obj, k) for k in keys):
                return 'All OK', txt(obj.get('evidence'))
        else:
            keys = ('is_registered', 'readable', 'tenant_name_match',
                    'owner_name_match', 'village_match', 'survey_match', 'subdivision_match')
            if all(bool_true(obj, k) for k in keys):
                return 'All OK', txt(obj.get('evidence'))
    if kind == 'SAHMATI':
        vals = [stage3_values.get('t|' + key, {}) for key in pages]
        if any(v.get('survey_match') is False for v in vals):
            return 'Survey no mismatch', 'Consent survey does not match extracted Land Record'
        if any(v.get('area_match') is False for v in vals):
            return 'Over insurance', 'Consent area does not match extracted Land Record'
        return 'Customer name Mismatch', 'Sahmati co-owner names or other required fields not verified'
    vals = [stage3_values.get('t|' + key, {}) for key in pages]
    if any(v.get('is_registered') is False for v in vals):
        return 'Registered Tenant required', 'No valid registered tenant verified'
    if any(v.get('survey_match') is False for v in vals):
        return 'Survey no mismatch', 'Tenant survey differs from extracted Land Record'
    return 'Customer name Mismatch', 'Tenant name/owner registration not fully verified'


def client_for(cfg: Config):
    if not cfg.endpoint or not cfg.api_key:
        raise ValueError('Set AZURE_OPENAI_ENDPOINT and AZURE_OPENAI_API_KEY in .env')
    # Import ONLY after configure_ssl_trust() has been executed.
    import httpx
    from openai import AzureOpenAI
    http_client = httpx.Client(verify=httpx_verify(), timeout=120.0, follow_redirects=False)
    return AzureOpenAI(
        azure_endpoint=cfg.endpoint, api_key=cfg.api_key,
        api_version=cfg.api_version, http_client=http_client,
        timeout=120, max_retries=2,
    )


def safe_error(exc: Exception) -> str:
    status = getattr(exc, 'status_code', '')
    code = ''
    body = getattr(exc, 'body', None)
    if isinstance(body, dict):
        err = body.get('error', body)
        if isinstance(err, dict):
            code = txt(err.get('code'))
    # Only expose structured diagnostic metadata, never raw response bodies:
    # batch input errors may echo SAS-bearing URLs or other sensitive data.
    param = ''
    if isinstance(body, dict):
        err = body.get('error', body)
        if isinstance(err, dict):
            param = txt(err.get('param', ''))[:100]
    request_id = txt(getattr(exc, 'request_id', ''))[:100]
    return (f'{type(exc).__name__}; http_status={status}; '
            f'azure_error_code={code}; parameter={param}; request_id={request_id}')


def fingerprint_tasks(tasks: list[dict], cfg: Config, stage: int) -> str:
    h = hashlib.sha256()
    h.update(f'qc-corrections-v2|{stage}|{cfg.area_rule}|{cfg.api_version}|{cfg.mode}|{cfg.image_transport}|'.encode())
    h.update((cfg.batch_deployment if cfg.mode == 'azure_batch' else cfg.deployment).encode())
    for task in tasks:
        h.update(json.dumps(task, ensure_ascii=False, sort_keys=True).encode('utf-8'))
    return h.hexdigest()


def request_body(task: dict, deployment: str) -> dict:
    # GPT-5-compatible max_completion_tokens; no temperature (reasoning models).
    return {'model': deployment, 'messages': task['messages'],
            'response_format': {'type': 'json_object'},
            'max_completion_tokens': int(os.getenv('MAX_COMPLETION_TOKENS', '6000'))}


def completion_to_dict(completion) -> dict:
    if not completion.choices:
        return {'_error': 'OpenAI response had no choices'}
    content = completion.choices[0].message.content
    try:
        return parse_json(content or '')
    except Exception as exc:
        return {'_error': f'Invalid GPT JSON: {type(exc).__name__}',
                '_raw_excerpt': txt(content)[:300]}


def atomic_json(path: Path, obj: dict):
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + '.tmp')
    tmp.write_text(json.dumps(obj, ensure_ascii=False, indent=2, default=str), encoding='utf-8')
    tmp.replace(path)


def complete_online(client, tasks: list[dict], cfg: Config, stage: int,
                    transport: BlobSASTransport | None) -> dict:
    # All SAS URLs are generated only once the stage is uncached.
    prepared = prepared_request_bodies(tasks, cfg.deployment, cfg, transport)
    results = {}
    def one(task):
        try:
            output = client.chat.completions.create(**prepared[task['id']])
            return task['id'], completion_to_dict(output)
        except Exception as exc:
            LOG.error('Stage %s task %s failed: %s', stage, task['id'], safe_error(exc))
            return task['id'], {'_error': safe_error(exc)}
    with ThreadPoolExecutor(max_workers=cfg.max_workers) as pool:
        jobs = [pool.submit(one, t) for t in tasks]
        for fut in as_completed(jobs):
            task_id, value = fut.result()
            results[task_id] = value
            LOG.info('Stage %s: completed %s / %s', stage, len(results), len(tasks))
    return results


def batch_output_rows(content: str) -> dict:
    result = {}
    for line in content.splitlines():
        if not line.strip():
            continue
        try:
            obj = json.loads(line)
            task_id = obj['custom_id']
            if obj.get('error'):
                result[task_id] = {'_error': 'Azure batch task returned an error: ' +
                                   txt(obj['error'].get('code') or 'UNKNOWN')}
                continue
            response = obj.get('response') or {}
            status = response.get('status_code')
            if status != 200:
                result[task_id] = {'_error': f'Azure batch request HTTP {status}'}
                continue
            choices = (response.get('body') or {}).get('choices') or []
            msg = choices[0].get('message', {}) if choices else {}
            try:
                result[task_id] = parse_json(msg.get('content') or '')
            except Exception as exc:
                result[task_id] = {'_error': f'Azure batch invalid JSON: {type(exc).__name__}'}
        except (ValueError, KeyError, TypeError) as exc:
            LOG.warning('Could not decode batch output row: %s', type(exc).__name__)
    return result


def complete_azure_batch(client, tasks: list[dict], cfg: Config, stage: int,
                         state_dir: Path, fingerprint: str, wait: bool,
                         transport: BlobSASTransport | None) -> dict | None:
    if not cfg.batch_deployment:
        raise ValueError('AZURE_OPENAI_BATCH_DEPLOYMENT_NAME required for azure_batch')
    state_path = state_dir / f'stage{stage}_batch_state.json'
    input_file = state_dir / f'stage{stage}_requests.jsonl'
    state = {}
    if state_path.exists():
        state = json.loads(state_path.read_text(encoding='utf-8'))
        if state.get('fingerprint') != fingerprint:
            raise RuntimeError(
                f'Stage {stage} previous Azure Batch is for different input/deployment. '
                'Do not overwrite a running batch; use a fresh OUTPUT_DIR.'
            )
    if not state:
        # Each SAS is signed when the NEW batch is submitted. Re-running a
        # pending batch never regenerates URLs or changes its fingerprint.
        prepared = prepared_request_bodies(tasks, cfg.batch_deployment, cfg, transport)
        try:
            # Create the SAS-bearing JSONL with restrictive permissions from
            # the first byte, rather than chmod only after writing it.
            input_file.unlink(missing_ok=True)
            secure_fd = os.open(str(input_file), os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
            with os.fdopen(secure_fd, 'w', encoding='utf-8') as handle:
                for task in tasks:
                    row = {'custom_id': task['id'], 'method': 'POST',
                           'url': '/chat/completions',
                           'body': prepared[task['id']]}
                    handle.write(json.dumps(row, ensure_ascii=False) + '\n')
            # The JSONL contains bearer SAS tokens. Never keep it on disk after
            # submission, even when the service rejects a request.
            with input_file.open('rb') as stream:
                uploaded = client.files.create(file=stream, purpose='batch')
            batch = client.batches.create(
                input_file_id=uploaded.id,
                endpoint='/chat/completions', completion_window='24h')
        except Exception as exc:
            raise RuntimeError(f'Stage {stage} Azure Batch submission failed: {safe_error(exc)}') from exc
        finally:
            input_file.unlink(missing_ok=True)
        state = {'batch_id': batch.id, 'input_file_id': uploaded.id,
                 'fingerprint': fingerprint, 'status': batch.status,
                 'sas_expiry_hours_at_submission': cfg.blob_sas_expiry_hours}
        atomic_json(state_path, state)
        LOG.warning('Submitted Azure Batch stage %s: %s; status %s', stage, batch.id, batch.status)
    while True:
        try:
            batch = client.batches.retrieve(state['batch_id'])
        except Exception as exc:
            raise RuntimeError(f'Stage {stage} Azure Batch status failed: {safe_error(exc)}') from exc
        state['status'] = batch.status
        atomic_json(state_path, state)
        if batch.status == 'completed':
            if not batch.output_file_id:
                raise RuntimeError(f'Stage {stage} completed but has no output file ID')
            try:
                result_file = client.files.content(batch.output_file_id)
                data = result_file.text if hasattr(result_file, 'text') else result_file.content.decode('utf-8')
                output = batch_output_rows(data)
                if batch.error_file_id:
                    errfile = client.files.content(batch.error_file_id)
                    errors = errfile.text if hasattr(errfile, 'text') else errfile.content.decode('utf-8')
                    (state_dir / f'stage{stage}_azure_errors.jsonl').write_text(errors, encoding='utf-8')
                return {task['id']: output.get(task['id'], {'_error': 'No Azure Batch output for this task'})
                        for task in tasks}
            except Exception as exc:
                raise RuntimeError(f'Stage {stage} Azure Batch download failed: {safe_error(exc)}') from exc
        if batch.status in {'failed', 'cancelled', 'expired'}:
            raise RuntimeError(f'Azure Batch Stage {stage} ended with status {batch.status}; '
                               f'ID={batch.id}; inspect batch state and error files')
        if not wait:
            LOG.warning('Stage %s Azure Batch %s not ready (%s). Rerun same command to resume.',
                        stage, batch.id, batch.status)
            return None
        LOG.info('Stage %s status %s: polling again in 60 seconds', stage, batch.status)
        time.sleep(60)


def run_stage(stage: int, tasks: list[dict], cfg: Config, wait: bool) -> dict | None:
    state_dir = cfg.output / '_state'
    state_dir.mkdir(parents=True, exist_ok=True)
    fingerprint = fingerprint_tasks(tasks, cfg, stage)
    cache_path = state_dir / f'stage{stage}_results.json'
    if cache_path.is_file():
        saved = json.loads(cache_path.read_text(encoding='utf-8'))
        if saved.get('fingerprint') == fingerprint:
            LOG.info('Stage %s using completed matching cached results', stage)
            return saved['results']
        if (state_dir / f'stage{stage}_batch_state.json').exists():
            raise RuntimeError('Existing Azure Batch input changed; use a new OUTPUT_DIR')
        LOG.warning('Stage %s input changed: ignoring stale cached result', stage)
    if not tasks:
        results = {}
    else:
        client = client_for(cfg)
        # Skip Blob client construction on a pending Batch resume: the submitted
        # server-side batch already has all its SAS URLs.
        needs_new_upload = not (cfg.mode == 'azure_batch' and
             (state_dir / f'stage{stage}_batch_state.json').is_file())
        transport = (BlobSASTransport(cfg.output, cfg.blob_sas_expiry_hours)
                     if cfg.image_transport == 'blob_sas' and needs_new_upload else None)
        if cfg.mode == 'online':
            results = complete_online(client, tasks, cfg, stage, transport)
        else:
            results = complete_azure_batch(client, tasks, cfg, stage,
                                           state_dir, fingerprint, wait, transport)
            if results is None:
                return None
    atomic_json(cache_path, {'fingerprint': fingerprint, 'results': results})
    return results


def create_sheet(wb: Workbook, title: str, headers: list[str]):
    ws = wb.create_sheet(title)
    ws.append(headers)
    ws.freeze_panes = 'F2' if len(headers) > 10 else 'A2'
    for cell in ws[1]:
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor='203B61')
        cell.alignment = Alignment(vertical='center', wrap_text=True)
    ws.row_dimensions[1].height = 34
    # Numeric identifiers/strings must retain text formatting (especially IDs).
    ws.sheet_view.showGridLines = False
    return ws


def finish_sheet(ws, max_width=32):
    ws.auto_filter.ref = ws.dimensions
    for j, cell in enumerate(ws[1], start=1):
        name = txt(cell.value)
        w = min(max_width, max(13, len(name) * .8 + 3))
        if 'Path' in name or 'Evidence' in name or 'Reason' in name:
            w = min(48, max_width + 16)
        if name in {'Application ID', 'Farmer ID'}:
            w = 24
        ws.column_dimensions[get_column_letter(j)].width = w


def detection_excel(path: Path, pages: list[PageData], detection: dict,
                    refs: dict[str, Reference], docs: list[SourceDoc]):
    wb = Workbook()
    wb.remove(wb.active)
    ws = create_sheet(wb, 'Detected_Documents', DETECTION_HEADERS)
    counts = Counter()
    for page in pages:
        v = detection.get(page.key, {})
        cat = v.get('category', 'OTHER')
        counts[(page.application, cat)] += 1
        ws.append([
            page.application, page.doc.logical_path, page.number, cat,
            LAND_FORM_FIELDS[cat]['form'] if cat in LAND else cat,
            v.get('confidence'), 'YES' if cat in LAND else 'NO',
            'YES' if v.get('contains_namuna12') else 'NO',
            v.get('namuna12_start_ratio'), v.get('reason'),
            str(page.image_path), v.get('_error', ''),
        ])
    finish_sheet(ws, max_width=35)
    sm = create_sheet(wb, 'Application_Summary', ['Application ID', 'Total Physical Documents',
        'Total Pages', 'Land Type 1 Pages', 'Land Type 2 Pages', 'Land Type 3 Pages',
        'Namuna 12 Pages', 'Passbook/Cheque/Statement Pages', 'Sahmati Pages',
        'Registered Tenant Pages', 'Other Tenant Pages', 'Geo Pages',
        'Land Record Uploaded (Incl Namuna 12)', 'Eligible Ownership Pages'])
    doc_count = Counter(d.application for d in docs)
    page_count = Counter(p.application for p in pages)
    for app in refs:
        sm.append([app, doc_count[app], page_count[app], counts[(app, 'LAND_TYPE_1')],
                   counts[(app, 'LAND_TYPE_2')], counts[(app, 'LAND_TYPE_3')],
                   counts[(app, 'NAMUNA_12')], sum(counts[(app, c)] for c in BANK),
                   counts[(app, 'SAHMATI')], counts[(app, 'REGISTERED_TENANT')],
                   counts[(app, 'OTHER_TENANT')], counts[(app, 'GEO_IMAGE')],
                   'YES' if any(inferred_land_page(p, detection.get(p.key, {}))
                                for p in pages if p.application == app) else 'NO',
                   sum(counts[(app, cat)] for cat in LAND)])
    finish_sheet(sm)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    LOG.info('Detection Excel saved: %s', path)


def output_excel(path: Path, original_headers: list[str],
                 refs: list[Reference], stage2: dict, stage3: dict, needs: dict,
                 audit: list[dict], crop_info: dict):
    wb = Workbook()
    wb.remove(wb.active)
    # Preserve ALL original reference columns, including duplicate header labels.
    ws = create_sheet(wb, 'QC_Result', original_headers + FINAL_HEADERS)
    audit_ws = create_sheet(wb, 'Internal_Evidence', EVIDENCE_HEADERS)
    for ref in refs:
        item = stage2[ref.application]
        land = item['land']
        ten, ten_reason = tenant_remark(ref.application, stage3, needs)
        vals = ref.original + [
            land.get('remark', ''), ten, item['bank_remark'], item['geo_remark'],
            item['latitude'], item['longitude'],
            ', '.join(land.get('farmer_names', [])),
            land.get('area_raw'), land.get('farmer_count'),
            float(land['area_numeric']) if land.get('area_numeric') is not None else None,
        ]
        ws.append(vals)
        # Excel may store long numeric identifiers as floats; always write IDs as text.
        for i, head in enumerate(original_headers, 1):
            if head in {'Application ID', 'Farmer ID', 'Land Survey Number',
                        'Land SubDivision Number', 'Account Number', 'IFSC'}:
                ws.cell(ws.max_row, i).number_format = '@'
        audit_ws.append([ref.application, 3, '', needs.get(ref.application, {}).get('kind'),
                         '', '', '', '', '', '', ten_reason, ''])
        audit_ws.append([ref.application, 2, item.get('land_page'), 'LAND_DECISION',
                         '', '', land.get('extracted_survey'), land.get('extracted_subdivision'),
                         land.get('extracted_village'), land.get('area_raw'),
                         f"{land.get('remark')}; {land.get('reason')}", ''])
    for evidence in audit:
        record = evidence.copy()
        crop = crop_info.get(record.get('Page Key'), {})
        record['Crop Method'] = crop.get('method', '')
        record['Target Row Geometry Verified'] = crop.get('verified', '')
        record['Error'] = '; '.join(x for x in [record.get('Error', ''), crop.get('error', '')] if x)
        audit_ws.append([record.get(k) for k in EVIDENCE_HEADERS])
    finish_sheet(ws, max_width=30)
    finish_sheet(audit_ws, max_width=35)
    wb.save(path)
    LOG.info('Final QC Excel saved: %s', path)


def force_clear_cache(out: Path):
    state = out / '_state'
    if not state.is_dir():
        return
    if any(state.glob('stage*_batch_state.json')):
        raise RuntimeError('Cannot --force while Azure Batch jobs are recorded. '
                           'Use a fresh OUTPUT_DIR to avoid duplicate active jobs.')
    for filename in ('stage1_results.json', 'stage2_results.json', 'stage3_results.json'):
        (state / filename).unlink(missing_ok=True)


def run(args):
    ssl_status = configure_ssl_trust()
    LOG.info('HTTPS certificate verification: %s', ssl_status)
    cfg = config_from_args(args)
    cfg.output.mkdir(parents=True, exist_ok=True)
    if args.force:
        force_clear_cache(cfg.output)
    headers, ref_list = ref_rows(cfg.reference)
    refs = {r.application: r for r in ref_list}
    if not refs:
        raise ValueError('Reference Excel contains no Application IDs')
    docs = list(documents(cfg.input_path, set(refs), cfg.max_doc_bytes))
    pages = render_pages(docs, cfg)
    LOG.info('Reference applications: %s; physical docs: %s; rendered pages: %s',
             len(refs), len(docs), len(pages))
    if args.inventory_only:
        for app in refs:
            LOG.info('Inventory Application=%s, Documents=%s, Pages=%s', app,
                     sum(d.application == app for d in docs),
                     sum(p.application == app for p in pages))
        return 0

    stage1 = run_stage(1, detection_tasks(pages), cfg, args.wait)
    if stage1 is None:
        return 2
    detection = {p.key: normalise_detection(stage1.get('d|' + p.key,
                     {'_error': 'No detection result'})) for p in pages}
    detection_excel(cfg.output / 'Detected_Documents.xlsx', pages, detection, refs, docs)

    tasks2, crops = extraction_tasks(pages, detection, refs, cfg)
    stage2 = run_stage(2, tasks2, cfg, args.wait)
    if stage2 is None:
        return 2
    summary, audit = stage2_summary(pages, detection, stage2, refs, cfg)

    tasks3, needs = stage3_tasks(pages, detection, summary, refs)
    stage3 = run_stage(3, tasks3, cfg, args.wait)
    if stage3 is None:
        return 2
    output_excel(cfg.output / 'Maharashtra_QC_Decision.xlsx', headers,
                 ref_list, summary, stage3, needs, audit, crops)
    if cfg.image_transport == 'blob_sas' and cfg.delete_uploaded_blobs:
        transport = BlobSASTransport(cfg.output, cfg.blob_sas_expiry_hours)
        deleted = transport.cleanup()
        LOG.info('Deleted %s per-run Blob evidence images after final QC', deleted)
    totals = Counter(item['land']['remark'] for item in summary.values())
    LOG.info('Land Record QC remark totals: %s', dict(totals))
    return 0


def main():
    parser = argparse.ArgumentParser(description=__doc__,
                     formatter_class=argparse.RawTextHelpFormatter)
    parser.add_argument('--input', help='ZIP folder, raw folder or ZIP file')
    parser.add_argument('--reference', help='reference XLSX file')
    parser.add_argument('--output', help='output folder')
    parser.add_argument('--mode', choices=['online', 'azure_batch'], help='override PROCESSING_MODE')
    parser.add_argument('--wait', action='store_true',
                        help='in azure_batch mode poll until each dependency batch finishes')
    parser.add_argument('--inventory-only', action='store_true',
                        help='check ZIP/application routing without Azure calls or QC claims')
    parser.add_argument('--force', action='store_true',
                        help='ignore local completed caches (not permitted for active Azure Batch)')
    parser.add_argument('--verbose', action='store_true')
    args = parser.parse_args()
    logging.basicConfig(level=logging.DEBUG if args.verbose else logging.INFO,
                        format='%(asctime)s %(levelname)s %(message)s')
    try:
        return run(args)
    except Exception as exc:
        LOG.error('Pipeline failed: %s', str(exc))
        if args.verbose:
            LOG.exception('Diagnostic')
        return 1


if __name__ == '__main__':
    sys.exit(main())
