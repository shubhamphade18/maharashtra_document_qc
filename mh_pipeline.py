#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Maharashtra PMFBY document intelligence: OCR-first detection, evidence extraction and dependent QC.

1 detection (local OCR then Vision); 2 Land+Bank+Geo extraction/QC;
4 optional land retry; 3 dependent Sahmati or registered-tenant QC. Writes exactly two Excel outputs.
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
from mh_source_crop_geometry import Word  # retained optional OCR helper
from mh_adaptive_cropper import crop_page, mixed_ceiling, VERSION as CROP_VERSION
from blob_sas_transport import BlobSASTransport
from mh_ocr_engine import read_page
from mh_native_evidence import native_page_hint, build_outline_reference, target_row_hint
from mh_high_resolution import land_images, evidence_hint, clean_owner_evidence, land_quality_fields
from mh_validation_engine import name_status, name_similarity
from mh_sahamati import HEADERS as SAHAMATI_COUNT_HEADERS, count_evidence, name_key
from mh_insurance import HEADERS as INSURANCE_HEADERS, calculate_insurance
from mh_compact_json import compact_result, expand_result
from mh_token_usage import (FINAL_USAGE_HEADERS, DETECTION_USAGE_HEADERS, DETAIL_HEADERS,
    capture_usage, append_stage, final_values, detection_values, detail_values)

LOG = logging.getLogger('mh_qc')
LAND = {'LAND_TYPE_1', 'LAND_TYPE_2', 'LAND_TYPE_3'}
BANK = {'PASSBOOK', 'BLANK_CHEQUE', 'BANK_STATEMENT'}
EXTRACT_CATS = LAND | BANK | {'GEO_IMAGE'}
CATS = sorted(EXTRACT_CATS | {'REGISTERED_TENANT', 'OTHER_TENANT', 'SAHMATI', 'SAHAPATRA', 'NAMUNA_12', 'SOWING', 'AADHAAR', 'OTHER'})
FINAL_HEADERS = [
    'Land record Qc', 'Tenant Remarks', 'Passbook Remarks',
    'Geo tagging related flagging', 'latitude', 'longitude',
    'Extracted Farmer Names', 'Extracted Area', 'Extracted Farmer Count',
    'Extracted Area Numeric', 'Eligible Area Per Farmer', 'Over Insurance',
]
LAND_STATUS = ('village_match','survey_match','subdivision_match','name_match','area_match', 'area_readable','area_mentioned','target_row_confirmed','readable','common_land','common_keyword_near_target','is_handwritten','has_official_stamp')
BANK_STATUS = ('name_match','bank_match','account_match','ifsc_match','account_mentioned','ifsc_mentioned','account_length_valid','readable','is_handwritten','has_bank_seal')
GEO_STATUS = ('crop_match','crop_visible','crop_identifiable','crop_present_on_land','latitude_mentioned','longitude_mentioned','latitude_readable','longitude_readable','readable','is_geo_crop_photo')
SAHMATI_STATUS = ('names_match','village_match','survey_match','subdivision_match','area_match','is_valid_sahmati','readable')
TENANT_STATUS = ('tenant_name_match','owner_name_match','village_match','survey_match','subdivision_match','area_match','is_registered','readable')
STATUS_GROUPS = (('Land', LAND_STATUS), ('Bank', BANK_STATUS), ('Geo', GEO_STATUS), ('Sahamati', SAHMATI_STATUS), ('Tenant', TENANT_STATUS))
DETECTION_HEADERS = [
    'Application ID', 'Document Path Inside ZIP', 'Page Number', 'Document Category',
    'Document Type', 'Confidence', 'Eligible For Land Extraction', 'Contains Namuna 12',
    'Namuna 12 Boundary Ratio', 'Page Preview Path', 'Error',
]
AUDIT_FIELDS = ['Extracted Village Name', 'Extracted Village Code', 'Extracted Survey Number', 'Extracted Khata Number', 'Village OCR Confidence', 'Survey OCR Confidence', 'Khata OCR Confidence', 'Farmer Name OCR Confidence', 'Area OCR Confidence', 'Extraction Method', 'Overall Safety Score', 'Source Page Number', 'Retry Count', 'QC Decision Reason', 'Processing Status']
QUALITY_HEADERS = ['Land Visual Quality Score', 'Land Document Layout']
FINAL_HEADERS += AUDIT_FIELDS + SAHAMATI_COUNT_HEADERS + INSURANCE_HEADERS + QUALITY_HEADERS + FINAL_USAGE_HEADERS
DETECTION_HEADERS += DETECTION_USAGE_HEADERS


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
    if rule != 'INSURED_LE_LAND':
        raise ValueError('Set AREA_RULE=INSURED_LE_LAND: insured area must not exceed eligible area')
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
        max(0, int(os.getenv('MAX_PAGES_PER_PDF', '0'))),
        max(1, int(os.getenv('MAX_DOCUMENT_MB', '30'))) * 1024 * 1024,
        max(700, int(os.getenv('MAX_IMAGE_SIDE', '6800'))),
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


def ref_rows(xlsx: Path) -> tuple[list[str], list[Reference]]:
    wb = load_workbook(xlsx, read_only=True, data_only=True)
    ws = wb.active
    it = ws.iter_rows(values_only=True)
    headers = [txt(h) for h in next(it)]
    if 'Application ID' not in headers:
        raise ValueError("Excel does not contain exact 'Application ID' column")
    if 'Crop Village Code' not in headers:
        raise ValueError("Excel must contain 'Crop Village Code' (not residence village code)")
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
    im.save(dest, 'JPEG', quality=96, subsampling=0, optimize=True)


def render_pages(docs: list[SourceDoc], cfg: Config) -> list[PageData]:
    pages = []
    shape_reference = build_outline_reference(docs)
    for doc in docs:
        try:
            if doc.extension == '.pdf':
                with pymupdf.open(stream=doc.content, filetype='pdf') as pdf:
                    page_count = min(len(pdf), cfg.max_pages) if cfg.max_pages else len(pdf)
                    if page_count < len(pdf):
                        LOG.warning('Page limit: %s only %s of %s pages', doc.logical_path, page_count, len(pdf))
                    for n in range(page_count):
                        page = pdf[n]
                        target = cfg.output / '_evidence' / 'pages' / doc.application / f'{doc.digest[:18]}_{n+1}_hr2_side{cfg.max_image_side}_dpi{os.getenv("PDF_RENDER_DPI", "550")}.jpg'
                        if not target.exists():
                            ratio = min(max(72, int(os.getenv('PDF_RENDER_DPI', '550'))) / 72, cfg.max_image_side / max(page.rect.width, page.rect.height))
                            pix = page.get_pixmap(matrix=pymupdf.Matrix(ratio, ratio), alpha=False)
                            im = Image.frombytes('RGB', (pix.width, pix.height), pix.samples)
                            save_jpeg(im, target, cfg.max_image_side)
                        native = native_page_hint(pdf, n, shape_reference)
                        key = f'{doc.application}:{doc.digest[:18]}:{n+1}'
                        pages.append(PageData(key, doc.application, doc, n+1, target, native))
            else:
                target = cfg.output / '_evidence' / 'pages' / doc.application / f'{doc.digest[:18]}_1_hr2_side{cfg.max_image_side}_dpi{os.getenv("PDF_RENDER_DPI", "550")}.jpg'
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


from mh_prompts import (DETECTION_SYSTEM, LAND_PROMPTS, BANK_PROMPTS,
                        GEO_SYSTEM, SAHMATI_SYSTEM, TENANT_SYSTEM)


def detection_tasks(pages: list[PageData], ocr=None) -> list[dict]:
    out = []
    for page in pages:
        instr = 'Classify the supplied page using visible evidence only.' + evidence_hint(page,(ocr or {}).get(page.key,{}))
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
    ratio = obj.get('namuna12_start_ratio')
    try:
        ratio = float(ratio) if ratio not in ('', None) else None
    except (ValueError, TypeError):
        ratio = None
    if cat == 'NAMUNA_12':
        ratio = 0.0
    elif ratio is not None and not 0.05 < ratio < 0.98:
        ratio = None
    try:
        conf = max(0, min(1, float(obj.get('confidence') or 0)))
    except (ValueError, TypeError):
        conf = 0
    return {
        'category': cat, 'confidence': conf,
        'contains_namuna12': cat == 'NAMUNA_12' or obj.get('contains_namuna12') is True,
        'namuna12_start_ratio': ratio,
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


def local_ocr(pages, cfg):
    if os.getenv('LOCAL_OCR_ENABLED','true').lower() not in ('true','1','yes'):
        return {}
    cache_path=cfg.output/'_state'/'local_ocr_v3.json'
    try:
        cache=json.loads(cache_path.read_text(encoding='utf-8'))
    except (OSError, ValueError):
        cache={}
    result={}
    for page in pages:
        digest=hashlib.sha256(page.image_path.read_bytes()).hexdigest()
        if digest not in cache:
            try:
                o=read_page(page.image_path)
                cache[digest]=o
            except Exception as exc:
                LOG.warning('Local OCR unavailable for %s: %s',page.key,type(exc).__name__)
                continue
        result[page.key]=cache[digest]
    atomic_json(cache_path,cache)
    return result


def land_identifier_flags(obj, ref):
    f=ref.fields
    flags={}
    for key,raw,header in [('survey_match','extracted_survey_number','Land Survey Number'),('subdivision_match','extracted_khata_number','Land SubDivision Number'),('village_match','extracted_village_code','Crop Village Code')]:
        a,b=obj.get(raw),f.get(header)
        if key=='village_match':
            x,y=village_code(a),village_code(b)
            flags[key]=int(x==y) if x and y else -1
        else:
            valid=lambda v: bool(re.fullmatch(r'\d+(?:[/\\／-][0-9\u0900-\u097fa-zA-Z]+)*',norm_id(v).removesuffix('.0')))
            flags[key]=int(exact_number_identifier(a,b)) if valid(a) and valid(b) else -1
    return flags


def apply_ocr_evidence(obj, local):
    """OCR evidence independently corroborates; never patch unrelated blocks."""
    obj=dict(obj)
    obj['_ocr_fields']=local.get('fields',{})
    obj['_extraction_method']='GPT Vision + OCR' if local.get('fields') else 'GPT Vision'
    # Only the page-global village code may be filled from an unambiguous label.
    # Survey/Khata may occur in multiple rows; cannot be joined across methods.
    field=local.get('fields',{}).get('extracted_village_code',{})
    threshold=float(os.getenv('OCR_FIELD_CONFIDENCE','80'))
    if field.get('confidence',0)>=threshold:
        if not obj.get('extracted_village_code') and '_error' not in obj:
            obj['extracted_village_code']=field['value']
        elif village_code(obj.get('extracted_village_code')) != village_code(field['value']):
            obj['_ocr_conflict']='Village code OCR/Vision disagreement'
    return obj


def crop_land_page(page: PageData, cat: str, detection: dict, ref: Reference,
                   cfg: Config) -> tuple[list[dict], dict]:
    """Route the exact Stage-1 page. Never use geometry as target-row proof."""
    with Image.open(page.image_path) as original:
        im = original.convert('RGB')
    base = {'version': CROP_VERSION, 'document_type': cat, 'page_number': page.number,
            'source_path': str(page.image_path), 'source_document': page.doc.logical_path,
            'original_size': list(im.size), 'verified': False}
    mixed = detection.get('contains_namuna12') is True
    ratio = detection.get('namuna12_start_ratio') if mixed else None
    # Mixed pages may fall back to the full page; prompts explicitly exclude Form 12.
    if cat not in LAND:
        return [], {**base, 'method': 'EXCLUDED_NON_LAND', 'fallback_used': False}
    if mixed and (ratio is None or not .18 < ratio < .98):
        return [image_part(page.image_path)], {**base, 'method': 'FULL_MIXED_PAGE_FALLBACK', 'fallback_used': True,
                    'error': 'Mixed Form 7/12; no reliable Namuna 12 boundary'}

    def write_crop(image, method, boxes, layout, fallback=False, reason=''):
        root = cfg.output / ('_evidence/crops' if cfg.save_crops else '_state/request_images')
        # Version + source image digest + method + coordinates prevent reuse of
        # a stale crop when the algorithm or rendering configuration changes.
        sig = hashlib.sha256(page.image_path.read_bytes() + json.dumps(
            [CROP_VERSION, method, boxes, list(image.size)], sort_keys=True).encode()).hexdigest()[:16]
        path = root / page.application / f'{page.key.replace(":", "_")}_{CROP_VERSION}_{sig}.jpg'
        path.parent.mkdir(parents=True, exist_ok=True)
        if not path.exists():
            tmp = path.with_suffix('.jpg.tmp')
            image.save(tmp, 'JPEG', quality=90)
            tmp.replace(path)
        info = {**base, 'method': method, 'fallback_used': fallback,
                'crop_coordinates': boxes, 'layout': layout, 'output_size': list(image.size),
                'pixel_reduction_percent': round(100*(1-image.width*image.height/(im.width*im.height)),2),
                'preview_path': str(path) if cfg.save_crops else '', 'evidence': reason}
        imgs = [image_part(path)]
        if (not mixed and not fallback and
                os.getenv('CROP_ATTACH_ORIGINAL', 'false').lower() in {'1','yes','true'}):
            imgs.append(image_part(page.image_path))
        return imgs, info

    if mixed:
        # The detector's boundary is an estimate. Keep all content above it,
        # rather than applying a standalone Form 7 template to a mixed layout.
        try:
            ceiling = mixed_ceiling(im, ratio)
            box = (0, 0, im.width, ceiling)
            return write_crop(im.crop(box), 'MIXED_7_ELIGIBLE_REGION', {'page': box},
                              {'boundary_ratio': ratio, 'validation': 'detector ratio + unique horizontal rule'},
                              True, 'Mixed page: preserved eligible upper region; target not verified')
        except Exception as exc:
            return [image_part(page.image_path)], {**base, 'method': 'FULL_MIXED_PAGE_FALLBACK', 'fallback_used': True,
                        'error': str(exc)}
    if cat == 'LAND_TYPE_2':
        return [image_part(page.image_path)], {**base, 'method': 'FULL_TYPE2_UPWARD_OWNERSHIP', 'fallback_used': True, 'output_size': list(im.size), 'evidence': 'Preserve all owners and area above subdivision'}
    try:
        if cat == 'LAND_TYPE_3':
            raise ValueError('Old Form 7: original page retained')
        result = crop_page(im, cat)
        return write_crop(result.image, result.method, result.boxes, result.layout,
                          reason='Coordinate layout passed; target ownership not yet verified')
    except Exception as exc:
        return [image_part(page.image_path)], {**base, 'method': 'FULL_ELIGIBLE_PAGE_FALLBACK',
                 'fallback_used': True, 'output_size': list(im.size), 'pixel_reduction_percent': 0,
                 'evidence': str(exc), 'error': str(exc), 'crop_coordinates': {'page': (0,0,*im.size)}}


LAND_FORM_FIELDS = {
    'LAND_TYPE_1': {
        'form': 'NEW Gaav Namuna 7 (type 1)',
        'farmer': 'भोगवटादाराचे नाव', 'village': 'गाव',
        'survey': 'गट क्रमांक व उपविभाग', 'subdivision': 'खाते क्र',
        'area': 'क्षेत्र',
    },
    'LAND_TYPE_2': {
        'form': 'Gaav Namuna 8-A (type 2)',
        'farmer': 'खातेदारांची नावे', 'village': 'गाव',
        'survey': 'भूमापन क्रमांक व उपविभाग क्रमांक', 'subdivision': 'खाते क्रमांक',
        'area': 'Associated ownership area ABOVE खाते क्रमांक',
    },
    'LAND_TYPE_3': {
        'form': 'OLD Gaav Namuna 7 (type 3)',
        'farmer': 'भोगवटादाराचे नाव', 'village': 'गाव',
        'survey': 'भूमापन क्रमांक व उपविभाग', 'subdivision': 'खाते क्र',
        'area': 'क्षेत्र',
    },
}


def ref_brief(ref: Reference, cat: str = '') -> dict:
    f = ref.fields
    if cat in LAND:
        keys = ('Farmer Name', 'Relative Name', 'Crop Village Code', 'Land Survey Number',
                'Land SubDivision Number')
    elif cat in BANK:
        keys = ('Farmer Name', 'Bank Name', 'IFSC', 'Account Number')
    else:
        keys = ('Crop Name',)
    return {k: (village_code(f.get(k)) if k == 'Crop Village Code' else txt(f.get(k))) for k in keys}


def extraction_tasks(pages: list[PageData], detections: dict,
                     refs: dict[str, Reference], cfg: Config, ocr=None) -> tuple[list[dict], dict]:
    tasks, crop_info = [], {}
    for page in pages:
        det = detections.get(page.key) or {}
        cat = det.get('category', 'OTHER')
        if cat not in EXTRACT_CATS:
            continue
        ref = refs[page.application]
        hints = json.dumps(ref_brief(ref, cat), ensure_ascii=False, separators=(',', ':'))
        imgs = [image_part(page.image_path)]
        if cat in LAND:
            if os.getenv('LAND_FULL_PAGE','true').lower() in ('true','1','yes'):
                paths, info = land_images(page, cfg, tiles=False)
                imgs = [image_part(path) for path in paths]
            else:
                imgs, info = crop_land_page(page, cat, det, ref, cfg)
            crop_info[page.key] = info
            if not imgs:
                imgs=[image_part(page.image_path)]
            sys_prompt = LAND_PROMPTS[cat]
            prompt = 'Extract visible evidence from one coherent ownership block. Use these references only to locate the target: ' + hints
            anchor=target_row_hint(page.native_text, ref.fields.get('Land Survey Number'), ref.fields.get('Land SubDivision Number'), exact_number_identifier)
            if anchor: prompt += '\nLOCAL POSITIONED TARGET ROW (document-only locator aid): '+json.dumps(anchor,ensure_ascii=False)
            prompt += evidence_hint(page, (ocr or {}).get(page.key, {}))
            if len(imgs) > 1:
                prompt += ' Images show the same page; do not count duplicate owners.'
        elif cat in BANK:
            sys_prompt = BANK_PROMPTS[cat]
            prompt = 'References: ' + hints
        else:
            sys_prompt = GEO_SYSTEM
            prompt = 'Reference crop: ' + hints
        tasks.append({'id': 'e|' + page.key, 'app': page.application, 'page_key': page.key,
                      'kind': cat, 'messages': messages(sys_prompt, prompt, imgs)})
    return tasks, crop_info


def status(obj: dict, key: str) -> int:
    # Strict integers; bool is a subclass of int and must not be accepted.
    v = obj.get(key)
    return v if type(v) is int and v in (-1, 0, 1) else -1


def bool_true(obj: dict, key: str) -> bool:
    return status(obj, key) == 1


def field_status(obj: dict, keys) -> dict:
    return {k: status(obj,k) for k in keys}


def needs_match(obj: dict, ref_val, key: str) -> bool:
    return True if not txt(ref_val) else bool_true(obj, key)


def exact_number_identifier(a, b) -> bool:
    """Reject distinct Gat/Khata numbers even if an LLM reports a match.

    Require both parsed values to look like independent identifiers.
    Do not guess matches from a partial identifier, and allow different slash/dash
    notation for the SAME compound identifier.
    """
    def standard(v):
        z = norm_id(v)
        if re.fullmatch(r'[0-9]+\.0+', z):
            z = z.split('.')[0]
        z = re.sub(r'\s+', '', z).replace('／', '/').replace('\\', '/')
        z = z.replace('-', '/')
        if not z or not all(ch == '/' or ch.isalnum() or unicodedata.category(ch).startswith('M') for ch in z):
            return None
        if any(not part for part in z.split('/')):
            return None
        return '/'.join((str(int(p)) if p.isdigit() else p.casefold()) for p in z.strip('/').split('/'))
    x, y = standard(a), standard(b)
    return bool(x and y and x == y)


def village_code(value) -> str:
    """Compare actual numeric village codes; never derive them from a village name."""
    code = norm_id(value)
    if re.fullmatch(r'[0-9]+\.0+', code):
        code = code.split('.')[0]
    return code if re.fullmatch(r'[0-9]+', code) else ''


def land_result(obj: dict, ref: Reference, cfg: Config) -> dict:
    obj = clean_owner_evidence(obj)
    flags = field_status(obj, LAND_STATUS)
    flags['area_match'] = -1  # always computed in Python, never trust model
    flags.update(land_identifier_flags(obj,ref))
    # Missing references cannot be verified even if model says match.
    f = ref.fields
    for key, header in [('village_match','Crop Village Code'),('survey_match','Land Survey Number'),('subdivision_match','Land SubDivision Number'),('name_match','Farmer Name')]:
        if not (village_code(f.get(header)) if key == 'village_match' else txt(f.get(header))):
            flags[key] = -1
    result = dict(remark='Land Record not readable', farmer_names=[], area_raw='', area_numeric=None,
                  farmer_count=None, shared=False, name_mismatch=False, verified=False, reason='',
                  allowed_area=None, over_insurance='', field_status=flags)
    result['raw_evidence']={k:obj.get(k) for k in ('extracted_village_name','extracted_village_code','extracted_survey_number','extracted_khata_number','extracted_farmer_names','extracted_area_raw','farmer_count','_ocr_fields','_extraction_method','_retry_count','owner_list_complete','_owner_evidence_conflict')}
    result['raw_evidence'].update(land_quality_fields(obj))
    def fail(remark, reason=''):
        result.update(remark=remark, reason=reason or remark)
        return result
    if '_error' in obj:
        flags.update({k:-1 for k in LAND_STATUS})
        return fail('Manual Review', 'Extraction failed: '+txt(obj['_error']))
    target = all(flags[k]==1 for k in ('survey_match','subdivision_match','target_row_confirmed'))
    if target:
        names = obj.get('extracted_farmer_names')
        names = [txt(n) for n in names if isinstance(n,str) and txt(n)] if isinstance(names,list) else []
        # Reject duplicate entries rather than silently altering the denominator.
        cnt = obj.get('farmer_count')
        if type(cnt) is not int or not 1 <= cnt <= 1000 or cnt != len(names) or len(set(names))!=len(names):
            cnt = None
        raw = txt(obj.get('extracted_area_raw')) if flags['area_readable']==1 and flags['area_mentioned']==1 else ''
        area = area_decimal(raw)
        if area is None and flags['area_readable']==1:
            flags['area_readable']=-1
        flags['name_match']=name_status(f.get('Farmer Name'),names,flags['name_match'],cnt is not None)
        if cnt is None and flags['name_match']==0:
            flags['name_match']=-1
        result.update(farmer_names=names,farmer_count=cnt,area_raw=raw,area_numeric=area,
                      shared=flags['common_keyword_near_target']==1 and cnt is not None and cnt>=2)
        if cnt==1:
            flags['common_land']=flags['common_keyword_near_target']=0
    if not target:
        for k in ('name_match','area_readable','area_mentioned','common_land','common_keyword_near_target'):
            flags[k]=-1
    if obj.get('_ocr_conflict') or obj.get('_retry_conflict'):
        return fail('Manual Review',obj.get('_retry_conflict') or obj.get('_ocr_conflict'))
    if obj.get('_owner_evidence_conflict'):
        return fail('Manual Review',obj['_owner_evidence_conflict'])
    if obj.get('actual_document_type') == 'NOT_LAND':
        return fail('Manual Review','Vision did not identify an ownership record')
    quality=result['raw_evidence'].get('document_quality_score')
    if quality is not None and quality < 65:
        return fail('Manual Review','Required-region visual quality below 65; independent re-read needed')
    if flags['readable']!=1:
        return fail('Land Record not readable' if flags['readable']==0 else 'Manual Review','Page readability uncertain')
    for key, remark in [('survey_match','Survey no Mismatch'),('subdivision_match','Subdivision Mismatch'),('village_match','Village name  Mismatch')]:
        if flags[key]==0:
            return fail(remark)
        if flags[key]!=1:
            return fail('Manual Review',key+' unverified')
    if not target:
        return fail('Manual Review','Target account/survey not confirmed')
    result['verified']=True
    names,cnt,area=result['farmer_names'],result['farmer_count'],result['area_numeric']
    insured=area_decimal(f.get('Area Insured'))
    # Preliminary only: Stage 3 consent evidence is not available yet.
    # The final decision is recomputed by finalize_insurance after Stage 3.
    if area is not None and cnt is not None:
        result['allowed_area']=area/Decimal(cnt)
        if insured is not None:
            over=insured*cnt>area
            flags['area_match']=0 if over else 1
            result['over_insurance']='Over Insurance' if over else 'All OK'
    if not names:
        return fail('Land Record not readable','Target owner names missing')
    if flags['name_match']==0 and cnt is not None:
        result['name_mismatch']=True
        return fail('Customer name Mismatch')
    if flags['name_match']!=1:
        return fail('Manual Review','Farmer match not verified')
    if area is None:
        return fail('Area not mentioned' if flags['area_mentioned']==0 else 'Area Not Readable')
    if cnt is None:
        return fail('Land Record not readable','Farmer count incomplete or inconsistent')
    if insured is None:
        return fail('Area Not Readable','Reference insured area missing/unreadable')
    if flags['is_handwritten']==-1:
        return fail('Manual Review','Handwritten status uncertain')
    if flags['is_handwritten']==1 and flags['has_official_stamp']!=1:
        return fail('Handwritten Land Record Found without stamp' if flags['has_official_stamp']==0 else 'Land Record not readable')
    return fail(result['over_insurance'])


def bank_flags(obj,ref):
    flags=field_status(obj,BANK_STATUS)
    account=norm_id(obj.get('extracted_account_number'))
    expected=norm_id(ref.fields.get('Account Number'))
    if account.isdigit():
        flags['account_mentioned']=1
        flags['account_length_valid']=int(len(account)>7)
        flags['account_match']=int(account==expected) if expected.isdigit() else -1
    else:
        flags['account_match']=flags['account_length_valid']=-1
    actual_ifsc=norm_id(obj.get('extracted_ifsc')).upper()
    expected_ifsc=norm_id(ref.fields.get('IFSC')).upper()
    if re.fullmatch(r'[A-Z]{4}0[A-Z0-9]{6}',actual_ifsc):
        flags['ifsc_mentioned']=1
        flags['ifsc_match']=int(actual_ifsc==expected_ifsc) if expected_ifsc else -1
    else: flags['ifsc_match']=-1
    names=obj.get('extracted_holder_names')
    if isinstance(names,list) and names:
        flags['name_match']=name_status(ref.fields.get('Farmer Name'),names,flags['name_match'],True)
    else: flags['name_match']=-1
    bank=txt(obj.get('extracted_bank_name'))
    if not bank: flags['bank_match']=-1
    elif name_similarity(ref.fields.get('Bank Name'),bank)>=90: flags['bank_match']=1
    for key,header in [('name_match','Farmer Name'),('bank_match','Bank Name'),('account_match','Account Number'),('ifsc_match','IFSC')]:
        if not txt(ref.fields.get(header)): flags[key]=-1
    return flags


def bank_result(obj: dict, ref: Reference, category='PASSBOOK') -> tuple[str,str]:
    if '_error' in obj: return 'Manual Review',txt(obj['_error'])
    flags=bank_flags(obj,ref)
    st=lambda k: flags[k]
    if st('readable')!=1: return 'Passbook uploaded but not readable','readable'
    if st('is_handwritten')==1 and st('has_bank_seal')==0: return 'Hand written passbook without seal','seal'
    if st('is_handwritten')==-1 or (st('is_handwritten')==1 and st('has_bank_seal')!=1): return 'Passbook uploaded but not readable','seal/handwriting uncertain'
    if st('account_mentioned')==0: return 'Account no Not mentioned','account_mentioned'
    if st('account_mentioned')!=1 or st('account_match')==-1: return 'Account no Not Readable','account_match'
    if st('account_length_valid')==0: return 'account no less than or equal 7 digit in passbook','account_length_valid'
    if st('account_length_valid')!=1: return 'Account no Not Readable','account_length_valid'
    if st('ifsc_mentioned')==0: return 'IFSC Code Not Mentioned','ifsc_mentioned'
    if st('ifsc_mentioned')!=1 or st('ifsc_match')==-1: return 'IFSC Code Not Readable','ifsc_match'
    for k,field,remark in [('account_match','Account Number','Account no changed as per passbook'),('ifsc_match','IFSC','IFSC changed as per passbook'),('bank_match','Bank Name','Bank name mismatch'),('name_match','Farmer Name','Customer name incorrect in passbook')]:
        if not txt(ref.fields.get(field)):
            if k in ('account_match','ifsc_match'): return 'Passbook uploaded but not readable','Missing reference '+field
            continue
        if st(k)==0: return remark,k
        if st(k)!=1 and not (category=='BLANK_CHEQUE' and k=='name_match'):
            return 'Passbook uploaded but not readable',k
    return 'All OK',''


def geo_flags(obj,reference_crop):
    flags=field_status(obj,GEO_STATUS)
    if not reference_crop: flags['crop_match']=-1
    for k,limit in [('latitude',90),('longitude',180)]:
        if flags[k+'_readable']==1:
            try:
                if isinstance(obj.get(k),bool) or not -limit<=float(to_latin_digits(obj.get(k)))<=limit: raise ValueError()
            except (TypeError,ValueError): flags[k+'_readable']=-1
    return flags


def geo_result(obj: dict, reference_crop: str = '') -> tuple[str,float|None,float|None,str]:
    flags=geo_flags(obj,reference_crop)
    st=lambda k: flags[k]
    def coord(key,limit):
        v=obj.get(key)
        if st(key+'_mentioned')!=1 or st(key+'_readable')!=1 or isinstance(v,bool): return None
        try:
            v=float(to_latin_digits(v))
            return v if -limit<=v<=limit else None
        except (ValueError,TypeError): return None
    lat,lon=coord('latitude',90),coord('longitude',180)
    def out(remark,reason=''): return remark,lat,lon,reason or remark
    if '_error' in obj: return 'Manual Review',None,None,txt(obj['_error'])
    if st('readable')!=1: return out('Geo Image not visible clearly')
    if st('is_geo_crop_photo')!=1: return out('Unrecognized Crop')
    if st('crop_present_on_land')==0: return out('Crop not found on land')
    if st('crop_visible')!=1: return out('Crop not visible clearly')
    if st('crop_identifiable')!=1 or not reference_crop: return out('Unrecognized Crop')
    if st('crop_match')==0: return out('Crop mismatch')
    if st('crop_match')!=1: return out('Unrecognized Crop')
    if st('crop_present_on_land')!=1: return out('Crop not visible clearly')
    if lat is None and lon is None and st('latitude_mentioned')==0 and st('longitude_mentioned')==0:
        return out('Latitude & Longitude not mentioned')
    if lat is None: return out('Lattitude not mentioned' if st('latitude_mentioned')==0 else 'Latitude not visible clearly')
    if lon is None: return out('Longitude not mentioned' if st('longitude_mentioned')==0 else 'Longitude not visible clearly')
    return out('All OK')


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
        f=r.get('field_status',{})
        points=sum(w for k,w in [('survey_match',30),('subdivision_match',30),('village_match',15),('name_match',15),('area_readable',10)] if f.get(k)==1)
        return (int(r.get('verified', False)), points,
                int(bool(r.get('farmer_names'))),
                int(r.get('area_numeric') is not None),
                int(r.get('farmer_count') is not None))
    evaluated.sort(key=score, reverse=True)
    chosen, page = evaluated[0]
    # Two complete verified records for the same holding may conflict. Do not select an area just to pass QC.
    if chosen.get('verified') and chosen.get('farmer_count') is not None and chosen.get('area_numeric') is not None:
        for other, _ in evaluated[1:]:
            if not other.get('verified') or other.get('area_numeric') is None or other.get('farmer_count') is None:
                continue
            if (other['area_numeric'] != chosen['area_numeric'] or other['farmer_count'] != chosen['farmer_count']):
                chosen.update(remark='Manual Review', verified=False, reason='Conflicting verified land pages: area or active-owner count')
                break
    return chosen, page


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
        by_app[page.application][cat].append((page, obj))
    summary = {}
    detection_error_apps = {p.application for p in pages if detections.get(p.key, {}).get('_error')}
    for app, ref in refs.items():
        categorized = by_app.get(app, {})
        land_rows = [v for cat in sorted(LAND) for v in categorized.get(cat, [])]
        land, land_page = best_land(land_rows, ref, cfg)
        if (app in detection_error_apps or any(p.application == app and detections.get(p.key, {}).get('category') == 'NAMUNA_12' for p in pages)) and land['remark'] == 'Land Record not uploaded':
            land['remark'] = 'Land Record not readable'
        bank_rows = [v for cat in sorted(BANK) for v in categorized.get(cat, [])]
        geo_rows = categorized.get('GEO_IMAGE', [])
        if bank_rows:
            bank_candidates = [(bank_result(value, ref, detections.get(page.key, {}).get('category')), value) for page, value in bank_rows]
            bank_candidates.sort(key=lambda r: (r[0][0]=='All OK',sum(v==1 for v in bank_flags(r[1],ref).values())),reverse=True)
            (bank_remark, bank_reason), bank_obj = bank_candidates[0]
        else:
            bank_obj = {}
            bank_remark, bank_reason = (('Document not download' if app in detection_error_apps
                                         else 'Passbook not uploaded'), '')
        if geo_rows:
            geo_candidates = [(geo_result(value, txt(ref.fields.get('Crop Name'))), value) for _, value in geo_rows]
            geo_candidates.sort(key=lambda r: (r[0][0]=='All OK',sum(v==1 for v in geo_flags(r[1],txt(ref.fields.get('Crop Name'))).values())),reverse=True)
            (geo_remark, latitude, longitude, geo_reason), geo_obj = geo_candidates[0]
        else:
            geo_obj = {}
            geo_remark, latitude, longitude, geo_reason = (
                'Document not download' if app in detection_error_apps else 'Geo image not uploaded',
                None, None, '')
        summary[app] = {
            'land': land, 'land_page': land_page.key if land_page else '',
            'bank_remark': bank_remark, 'bank_reason': bank_reason,
            'geo_remark': geo_remark, 'geo_reason': geo_reason,
            'latitude': latitude, 'longitude': longitude,
            'bank_status': bank_flags(bank_obj,ref), 'geo_status': geo_flags(geo_obj,txt(ref.fields.get('Crop Name'))),
        }
    return summary, audit


def land_retry_tasks(pages,detections,results,refs,cfg,ocr=None):
    if os.getenv('LAND_RETRY_ENABLED','true').lower() not in ('1','true','yes'): return []
    tasks=[]
    # Avoid retrying pages for applications with a fully valid result already.
    # All eligible pages were examined in the initial pass.
    passed={p.application for p in pages if detections.get(p.key,{}).get('category') in LAND and land_result(results.get('e|'+p.key,{}),refs[p.application],cfg)['remark']=='All OK'}
    for p in pages:
        cat=detections.get(p.key,{}).get('category')
        if cat not in LAND or p.application in passed: continue
        obj=results.get('e|'+p.key,{})
        r=land_result(obj,refs[p.application],cfg)
        if r['remark'] in ('All OK','Over Insurance','Handwritten Land Record Found without stamp'): continue
        focus=[k for k in ('survey_match','subdivision_match','village_match','name_match','area_readable','target_row_confirmed','is_handwritten') if r['field_status'].get(k)!=1 and not (k=='is_handwritten' and r['field_status'].get(k)==0)]
        hints=json.dumps(ref_brief(refs[p.application],cat),ensure_ascii=False)
        system=LAND_PROMPTS[cat]+"\nIndependent re-read: use the actual layout, not the detection label. Read all supplied images of the SAME page. For Form 7 left panels, panel 1 is upper-left and panel 3 is lower-left; the overlap is not a second holding. Do not combine unrelated rows or count owners twice. Return one coherent block."
        paths,_=land_images(p,cfg,tiles=True,category=cat)
        anchor=target_row_hint(p.native_text,refs[p.application].fields.get('Land Survey Number'),refs[p.application].fields.get('Land SubDivision Number'),exact_number_identifier)
        if anchor: hints+='\nLOCAL POSITIONED TARGET ROW (document-only locator aid): '+json.dumps(anchor,ensure_ascii=False)
        tasks.append({'id':'r|'+p.key,'app':p.application,'page_key':p.key,'kind':cat,'messages':messages(system,'Recheck uncertain fields: '+', '.join(focus)+'. Locate target using references only: '+hints+evidence_hint(p,(ocr or {}).get(p.key,{})),[image_part(path) for path in paths])})
    return tasks


def resolve_land_retries(first,retries,pages,refs,cfg,ocr):
    out=dict(first)
    for p in pages:
        k='e|'+p.key; retry=retries.get('r|'+p.key)
        if retry is None: continue
        a=dict(out.get(k,{})); b=apply_ocr_evidence(retry,ocr.get(p.key,{}))
        ra,rb=(land_result(x,refs[p.application],cfg) for x in (a,b))
        def rank(r):
            f=r['field_status'];return (int(r['verified']),sum(w for key,w in [('survey_match',30),('subdivision_match',30),('village_match',15),('name_match',15),('area_readable',10)] if f.get(key)==1),int(r['farmer_count'] is not None),int(r['area_numeric'] is not None))
        chosen=b if rank(rb)>rank(ra) or ('_error' in a and '_error' not in b) else a
        # Conflicting independently read identifiers/ownership cannot auto-pass.
        if ra['verified'] and rb['verified']:
            conflict=(ra['farmer_names'] and rb['farmer_names'] and set(ra['farmer_names'])!=set(rb['farmer_names'])) or (ra['area_numeric'] is not None and rb['area_numeric'] is not None and ra['area_numeric']!=rb['area_numeric']) or (ra['farmer_count'] is not None and rb['farmer_count'] is not None and ra['farmer_count']!=rb['farmer_count'])
            if conflict: chosen['_retry_conflict']='Conflicting target ownership or area on retry'
        # A single wrong-page reading is not proof of absent target. Unconfirmed mismatch -> review.
        for key in ('survey_match','subdivision_match','village_match'):
            if land_identifier_flags(chosen,refs[p.application]).get(key)==0 and (ra['field_status'].get(key)!=0 or rb['field_status'].get(key)!=0):
                chosen['_retry_conflict']=key+' mismatch not corroborated by retry'
        chosen['_retry_count']=1
        out[k]=chosen
    return out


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
        wants_sahmati = (land.get('shared', False) and land.get('verified', False)
                         and land.get('area_numeric') is not None and bool(land.get('farmer_names')))
        wants_tenant = (land.get('name_mismatch', False) and land.get('verified', False)
                        and bool(land.get('farmer_names')))
        if wants_sahmati:
            kind, candidates, system = 'SAHMATI', pages_by_app[app]['SAHMATI'], SAHMATI_SYSTEM
        elif wants_tenant:
            kind, candidates, system = 'REGISTERED_TENANT', pages_by_app[app]['REGISTERED_TENANT'], TENANT_SYSTEM
        else:
            kind, candidates, system = 'NOT_REQUIRED', [], ''
        needs[app] = {'kind': kind, 'candidate_pages': [p.key for p in candidates],
                      'sahamati_candidate_pages': [p.key for p in pages_by_app[app]['SAHMATI']],
                      'sahamati_land_count': land.get('farmer_count') if land.get('verified') else None,
                      'sahamati_land_link_verified': bool(land.get('verified') and land.get('farmer_count') is not None),
                      'other_tenant_uploaded': bool(pages_by_app[app]['OTHER_TENANT']),
                      'missing_reference_keys': ([ 'village_match' ] if not txt(ref.fields.get('Crop Village Name')) else []) + (['area_match'] if not land.get('area_raw') else []) + (['tenant_name_match'] if kind=='REGISTERED_TENANT' and not txt(ref.fields.get('Farmer Name')) else [])}
        # Dependency guaranteed: use STAGE 2 EXTRACTED values; not master land names.
        hints = {
            'reference_farmer': txt(ref.fields.get('Farmer Name')),
            'land_extracted_farmer_names': land.get('farmer_names', []),
            'land_extracted_area': land.get('area_raw', ''),
            'land_extracted_farmer_count': land.get('farmer_count'),
            'reference_crop_village_name': txt(ref.fields.get('Crop Village Name')),
            'confirmed_land_survey': txt(ref.fields.get('Land Survey Number')),
            'confirmed_land_account': txt(ref.fields.get('Land SubDivision Number')),
        }
        for task_kind, task_pages, task_system in (('SAHMATI', pages_by_app[app]['SAHMATI'], SAHMATI_SYSTEM), ('REGISTERED_TENANT', candidates if kind=='REGISTERED_TENANT' else [], TENANT_SYSTEM)):
            # Count extraction is independent of the dependent QC gate. No reference
            # land names or area are supplied unless the land ownership was verified.
            task_hints = dict(hints)
            if not land.get('verified'):
                for k in ('land_extracted_farmer_names','land_extracted_area','land_extracted_farmer_count','confirmed_land_survey','confirmed_land_account'):
                    task_hints[k] = None
            instructions = ('Extract visible consent names and declared count; references are verification hints only: ' if task_kind=='SAHMATI' else 'Verify only these references. No extraction: ')
            prompt = instructions + json.dumps(task_hints, ensure_ascii=False, separators=(',',':'))
            for page in task_pages:
                tasks.append({'id': 't|' + page.key, 'app': app, 'page_key': page.key,
                              'kind': task_kind, 'messages': messages(task_system, prompt,
                              [image_part(page.image_path)])})
    return tasks, needs


def dependent_page_values(stage3_values, need):
    keys=SAHMATI_STATUS if need.get('kind')=='SAHMATI' else TENANT_STATUS
    rows=[]
    for page in need.get('candidate_pages',[]):
        raw=stage3_values.get('t|'+page,{})
        obj=field_status(raw,keys)
        for k in need.get('missing_reference_keys',[]): obj[k]=-1
        if '_error' in raw: obj={k:-1 for k in keys}
        rows.append((page,obj,txt(raw.get('_error'))))
    return rows


def selected_dependent_row(stage3_values, need):
    rows=dependent_page_values(stage3_values,need)
    if not rows: return None
    # Use one page's statuses, never combine positives from different pages.
    rows.sort(key=lambda r: (all(v==1 for v in r[1].values()),sum(v==1 for v in r[1].values()),not r[2]),reverse=True)
    return rows[0]


def selected_dependent(stage3_values, need):
    row=selected_dependent_row(stage3_values,need)
    return row[1] if row else {}


def sahamati_page_evidence(stage3_values, need):
    pages=need.get('sahamati_candidate_pages', need.get('candidate_pages',[]) if need.get('kind')=='SAHMATI' else [])
    rows=[]
    for page in pages:
        raw=stage3_values.get('t|'+page,{})
        rows.append((page,count_evidence(raw,need)))
    return rows


def selected_sahamati_count(stage3_values, need):
    rows=sahamati_page_evidence(stage3_values,need)
    if not rows: return None
    if need.get('kind')=='SAHMATI':
        selected=selected_dependent_row(stage3_values,need)
        if selected:
            return next((r for r in rows if r[0]==selected[0]),None)
    # When consent QC is not required, choose a single best-evidenced consent page.
    # Never add counts across pages (copies, unrelated consents or multiple owners).
    return max(rows,key=lambda r:(status(stage3_values.get('t|'+r[0],{}),'is_valid_sahmati')==1,
                                  status(stage3_values.get('t|'+r[0],{}),'readable')==1,
                                  r[1]['total'] is not None,r[1]['declared'] is not None,len(r[1]['names'])))



def consent_count_for_insurance(stage3_values, need, land, ref):
    """Use the independently counted names, not the declared land-holder total.

    A partial consent is allowed by the new formula. The old all-owner count
    agreement and tenant checks remain separate, not a gate on partial consent.
    """
    pages = need.get('sahamati_candidate_pages',
                     need.get('candidate_pages', []) if need.get('kind') == 'SAHMATI' else [])
    if not pages:
        return 0, 'No Sahamati Patra detected; count 0'
    selected = selected_sahamati_count(stage3_values, need)
    if not selected:
        return None, 'Sahamati Patra detected but no count extracted'

    def matches(a, b):
        return bool(a and b and (name_key(a) == name_key(b) or name_similarity(a, b) >= 90))

    def validated(page, count):
        raw = stage3_values.get('t|' + page, {})
        total = count.get('total')
        if type(total) is not int or total < 1:
            return False, 'Complete Sahamati farmer names/count not verified'
        if ('_error' in raw or not need.get('sahamati_land_link_verified') or
                'village_match' in need.get('missing_reference_keys', []) or
                not all(status(raw, k) == 1 for k in ('is_valid_sahmati', 'readable',
                    'survey_match', 'subdivision_match', 'village_match', 'area_match'))):
            return False, 'Consent validity or matching land evidence not verified'
        if total > land['farmer_count']:
            return False, 'Sahamati farmer count exceeds land farmer count'
        if not matches(count['applicant'], txt(ref.fields.get('Farmer Name'))):
            return False, 'Sahamati applicant not verified against reference farmer'
        owners = land.get('farmer_names', [])
        used = set()
        # Match every consent name to one distinct active land owner. A subset
        # is valid for arithmetic; no requirement to include all land owners.
        for name in [count['applicant']] + count['names']:
            candidates = [i for i, owner in enumerate(owners) if matches(name, owner)]
            if len(candidates) != 1 or candidates[0] in used:
                return False, 'Consent names do not uniquely match active land owners'
            used.add(candidates[0])
        return True, ''

    page, count = selected
    valid, reason = validated(page, count)
    if not valid:
        return None, reason
    for other_page, other_count in sahamati_page_evidence(stage3_values, need):
        if other_page == page:
            continue
        other_valid, _ = validated(other_page, other_count)
        if other_valid and other_count['total'] != count['total']:
            return None, 'Conflicting verified Sahamati page counts; no aggregation'
    return count['total'], 'Verified extracted Sahamati count from ' + page


def finalize_insurance(summary, stage3_values, needs, refs):
    """Recompute once dependent consent results are available, before Excel.

    Preserve unrelated land failures and existing tenant remarks. Reset all
    preliminary insurance values so unknown evidence cannot appear as zero.
    """
    for app, item in summary.items():
        land = item['land']
        old_remark = land.get('remark')
        land.update(allowed_area=None, over_insurance='', over_insurance_area=None,
                    insurance_remaining_count=None, insurance_sahamati_count=None)
        flags = land.setdefault('field_status', {})
        flags['area_match'] = -1
        if not land.get('verified') or type(land.get('farmer_count')) is not int:
            land['insurance_reason'] = 'Verified land and farmer count required'
            continue
        count, reason = consent_count_for_insurance(stage3_values, needs.get(app, {}), land, refs[app])
        calc = calculate_insurance(land.get('area_numeric'), land['farmer_count'], count,
                                   area_decimal(refs[app].fields.get('Area Insured')))
        land.update(allowed_area=calc['allowed_area'], over_insurance=calc['over_insurance'],
                    over_insurance_area=calc['over_insurance_area'],
                    insurance_remaining_count=calc['remaining_count'],
                    insurance_sahamati_count=calc['sahamati_count'],
                    insurance_reason=reason + '; ' + calc['reason'])
        flags['area_match'] = calc['area_match']
        # An area-only preliminary remark may be replaced. Survey, name, stamp,
        # unreadable record, etc. retain their existing precedence.
        if old_remark in ('All OK', 'Over Insurance'):
            land['remark'] = calc['over_insurance'] or 'Manual Review'
            land['reason'] = land['insurance_reason']
    return summary


def tenant_remark(app: str, stage3_values: dict, needs: dict) -> tuple[str, str]:
    need=needs.get(app,{})
    kind=need.get('kind')
    if not kind or kind=='NOT_REQUIRED': return '', ''
    if not need.get('candidate_pages'):
        if kind=='SAHMATI': return 'Common land Found - Register Tenant Not Upload','Sahmati Patra absent'
        if need.get('other_tenant_uploaded'): return 'Registered Tenant required','Only non-registered alternative tenant proof found'
        return 'Register Tenant Not Upload','Registered tenant absent'
    obj=selected_dependent(stage3_values,need)
    if obj and all(v==1 for v in obj.values()): return 'All OK',''
    reason=', '.join(k+'='+str(v) for k,v in obj.items() if v!=1)
    if kind=='REGISTERED_TENANT' and status(obj,'is_registered')==0: return 'Registered Tenant required',reason
    if status(obj,'survey_match')==0 or status(obj,'subdivision_match')==0: return 'Survey no mismatch',reason
    if status(obj,'area_match')==0: return 'Over insurance',reason
    # Approved tenant remark list has no distinct village/unreadable remark.
    # Preserve legacy fallback; numeric columns identify exact failing field.
    return 'Customer name Mismatch',reason


def client_for(cfg: Config):
    if not cfg.endpoint or not cfg.api_key:
        raise ValueError('Set AZURE_OPENAI_ENDPOINT and AZURE_OPENAI_API_KEY in .env')
    # Import ONLY after configure_ssl_trust() has been executed.
    import httpx
    from openai import AzureOpenAI
    timeout = max(120, int(os.getenv('OPENAI_TIMEOUT_SECONDS','600')))
    http_client = httpx.Client(verify=httpx_verify(), timeout=timeout, follow_redirects=False)
    return AzureOpenAI(
        azure_endpoint=cfg.endpoint, api_key=cfg.api_key,
        api_version=cfg.api_version, http_client=http_client,
        timeout=timeout, max_retries=2,
    )


def safe_error(exc: Exception) -> str:
    status = getattr(exc, 'status_code', '')
    code = ''
    body = getattr(exc, 'body', None)
    if isinstance(body, dict):
        err = body.get('error', body)
        if isinstance(err, dict):
            code = txt(err.get('code'))
    return f'{type(exc).__name__}; http_status={status}; azure_error_code={code}'


def fingerprint_tasks(tasks: list[dict], cfg: Config, stage: int) -> str:
    h = hashlib.sha256()
    h.update(f'compact-v1|{stage}|{cfg.area_rule}|{cfg.api_version}|{cfg.mode}|{cfg.image_transport}|'.encode())
    h.update(f'{os.getenv("DETECTION_MAX_TOKENS", "1000")}|{os.getenv("MAX_COMPLETION_TOKENS", "6000")}'.encode())
    h.update((cfg.batch_deployment if cfg.mode == 'azure_batch' else cfg.deployment).encode())
    for task in tasks:
        h.update(json.dumps(task, ensure_ascii=False, sort_keys=True).encode('utf-8'))
    return h.hexdigest()


def request_body(task: dict, deployment: str) -> dict:
    # GPT-5-compatible max_completion_tokens; no temperature (reasoning models).
    return {'model': deployment, 'messages': task['messages'],
            'response_format': {'type': 'json_object'},
            'max_completion_tokens': int(os.getenv('DETECTION_MAX_TOKENS', '1000') if task.get('kind') == 'DETECTION' else os.getenv('MAX_COMPLETION_TOKENS', '6000'))}


def completion_to_dict(completion) -> dict:
    if not completion.choices:
        return {'_error': 'OpenAI response had no choices'}
    content = completion.choices[0].message.content
    try:
        return parse_json(content or '')
    except Exception as exc:
        return {'_error': f'Invalid GPT JSON: {type(exc).__name__}'}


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
            value = completion_to_dict(output)
            value['_gpt_usage'] = capture_usage(getattr(output, 'usage', None), value)
            return task['id'], value
        except Exception as exc:
            LOG.error('Stage %s task %s failed: %s', stage, task['id'], safe_error(exc))
            value = {'_error': safe_error(exc)}
            value['_gpt_usage'] = capture_usage(None, value)
            return task['id'], value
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
            response = obj.get('response') or {}
            body = response.get('body') or {}
            status = response.get('status_code')
            if obj.get('error'):
                value = {'_error': 'Azure batch task returned an error: ' +
                         txt(obj['error'].get('code') or 'UNKNOWN')}
            elif status != 200:
                value = {'_error': f'Azure batch request HTTP {status}'}
            else:
                choices = body.get('choices') or []
                msg = choices[0].get('message', {}) if choices else {}
                try:
                    value = parse_json(msg.get('content') or '')
                except Exception as exc:
                    value = {'_error': f'Azure batch invalid JSON: {type(exc).__name__}'}
            value['_gpt_usage'] = capture_usage(body.get('usage'), value)
            result[task_id] = value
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
                           'url': '/v1/chat/completions',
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
                    # Preserve existing QC fallback for missing output, but retain
                    # usage reported on error rows when present.
                    for task_id, error_value in batch_output_rows(errors).items():
                        if task_id not in output:
                            output[task_id] = {'_error': 'No Azure Batch output for this task',
                                               '_gpt_usage': error_value['_gpt_usage']}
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


def run_stage(stage: int, tasks: list[dict], cfg: Config, wait: bool, usage_ledger=None) -> dict | None:
    state_dir = cfg.output / '_state'
    state_dir.mkdir(parents=True, exist_ok=True)
    fingerprint = fingerprint_tasks(tasks, cfg, stage)
    cache_path = state_dir / f'stage{stage}_results.json'
    kinds = {t['id']:t['kind'] for t in tasks}
    def expanded(results):
        return {k:expand_result(kinds.get(k,''),v) for k,v in results.items()}
    if cache_path.is_file():
        saved = json.loads(cache_path.read_text(encoding='utf-8'))
        if saved.get('fingerprint') == fingerprint:
            LOG.info('Stage %s using completed matching cached results', stage)
            append_stage(usage_ledger, stage, tasks, saved['results'], saved.get('usage', {}), cfg.mode, True)
            return expanded(saved['results'])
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
    # Keep accounting outside extraction evidence and business-rule inputs.
    usage = {}
    for task_id, value in results.items():
        usage[task_id] = value.pop('_gpt_usage', None) or capture_usage(None, value)
    results = {k:compact_result(kinds.get(k,''),v) for k,v in results.items()}
    atomic_json(cache_path, {'fingerprint': fingerprint, 'results': results, 'usage': usage})
    append_stage(usage_ledger, stage, tasks, results, usage, cfg.mode, False)
    return expanded(results)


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


def write_usage_details(wb, usage_ledger):
    ws = create_sheet(wb, 'GPT_Usage_Detail', DETAIL_HEADERS)
    for row in usage_ledger:
        ws.append(detail_values(row))
    finish_sheet(ws, max_width=35)


def detection_excel(path: Path, pages: list[PageData], detection: dict,
                    refs: dict[str, Reference], docs: list[SourceDoc], usage_ledger=None):
    wb = Workbook()
    wb.remove(wb.active)
    ws = create_sheet(wb, 'Detected_Documents', DETECTION_HEADERS)
    usage_by_page, usage_by_app = defaultdict(list), defaultdict(list)
    for row in usage_ledger or []:
        if row['stage'] == 1:
            usage_by_page[row['page_key']].append(row)
            usage_by_app[row['app']].append(row)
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
            v.get('namuna12_start_ratio'),
            str(page.image_path), v.get('_error', ''),
        ] + (detection_values(usage_by_page[page.key], 'GPT' if usage_by_page[page.key] else 'Local OCR') if usage_ledger is not None else [None]*5+['Not tracked', None, 'Not tracked']))
    finish_sheet(ws, max_width=35)
    sm = create_sheet(wb, 'Application_Summary', ['Application ID', 'Total Physical Documents',
        'Total Pages', 'Land Type 1 Pages', 'Land Type 2 Pages', 'Land Type 3 Pages',
        'Namuna 12 Pages', 'Passbook/Cheque/Statement Pages', 'Sahmati Pages',
        'Registered Tenant Pages', 'Other Tenant Pages', 'Geo Pages', 'Sahapatra Pages'] + DETECTION_USAGE_HEADERS)
    doc_count = Counter(d.application for d in docs)
    page_count = Counter(p.application for p in pages)
    for app in refs:
        sm.append([app, doc_count[app], page_count[app], counts[(app, 'LAND_TYPE_1')],
                   counts[(app, 'LAND_TYPE_2')], counts[(app, 'LAND_TYPE_3')],
                   counts[(app, 'NAMUNA_12')], sum(counts[(app, c)] for c in BANK),
                   counts[(app, 'SAHMATI')], counts[(app, 'REGISTERED_TENANT')],
                   counts[(app, 'OTHER_TENANT')], counts[(app, 'GEO_IMAGE')], counts[(app, 'SAHAPATRA')]] + (detection_values(usage_by_app[app], 'GPT + local OCR as applicable' if usage_by_app[app] else 'Local OCR / no pages') if usage_ledger is not None else [None]*5+['Not tracked', None, 'Not tracked']))
    finish_sheet(sm)
    write_usage_details(wb, [row for row in usage_ledger or [] if row['stage'] == 1])
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    LOG.info('Detection Excel saved: %s', path)


def output_excel(path: Path, original_headers: list[str],
                 refs: list[Reference], stage2: dict, stage3: dict, needs: dict,
                 audit: list[dict], crop_info: dict, usage_ledger=None):
    wb = Workbook()
    wb.remove(wb.active)
    # Preserve ALL original reference columns, including duplicate header labels.
    ws = create_sheet(wb, 'QC_Result', original_headers + FINAL_HEADERS)
    usage_by_app = defaultdict(list)
    for usage_row in usage_ledger or []:
        usage_by_app[usage_row['app']].append(usage_row)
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
            float(land['allowed_area']) if land.get('allowed_area') is not None else None,
            land.get('over_insurance', ''),
        ]
        need=needs.get(ref.application,{})
        raw=land.get('raw_evidence',{})
        ocr=raw.get('_ocr_fields') or {}
        confidences=[ocr.get(k,{}).get('confidence') if exact_number_identifier(ocr.get(k,{}).get('value'),raw.get(k)) else None for k in ('extracted_village_code','extracted_survey_number','extracted_khata_number')] + [None,None]
        # Missing confidence is not zero or invented; score requires all five measurements.
        safety=sum(c*w for c,w in zip(confidences,[.15,.25,.25,.20,.15])) if all(c is not None for c in confidences) else None
        vals += [raw.get(k) for k in ('extracted_village_name','extracted_village_code','extracted_survey_number','extracted_khata_number')] + confidences + [raw.get('_extraction_method'),safety,item.get('land_page','').rsplit(':',1)[-1] or None,raw.get('_retry_count',0) or 0,land.get('reason'),('Completed' if land.get('remark')=='All OK' or land.get('verified') and land.get('remark') in ('Over Insurance','Customer name Mismatch') else 'Review required')]
        consent=selected_sahamati_count(stage3,need)
        if consent:
            page, count=consent
            vals += [count['applicant'], ', '.join(count['names']), count['declared'],count['coowner_count'],count['total'],count['land_count'],count['match'],count['reason'],page]
        else:
            vals += [None]*len(SAHAMATI_COUNT_HEADERS)
        vals += [float(land['over_insurance_area']) if land.get('over_insurance_area') is not None else None,
                 land.get('insurance_remaining_count'), land.get('insurance_sahamati_count'),
                 float(land['allowed_area']) if land.get('allowed_area') is not None else None]
        vals += [raw.get('document_quality_score'), raw.get('actual_document_type')]
        vals += final_values(usage_by_app[ref.application]) if usage_ledger is not None else [None]*(len(FINAL_USAGE_HEADERS)-1)+['Not tracked']
        ws.append(vals)
        # Excel may store long numeric identifiers as floats; always write IDs as text.
        for i, head in enumerate(original_headers, 1):
            if head in {'Application ID', 'Farmer ID', 'Land Survey Number',
                        'Land SubDivision Number', 'Account Number', 'IFSC', 'Crop Village Code'}:
                ws.cell(ws.max_row, i).number_format = '@'
    finish_sheet(ws, max_width=30)
    write_usage_details(wb, usage_ledger or [])
    wb.save(path)
    LOG.info('Final QC Excel saved: %s', path)


def force_clear_cache(out: Path):
    state = out / '_state'
    if not state.is_dir():
        return
    if any(state.glob('stage*_batch_state.json')):
        raise RuntimeError('Cannot --force while Azure Batch jobs are recorded. '
                           'Use a fresh OUTPUT_DIR to avoid duplicate active jobs.')
    for filename in ('stage1_results.json', 'stage2_results.json', 'stage3_results.json', 'stage4_results.json','local_ocr_v3.json'):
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

    usage_ledger = []
    ocr=local_ocr(pages,cfg)
    local_detection={k:v['classification'] for k,v in ocr.items() if v.get('classification')}
    stage1 = run_stage(1, detection_tasks([p for p in pages if p.key not in local_detection], ocr), cfg, args.wait, usage_ledger)
    if stage1 is None:
        return 2
    detection = {p.key: normalise_detection(stage1.get('d|' + p.key,
                     {'_error': 'No detection result'})) for p in pages}
    detection.update(local_detection)
    detection_excel(cfg.output / 'Detected_Documents.xlsx', pages, detection, refs, docs, usage_ledger)

    tasks2, crops = extraction_tasks(pages, detection, refs, cfg, ocr)
    (cfg.output / "_evidence").mkdir(parents=True, exist_ok=True)
    atomic_json(cfg.output / "_evidence" / "crop_metadata.json", crops)
    LOG.info("Crop routing totals: %s", dict(Counter(c["method"] for c in crops.values())))
    stage2 = run_stage(2, tasks2, cfg, args.wait, usage_ledger)
    if stage2 is None:
        return 2
    stage2 = {k:apply_ocr_evidence(v,ocr.get(k[2:],{})) if detection.get(k[2:],{}).get('category') in LAND else v for k,v in stage2.items()}
    retry_tasks=land_retry_tasks(pages,detection,stage2,refs,cfg,ocr)
    retry=run_stage(4, retry_tasks, cfg, args.wait, usage_ledger)
    if retry is None: return 2
    stage2=resolve_land_retries(stage2,retry,pages,refs,cfg,ocr)
    summary, audit = stage2_summary(pages, detection, stage2, refs, cfg)

    tasks3, needs = stage3_tasks(pages, detection, summary, refs)
    stage3 = run_stage(3, tasks3, cfg, args.wait, usage_ledger)
    if stage3 is None:
        return 2
    finalize_insurance(summary, stage3, needs, refs)
    output_excel(cfg.output / 'Maharashtra_QC_Decision.xlsx', headers,
                 ref_list, summary, stage3, needs, audit, crops, usage_ledger)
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
