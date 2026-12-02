#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Source-style Form 7 / Form 8-A crop geometry (integrated from supplied
MH_Detector_Cropper_Single_File). No detector execution or network calls.

The decision-engine cropper builds SourcePage objects and calls select_land_strips.
This module chooses geometry ONLY; it cannot approve a land-record QC result.
"""
from __future__ import annotations
import io
import re
import unicodedata
from dataclasses import dataclass, field
from typing import Any
from PIL import Image, ImageDraw

@dataclass
class Doc:
    application: str
    name: str
    data: bytes

@dataclass
class Word:
    text: str
    x: int
    y: int
    w: int
    h: int
    source: str = 'ocr'
    confidence: float = 0.0
    line_id: str = ''

@dataclass
class Page:
    doc: Doc
    number: int
    image: Image.Image
    words: list[Word] = field(default_factory=list)
    native_text: str = ''
    ocr_text: str = ''
    category: str = ''
    detection: str = ''
    namuna12_y: int | None = None
    rotated: int = 0

ALLOWED = {"LAND_TYPE_1", "LAND_TYPE_2", "LAND_TYPE_3"}
EXTRACTOR_VERSION = '1.0.0-source-crops'


@dataclass
class StripChoice:
    header_box: tuple[int, int, int, int]
    record_box: tuple[int, int, int, int]
    detail_box: tuple[int, int, int, int] | None
    method: str
    evidence: str
    target_row_verified: bool
    detected_12_boundary: int | None = None


def number(value: Any) -> str:
    raw = unicodedata.normalize('NFKC', str(value or '')).replace('\u200d', '').replace('\u200c', '')
    out = []
    for ch in raw:
        try:
            out.append(str(unicodedata.decimal(ch)))
        except (TypeError, ValueError):
            out.append(ch)
    raw = ''.join(out).replace('／','/').replace('\\','/').replace('-', '/')
    return re.sub(r'[^0-9a-zA-Z\u0900-\u097f/]+', '', raw).casefold().strip('/')


def dotted(value: Any) -> str:
    """Unicode digits while preserving separators in area notation."""
    raw=unicodedata.normalize('NFKC',str(value or ''))
    result=[]
    for ch in raw:
        try: result.append(str(unicodedata.decimal(ch)))
        except (TypeError,ValueError): result.append(ch)
    return re.sub(r'\s+','', ''.join(result))


def equivalent(a: Any, b: Any) -> bool:
    return bool(number(a)) and number(a) == number(b)


def clip_box(box: tuple[float, float, float, float], size: tuple[int, int], min_h=18):
    W, H = size
    x1, y1, x2, y2 = box
    x1, x2 = max(0, round(x1)), min(W, round(x2))
    y1, y2 = max(0, round(y1)), min(H, round(y2))
    if x2-x1 < 25 or y2-y1 < min_h:
        raise ValueError('Crop would be too small or empty')
    return x1, y1, x2, y2


def normalized_box(b, size):
    W,H=size
    return clip_box((b[0]*W, b[1]*H, b[2]*W, b[3]*H),size)


def _pdf_words(page):
    """Read PDF word geometry directly, mapped to the rendered page image size."""
    if not page.doc.name.lower().endswith('.pdf'):
        return []
    try:
        import pymupdf
        with pymupdf.open(stream=page.doc.data, filetype='pdf') as doc:
            i=page.number-1
            if i<0 or i>=len(doc):
                return []
            src=doc[i]
            sx=page.image.width/src.rect.width
            sy=page.image.height/src.rect.height
            words=[]
            for x0,y0,x1,y1,val,*_ in src.get_text('words'):
                words.append({'text':str(val),'x':x0*sx,'y':y0*sy,
                              'r':x1*sx,'b':y1*sy,'cx':(x0+x1)*sx/2,
                              'cy':(y0+y1)*sy/2})
            return words
    except Exception:
        return []


def _ocr_words(page):
    return [{'text':w.text,'x':w.x,'y':w.y,'r':w.x+w.w,'b':w.y+w.h,
             'cx':w.x+w.w/2,'cy':w.y+w.h/2}
            for w in getattr(page,'words',[]) if getattr(w,'source','') in {'ocr','ocr_run'}]


def _only_above_12(words, boundary):
    if boundary is None:
        return words
    return [w for w in words if w['cy'] < boundary-6]


def _best_unique(items, pref=None):
    if not items:
        return None
    items = sorted(items, key=pref or (lambda w:(w['cy'],w['x'])))
    if len(items)>1 and abs(items[0]['cy']-items[1]['cy'])<6:
        return None
    return items[0]


def _row_bounds(anchor, nearby, W, H, base_top, base_bottom, upper_extend, lower_extend):
    """Use neighbouring row IDs to protect row identity; allow multiline names."""
    cy=anchor['cy']
    col=[w for w in nearby if w is not anchor
         and abs(w['cx']-anchor['cx'])< W*.07
         and abs(w['cy']-cy)>max(9,H*.012)
         and re.fullmatch(r'[0-9]+(?:/[0-9\u0900-\u097f]+)*',number(w['text']))]
    prev=max((w['cy'] for w in col if w['cy'] < cy), default=None)
    nxt=min((w['cy'] for w in col if w['cy'] > cy), default=None)
    top=(prev+cy)/2 if prev is not None else cy-upper_extend*H
    bottom=(nxt+cy)/2 if nxt is not None else cy+lower_extend*H
    top=max(base_top*H, top- H*.008)
    bottom=min(base_bottom*H, bottom+H*.012)
    if top >= cy-6:
        top=max(base_top*H,cy-H*.025)
    if bottom <= cy+6:
        bottom=min(base_bottom*H,cy+H*.045)
    return top,bottom


def _native_7(page, survey, khata, boundary):
    """Generalized version of attached_ownership_crops from the supplied script.

    Khata is the record/ownership-table number, *not* the Gat/survey.
    Only set verified when the header survey and target Khata/area row align.
    """
    W,H=page.image.size
    words=_only_above_12(_pdf_words(page),boundary)
    if not words:
        return None
    # PDF extraction for Marathi glyphs can be corrupted. Use numeric geometry
    # ONLY for row targeting; pixel crops remain the evidence of the area.
    headers=[w for w in words if 0.10*H < w['cy'] < .27*H and
             .12*W < w['cx'] < .67*W and (equivalent(w['text'],survey) or
                  (number(w['text']).startswith(number(survey)+'/') and number(survey)))]
    # Some old PDF font mappings corrupt Marathi while leaving the row's
    # numeric Khata and area intact. Read the title-survey with local OCR too.
    if not headers:
        headers=[w for w in _ocr_words(page) if .10*H < w['cy'] < .27*H and
                 .10*W < w['cx'] < .68*W and
                 (equivalent(w['text'],survey) or
                  (number(survey) and number(w['text']).startswith(number(survey)+'/')))]
    accounts=[w for w in words if .215*H < w['cy'] < .81*H and
              .105*W < w['cx'] < .38*W and re.fullmatch(r'[0-9]+',number(w['text']))]
    hits=[w for w in accounts if equivalent(w['text'],khata)] if khata else []
    # If no Khata, do not select a random owner row. Caller may crop a broad view.
    if len(hits)!=1:
        return None
    anchor=hits[0]
    top,bottom=_row_bounds(anchor,accounts,W,H,.21,.82,.035,.12)
    # The original source uses क्षेत्र x=.432..509 and adjacent आकार x=.528..
    # Keep both for column mapping, but area DETAIL only if a unique same-row
    # compound area is visible in the correct central क्षेत्र column.
    area=[w for w in words if .41*W < w['cx'] < .53*W and
          abs(w['cy']-anchor['cy']) < max(H*.016,anchor['b']-anchor['y'])*1.3 and
          re.fullmatch(r'[0-9]+\.[0-9]{2}\.[0-9]{2}',dotted(w['text']))]
    cell=_best_unique(area, lambda v: abs(v['cy']-anchor['cy']))
    # Maintain enough horizontal content for owner names, area and assessment.
    header=normalized_box((.01,.065,.99,.32),(W,H))
    record=clip_box((.10*W,top,.89*W,bottom),(W,H))
    detail=None
    if cell is not None:
        detail=clip_box((max(.40*W,cell['x']-16),max(top,cell['y']-H*.006),
                         min(.55*W,cell['r']+16),min(bottom,cell['b']+H*.012)),(W,H),min_h=12)
    verified=bool(headers) and cell is not None
    reason=(f"Khata {khata} positioned in ownership table; "
            f"Gat/survey header {'matched' if headers else 'not confirmed by PDF text'}; "
            f"same-row क्षेत्र cell {'found' if cell else 'not confirmed'}")
    return StripChoice(header,record,detail,'EXTRACTOR_FORM7_KHATA_GEOMETRY',reason,verified,boundary)


def _native_8a(page,survey,khata,boundary):
    """8-A row logic adapted from form_8a_details: locate survey IN table,
    retain the 3अ/3ब/3क column labels and the whole matching row.
    Khata in the heading is not confused with an 8-A survey row.
    """
    W,H=page.image.size
    words=_only_above_12(_pdf_words(page),boundary)
    if not words or not survey:
        return None
    # 8-A header खातेदार area is often y<.37, while survey rows begin lower.
    table=[w for w in words if H*.34 < w['cy'] < H*.93 and w['cx'] < W*.52]
    candidate=[w for w in table if equivalent(w['text'],survey)]
    if len(candidate)!=1:
        return None
    target=candidate[0]
    # Check header Khata independently. It often lives near 'खाते क्रमांक'.
    khata_header=[w for w in words if .02*H < w['cy'] < .38*H and
                  equivalent(w['text'],khata)] if khata else []
    # 8-A target row must not be mistaken for an एकूण totals line.
    row_words=[w for w in words if abs(w['cy']-target['cy'])<max(.012*H,target['b']-target['y'])*1.15]
    if any('एकूण' in w['text'] or 'एकुन' in w['text'] for w in row_words):
        return None
    top,bottom=_row_bounds(target,table,W,H,.33,.96,.032,.048)
    header=normalized_box((.012,.015,.986,min(.66,max(.37,(top/H)-.014))),(W,H))
    record=clip_box((.016*W,top,.985*W,bottom),(W,H))
    reason=(f"Exact survey {survey} located in 8-A data table; "
            f"header Khata {khata or '(not supplied)'} {'seen' if khata_header else 'not confirmed'}")
    return StripChoice(header,record,None,'EXTRACTOR_FORM8A_SURVEY_ROW',reason,
                       bool(khata_header) if khata else True,boundary)


def _ocr_row(page,category,survey,khata,boundary):
    """Fallback to OCR coordinates when PDF text has no usable target row.
    Unlike fixed geometry, does not claim a target from neighbouring numbers.
    """
    W,H=page.image.size
    words=_only_above_12(_ocr_words(page),boundary)
    if category=='LAND_TYPE_2':
        # Survey in an 8-A row; Khata often in the heading, not beside the row.
        row=[w for w in words if H*.32 < w['cy'] < H*.94 and w['cx']<W*.65 and equivalent(w['text'],survey)]
        header_k=[w for w in words if H*.01<w['cy']<H*.37 and equivalent(w['text'],khata)] if khata else []
        if len(row)!=1: return None
        anchor=row[0]
        # Find every survey ID in the SAME printed column, not just the
        # requested number; these neighbour rows bound the target strip.
        neighbors=[w for w in words if H*.32<w['cy']<H*.96 and
                   abs(w['cx']-anchor['cx'])<W*.06 and
                   re.fullmatch(r'[0-9]+(?:/[0-9\u0900-\u097f]+)*',number(w['text']))]
        top,bottom=_row_bounds(anchor,neighbors,W,H,.32,.96,.030,.037)
        return StripChoice(normalized_box((.01,.015,.98,max(.4,top/H-.012)),(W,H)),
                           clip_box((.02*W,top,.98*W,bottom),(W,H)),None,
                           'OCR_FORM8A_SURVEY_ROW',f"8-A OCR survey row {survey}; Khata header {'seen' if header_k else 'unconfirmed'}",
                           False,boundary)
    else:
        row=[w for w in words if H*.22 < w['cy'] < H*.84 and .08*W<w['cx']<.42*W and equivalent(w['text'],khata)] if khata else []
        if len(row)!=1: return None
        anchor=row[0]
        top,bottom=_row_bounds(anchor,row,W,H,.21,.85,.05,.10)
        return StripChoice(normalized_box((.01,.05,.98,.32),(W,H)),
                           clip_box((.09*W,top,.9*W,bottom),(W,H)),None,
                           'OCR_FORM7_KHATA_ROW',f"OCR Khata row {khata} found; PDF geometry not available",
                           False,boundary)


def _conservative(page,category,boundary,evidence):
    """Adapt detail_images overlap and form_8a_details bands to TWO strips.
    When there is no unique row, retain context and explicitly require review.
    """
    W,H=page.image.size
    if category=='LAND_TYPE_2':
        header=normalized_box((.012,.018,.985,.60),(W,H))
        record=normalized_box((.016,.50,.985,.96),(W,H))
        method='EXTRACTOR_8A_OVERLAP_CONTEXT'
    elif category=='LAND_TYPE_3':
        header=normalized_box((.015,.015,.98,.30),(W,H))
        record=normalized_box((.03,.22,.91,.77),(W,H))
        method='EXTRACTOR_OLD_FORM7_CONTEXT'
    else:
        header=normalized_box((.015,.027,.98,.32),(W,H))
        record=normalized_box((.025,.24,.90,.59),(W,H))
        method='EXTRACTOR_FORM7_CONTEXT'
    # Many full-page 7/12 PDFs have a short ownership table followed by a
    # watermark and large empty space. End near the last visible ownership
    # row, without applying an arbitrary fixed 0.78-page crop.
    if category in {'LAND_TYPE_1','LAND_TYPE_3'}:
        all_words=_only_above_12(_pdf_words(page)+_ocr_words(page),boundary)
        owner_row_nums=[w['cy']/H for w in all_words if .23*H < w['cy'] < .80*H and
                        ((.105*W < w['cx'] < .36*W and re.fullmatch(r'[0-9]+',number(w['text']))) or
                         (.41*W < w['cx'] < .58*W and
                          re.fullmatch(r'[0-9]+\.[0-9]{2}\.[0-9]{2}',dotted(w['text']))))]
        if owner_row_nums:
            top=max(.20,record[1]/H)
            last=min(.85,max(owner_row_nums)+.078)
            # A minimum of .13 page height retains multiline names and table
            # column headings even if only one owner/area cell was recognized.
            record=(record[0],round(top*H),record[2],round(min(.85,max(top+.13,last))*H))
    return StripChoice(header,record,None,method,
                       'No unique target row geometry; context crop only. '+str(evidence.get('reason','')),
                       False,boundary)


def _enforce_12(choice,page):
    """Apply a hard vertical barrier to BOTH strips, even on mixed pages."""
    boundary=page.namuna12_y
    if boundary is None: return choice
    ceiling=max(0,boundary-round(page.image.height*.012))
    if ceiling<page.image.height*.18:
        raise ValueError('Gaav Namuna 12 starts above ownership area; unsafe to crop')
    def safe(b):
        x1,y1,x2,y2=b
        if y1>=ceiling:
            return None
        if y2>ceiling:y2=ceiling
        return clip_box((x1,y1,x2,y2),page.image.size,min_h=12)
    first=safe(choice.header_box)
    second=safe(choice.record_box)
    if first is None:
        raise ValueError('Header crop lies within Gaav Namuna 12 section')
    if not second:
        # Entire record crop would belong to Namuna 12. Never use that area.
        raise ValueError('Target record crop lies within Gaav Namuna 12 section')
    return StripChoice(first,second,safe(choice.detail_box) if choice.detail_box else None,
                       choice.method+'+NAMUNA12_CEILING',choice.evidence+'; lower Namuna 12 section excluded',
                       choice.target_row_verified, boundary)


def select_land_strips(page,category,survey,subdivision,evidence=None):
    """Return safely cropped strips for the already-detected exact page."""
    if category not in ALLOWED:
        raise ValueError('Not an eligible land-record page: '+str(category))
    evidence=evidence or {}
    boundary=getattr(page,'namuna12_y',None)
    if category=='LAND_TYPE_2':
        choice=(_native_8a(page,survey,subdivision,boundary) or
                _ocr_row(page,category,survey,subdivision,boundary) or
                _conservative(page,category,boundary,evidence))
    else:
        choice=(_native_7(page,survey,subdivision,boundary) or
                _ocr_row(page,category,survey,subdivision,boundary) or
                _conservative(page,category,boundary,evidence))
    choice=_enforce_12(choice,page)
    return choice


def stack_strips(header: Image.Image,record: Image.Image,width: int=2600):
    """Source concept: two related crops on ONE white page, no geometry distortion."""
    header=header.convert('RGB');record=record.convert('RGB')
    maxw=max(header.width,record.width)
    factor=min(2.0,max(1.0,min(3200,width)/maxw))
    a=header.resize((round(header.width*factor),round(header.height*factor)),Image.Resampling.LANCZOS)
    b=record.resize((round(record.width*factor),round(record.height*factor)),Image.Resampling.LANCZOS)
    pad=26; label=45; gap=34
    sheet=Image.new('RGB',(max(a.width,b.width)+2*pad,a.height+b.height+2*label+3*pad+gap),'white')
    draw=ImageDraw.Draw(sheet)
    y=pad;draw.text((pad,y),'STRIP 1: DOCUMENT HEADER + FIELD LABELS',fill='#20304b');y+=label
    sheet.paste(a,(pad,y));draw.rectangle((pad-1,y-1,pad+a.width,y+a.height),outline='#9c9fac',width=2)
    y+=a.height+gap;draw.text((pad,y),'STRIP 2: MATCHED KHATA / SURVEY ROW + AREA',fill='#20304b');y+=label
    sheet.paste(b,(pad,y));draw.rectangle((pad-1,y-1,pad+b.width,y+b.height),outline='#9c9fac',width=2)
    return sheet




