"""Read native PDF spans as optional same-page evidence. Adapted from supplied M42 decoder.
No master data, no font files shipped, and no automatic QC from decoded text.
"""
from __future__ import annotations
import re, io, hashlib, json, unicodedata
from collections import defaultdict
from typing import Any, Dict, List, Optional, Tuple
from fontTools.ttLib import TTFont
from fontTools.pens.recordingPen import RecordingPen

SPECIAL_GLYPH_TEXT = {
    "space": " ", "zero": "0", "one": "1", "two": "2", "three": "3",
    "four": "4", "five": "5", "six": "6", "seven": "7", "eight": "8",
    "nine": "9", "period": ".", "comma": ",", "slash": "/", "hyphen": "-",
    "parenleft": "(", "parenright": ")", "asterisk": "*", "colon": ":",
    "plus": "+", "quotedbl": '"', "bracketleft": "[", "bracketright": "]",
    "glyph00473": "्",
}


def glyph_name_to_unicode(name: str) -> Optional[str]:
    if name in SPECIAL_GLYPH_TEXT:
        return SPECIAL_GLYPH_TEXT[name]
    if name.startswith("uni") and len(name) >= 7 and (len(name) - 3) % 4 == 0:
        try:
            return "".join(chr(int(name[i:i + 4], 16)) for i in range(3, len(name), 4))
        except ValueError:
            return ""
    if re.fullmatch(r"u[0-9A-Fa-f]{4,6}", name):
        try:
            return chr(int(name[1:], 16))
        except ValueError:
            return ""
    return None


def build_reverse_ligature_map(font: TTFont) -> Dict[str, List[List[str]]]:
    reverse: Dict[str, List[List[str]]] = defaultdict(list)
    if "GSUB" not in font:
        return reverse
    try:
        lookups = font["GSUB"].table.LookupList.Lookup
    except Exception:
        return reverse
    for lookup in lookups:
        if getattr(lookup, "LookupType", None) != 4:
            continue
        for subtable in lookup.SubTable:
            for first, ligatures in getattr(subtable, "ligatures", {}).items():
                for ligature in ligatures:
                    reverse[ligature.LigGlyph].append([first] + list(ligature.Component))
    return reverse


def glyph_unicode(
    glyph_name: str,
    reverse_ligatures: Dict[str, List[List[str]]],
    memo: Dict[str, str],
    stack: Tuple[str, ...] = (),
) -> str:
    if glyph_name in memo:
        return memo[glyph_name]
    if glyph_name in stack:
        return ""

    direct = glyph_name_to_unicode(glyph_name)
    if direct is not None:
        memo[glyph_name] = direct
        return direct

    best = ""
    for sequence in reverse_ligatures.get(glyph_name, []):
        candidate = "".join(
            glyph_unicode(part, reverse_ligatures, memo, stack + (glyph_name,))
            for part in sequence
        )
        if len(candidate) > len(best):
            best = candidate
    memo[glyph_name] = best
    return best


def glyph_signature(font: TTFont, glyph_name: str) -> str:
    try:
        pen = RecordingPen()
        font.getGlyphSet()[glyph_name].draw(pen)
        payload = []
        if not pen.value: return ""
        for operation, points in pen.value:
            payload.append(
                (operation, tuple((round(float(x), 3), round(float(y), 3)) for x, y in points))
            )
        return hashlib.sha1(json.dumps(payload, separators=(",", ":")).encode("utf-8")).hexdigest()
    except Exception:
        return ""


def decode_gid(
    font: TTFont,
    gid: int,
    shape_reference: Dict[str, str],
    reverse: Dict[str, List[List[str]]],
    memo: Dict[str, str],
    cache: Dict[int, str],
) -> str:
    if gid in cache:
        return cache[gid]

    # GID 3 is the whitespace glyph in Sakal Marathi subset fonts. Its outline
    # is empty and can otherwise collide with another empty glyph during shape matching.
    if gid == 3:
        cache[gid] = " "
        return " "

    glyphs = font.getGlyphOrder()
    if gid < 0 or gid >= len(glyphs):
        cache[gid] = ""
        return ""

    glyph_name = glyphs[gid]
    decoded = glyph_unicode(glyph_name, reverse, memo)
    if not decoded:
        signature = glyph_signature(font, glyph_name)
        decoded = shape_reference.get(signature, "")
    cache[gid] = decoded
    return decoded


def normalise_decoded_devanagari(value: Any) -> str:
    """
    Sakal legacy ligature order can produce 'दर्' for visually printed 'द्र'.
    This normalises the decoded document text only; it does not use master data.
    """
    text = unicodedata.normalize("NFC", str(value or ""))
    text = re.sub(r"([\u0915-\u0939])र्", r"\1्र", text)
    text = re.sub(r"ि([\u0915-\u0939])", r"\1ि", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text



def native_page_hint(pdf, page_index, shape_reference=None):
    """Preserve coordinates and distinguish unknown glyphs; only send legible spans."""
    page=pdf[page_index]
    try:
        fonts={}
        seen={}
        for f in page.get_fonts(full=True):
            if 'Sakal Marathi' not in str(f[3]) or f[2]!='Type0': continue
            blob=pdf.extract_font(f[0])[3]
            if not blob: continue
            name=str(f[3]).split('+')[-1]
            digest=hashlib.sha256(blob).hexdigest()
            if name in seen:
                if seen[name]!=digest: fonts[name]=None
                continue
            seen[name]=digest
            fonts[name]=TTFont(io.BytesIO(blob))
        lines=[]
        decoders={name:(build_reverse_ligature_map(font),{}, {}) for name,font in fonts.items() if font is not None}
        for span in page.get_texttrace():
            if span.get('type') != 0: continue
            name=str(span.get('font','')).split('+')[-1]
            chars=span.get('chars',[])
            if 'Sakal Marathi' in name:
                font=fonts.get(name)
                if font is None: continue
                reverse,memo,cache=decoders[name]
                decoded=[decode_gid(font,int(c[1]),shape_reference or {},reverse,memo,cache) for c in chars]
                # Do not quietly drop unknown glyphs, which could change a number.
                value=normalise_decoded_devanagari(''.join(c if c else '�' for c in decoded))
                if '�' in value or not value: continue
            else:
                value=''.join(chr(c[0]) for c in chars if 32<=c[0]<=0x10ffff).strip()
                if not value or '�' in value: continue
            x,y,*_=span['bbox']
            lines.append((y,x,value))
        return '\n'.join(f'y={y/page.rect.height*100:.1f}%, x={x/page.rect.width*100:.1f}%: {v}' for y,x,v in sorted(set(lines)))[:16000]
    except Exception:
        # OCR and original image remain available even for unsupported fonts.
        return ''


def build_outline_reference(docs):
    """Cross-font glyph outlines only, never document names/areas or master values.
    Ambiguous shapes are omitted instead of selecting one of several characters.
    """
    import pymupdf
    seen=set(); candidates=defaultdict(set)
    for doc in docs:
        if doc.extension!='.pdf': continue
        try:
            with pymupdf.open(stream=doc.content,filetype='pdf') as pdf:
                for page in pdf:
                    for f in page.get_fonts(full=True):
                        if f[2]!='Type0' or 'Sakal Marathi' not in str(f[3]): continue
                        blob=pdf.extract_font(f[0])[3]
                        if not blob: continue
                        digest=hashlib.sha256(blob).hexdigest()
                        if digest in seen: continue
                        seen.add(digest)
                        font=TTFont(io.BytesIO(blob)); reverse=build_reverse_ligature_map(font); memo={}
                        for glyph in font.getGlyphOrder():
                            value=glyph_unicode(glyph,reverse,memo)
                            if not value: continue
                            sig=glyph_signature(font,glyph)
                            if sig: candidates[sig].add(value)
        except Exception:
            continue
    return {sig:next(iter(values)) for sig,values in candidates.items() if len(values)==1}


def target_row_hint(native, survey, khata, equal):
    """Conservative Form 7 row anchor from position-preserving transcript.
    No inference for other formats, compound owner groups or absent headings.
    This is a locator aid, not proof of active status or final area.
    """
    rows=[]
    for line in native.splitlines():
        m=re.fullmatch(r'y=([\d.]+)%, x=([\d.]+)%: (.+)',line)
        if m: rows.append((float(m[1]),float(m[2]),m[3]))
    if not any('अधिकार अभिलेख' in t or 'गाव नमुना सात' in t for _,_,t in rows): return {}
    survey_labels=[(y,x) for y,x,t in rows if ('गट क्रमांक' in t or 'भूमापन क्रमांक' in t) and y<25]
    accounts=[(y,x) for y,x,t in rows if re.fullmatch(r'खाते\s*(?:क्र\.?|क्रमांक)',t) and y<40]
    owners=[(y,x) for y,x,t in rows if 'भोगवटादाराचे नाव' in t and y<40]
    areas=[(y,x) for y,x,t in rows if t=='क्षेत्र' and y<40]
    if len(accounts)!=1 or len(owners)!=1: return {}
    ay,ax=accounts[0]; oy,ox=owners[0]
    area_heads=[x for y,x in areas if abs(y-ay)<1 and x>ox]
    if len(area_heads)!=1 or abs(oy-ay)>1: return {}
    area_x=area_heads[0]
    survey_values=[t for y,x,t in rows if any(abs(y-sy)<.7 and sx<x<sx+30 for sy,sx in survey_labels) and equal(survey,t)]
    if not survey_values: return {}
    anchors=[(y,x,t) for y,x,t in rows if y>ay and abs(x-ax)<4 and equal(khata,t)]
    if len(anchors)!=1: return {}
    y,x,raw=anchors[0]
    owner_cells=[t for ry,rx,t in rows if abs(ry-y)<.6 and x+2<rx<area_x-2 and any('\u0904'<=ch<='\u0939' for ch in t)]
    area_cells=[t for ry,rx,t in rows if abs(ry-y)<.6 and abs(rx-area_x)<4 and re.fullmatch(r'[0-9०-९]+(?:\.[0-9०-९]+){1,2}',t)]
    if not owner_cells: return {}
    return {'survey':survey_values[0],'khata':raw,'y_pct':y,'owner_row_text':owner_cells,'same_row_area_candidates':area_cells,
            'warning':'Inspect full exact owner group and cancellation visually; group area may be below this row.'}
