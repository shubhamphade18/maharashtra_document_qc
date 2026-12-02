"""Detector-routed, coordinate-first land page crops. No OCR or network calls.
Coordinates are measured on the exact rendered image sent to the detector.
Geometry is not proof of document identity, field readability or target match.
"""
from __future__ import annotations
from dataclasses import dataclass
import cv2
import numpy as np
from PIL import Image

VERSION = 'adaptive_v1'

class UnsafeCrop(ValueError):
    pass

@dataclass
class Line:
    pos: int
    lo: int
    hi: int  # exclusive

@dataclass
class Crop:
    image: Image.Image
    method: str
    boxes: dict
    layout: dict


def _groups(indices):
    return [g for g in np.split(indices, np.where(np.diff(indices)>1)[0]+1) if len(g)]


def _lines(mask, horizontal, fraction):
    a = mask if horizontal else mask.T
    length = max(3, round(a.shape[1]*fraction))
    opened = cv2.morphologyEx(a, cv2.MORPH_OPEN, np.ones((1,length),np.uint8))
    out=[]
    for g in _groups(np.flatnonzero(opened.sum(axis=1)>=length)):
        xx=np.flatnonzero(opened[g].max(axis=0))
        if len(xx):
            out.append(Line(int(round(float(np.mean(g)))),int(xx[0]),int(xx[-1])+1))
    return out


def analyze(image):
    gray=cv2.cvtColor(np.asarray(image.convert('RGB')),cv2.COLOR_RGB2GRAY)
    h,w=gray.shape
    if min(w,h)<350:
        raise UnsafeCrop('Image too small for reliable geometry')
    mask=(gray<210).astype(np.uint8)
    horizontal=_lines(mask,True,.55)
    vertical=_lines(mask,False,.30)
    return gray,horizontal,vertical


def _near(value,expected,tolerance):
    return abs(value-expected)<=tolerance


def _unique(lines, expected, tolerance):
    found=[ln for ln in lines if abs(ln.pos-expected)<=tolerance]
    if len(found)!=1:
        raise UnsafeCrop('Required border/column not uniquely located')
    return found[0]


def _outer(gray, hs, vs):
    h,w=gray.shape
    candidates=[]
    for top in hs:
        if top.pos>h*.28 or top.hi-top.lo<w*.65:
            continue
        for bot in hs:
            if bot.pos-top.pos<h*.45 or abs(top.lo-bot.lo)>w*.015 or abs(top.hi-bot.hi)>w*.015:
                continue
            try:
                l=_unique(vs,top.lo,w*.012); r=_unique(vs,top.hi-1,w*.012)
            except UnsafeCrop:
                continue
            if any(v.lo>top.pos+h*.012 or v.hi<bot.pos-h*.012 for v in (l,r)):
                continue
            candidates.append((l.pos,top.pos,r.pos+1,bot.pos+1))
    if not candidates:
        raise UnsafeCrop('Closed outer document border not found')
    # Largest confirmed rectangle; table separators alone are not outer borders.
    return max(candidates,key=lambda b:(b[2]-b[0])*(b[3]-b[1]))


def _full(hs, box, w):
    l,t,r,b=box
    return [ln for ln in hs if t-3<=ln.pos<=b+3 and abs(ln.lo-l)<=w*.015 and abs(ln.hi-r)<=w*.015]


def _clip_box(box,size):
    l,t,r,b=map(int,box); w,h=size
    if not (0<=l<r<=w and 0<=t<b<=h):
        raise UnsafeCrop(f'Invalid crop coordinates: {box}')
    return (l,t,r,b)


def _last_ink(gray, box):
    """Trim only below the last visible ink; remove long ruled lines in the
    analysis mask, NOT in the delivered image. Keep watermarks if uncertain.
    """
    l,t,r,b=box; region=gray[t:b,l:r]; h,w=region.shape
    mask=(region<205).astype(np.uint8)
    horizontal=cv2.morphologyEx(mask,cv2.MORPH_OPEN,np.ones((1,max(3,round(w*.72))),np.uint8))
    vertical=cv2.morphologyEx(mask,cv2.MORPH_OPEN,np.ones((max(3,round(h*.70)),1),np.uint8))
    mask[(horizontal>0)|(vertical>0)]=0
    # No edge masking: names close to crop edges must still count as ink.
    rows=np.flatnonzero(mask.sum(axis=1)>0)
    if not len(rows):
        raise UnsafeCrop('No visible content in required body')
    return min(b,t+int(rows[-1])+1+max(12,round(h*.025)))


def _merge(image,header,body):
    a=image.crop(header); b=image.crop(body)
    gap=12; width=max(a.width,b.width)
    merged=Image.new('RGB',(width,a.height+gap+b.height),'white')
    merged.paste(a,((width-a.width)//2,0)); merged.paste(b,((width-b.width)//2,a.height+gap))
    return merged


def _crop7(image,gray,hs,vs,outer):
    """Preserve the whole ownership table, not a guessed single farmer row."""
    h,w=gray.shape; l,t,r,b=outer; bw=r-l; bh=b-t
    full=_full(hs,outer,w)
    # Standard form proportions relative to measured document border.
    # Calibrated from the supplied Form 7 cropper and sample PDF.
    if len(full)!=6 or not (.70<=bw/bh<=1.06):
        raise UnsafeCrop('Not the supported six-border Form 7 layout')
    for ln,expected in zip(full,(0,.160,.194,.223,.957,1)):
        if not _near((ln.pos-t)/bh,expected,.035):
            raise UnsafeCrop('Form 7 horizontal structure differs from template')
    header_end, table_top, labels_end, table_end=[ln.pos for ln in full[1:5]]
    inner=[v for v in vs if l+bw*.04<v.pos<r-bw*.04 and
           v.lo<=table_top+h*.015 and v.hi>=table_end-h*.015]
    if len(inner)!=2:
        raise UnsafeCrop('Ownership side borders not uniquely confirmed')
    left,right=sorted(inner,key=lambda v:v.pos)
    if not (.085<(left.pos-l)/bw<.23 and .60<(right.pos-l)/bw<.84):
        raise UnsafeCrop('Ownership columns outside safe template ranges')
    pad=max(3,round(w*.003)); ypad=max(3,round(h*.003))
    standard=all((_near(w/h,.776,.025),
        _near(l/w,.026,.012),_near(t/h,.052,.012),_near(r/w,.923,.012),
        _near(header_end/h,.183,.012),_near(table_top/h,.211,.012),
        _near(left.pos/w,.149,.012),_near(right.pos/w,.697,.012)))
    # Standard crop to Aakar, but only if the cut is in a clean gutter.
    # The wider dynamic path retains the full owner/area/assessment section.
    endx=right.pos+pad; method='DYNAMIC_7_OWNERSHIP'
    if standard:
        proposed=round(w*.565)+pad
        if left.pos+pad<proposed<right.pos-pad:
            cut=gray[table_top:table_end,max(0,proposed-pad):proposed+pad]
            mask=(cut<180).astype(np.uint8)
            # Ignore horizontal rulings at the cut; any other ink makes the
            # narrow crop unsafe (including an unusually long name).
            row_ink=mask.sum(axis=1)
            mask[row_ink>=cut.shape[1]*.8]=0
            # Remove dashed horizontal separators only when they span much of
            # the ownership table; don't mistake short text strokes for rules.
            bodymask=(gray[table_top:table_end,left.pos:right.pos]<180).astype(np.uint8)
            bridged=cv2.morphologyEx(bodymask,cv2.MORPH_CLOSE,np.ones((1,max(3,round(w*.008))),np.uint8))
            ruled=cv2.morphologyEx(bridged,cv2.MORPH_OPEN,np.ones((1,max(3,round(bodymask.shape[1]*.65))),np.uint8))
            rule_rows=ruled.sum(axis=1)>bodymask.shape[1]*.65
            mask[rule_rows]=0
            if not np.any(mask):
                endx=proposed; method='STATIC_7_AAKAR'
    # A shifted margin with confirmed side borders uses measured coordinates.
    header=_clip_box((max(0,l-pad),max(0,t-ypad),min(w,r+pad),header_end+ypad),image.size)
    body=_clip_box((max(0,left.pos-pad),table_top-ypad,min(w,endx),table_end),image.size)
    last=_last_ink(gray,body)
    body=(body[0],body[1],body[2],min(body[3],max(last,labels_end+round(h*.035))))
    if body[3]<=labels_end:
        raise UnsafeCrop('Table data not retained')
    out=_merge(image,header,body)
    return Crop(out,method,{'header':header,'body':body},
                {'standard_template':standard,'outer_border':outer,'ownership_sides':[left.pos,right.pos],
                 'table_top':table_top,'table_end':table_end,'horizontal_lines':[x.pos for x in full]})


def _crop8(image,gray,hs,vs,outer):
    h,w=gray.shape; l,t,r,b=outer; bw=r-l; bh=b-t
    full=_full(hs,outer,w)
    if len(full)<6 or not (.65<=bw/bh<=1.45):
        raise UnsafeCrop('8A table structure incomplete')
    edge=max(3,round(h*.003))
    start=full[-2].pos+edge; end=full[-1].pos-edge
    if not (.35<(start-t)/bh<.85 and end-start>.08*h):
        raise UnsafeCrop('8A totals/note region not reliable')
    # Side borders must extend across the complete note/blank section.
    inset=max(3,round(bw*.012))
    region=gray[start:end,l+inset:r-inset]
    rows=np.flatnonzero((region<190).sum(axis=1)>max(2,round(w*.001)))
    if not len(rows) or rows[0]>.035*h:
        raise UnsafeCrop('Note text not found immediately below totals')
    # Preserve multiple note lines and any uncertain extra ink rather than
    # silently cutting after just the first line. Require a true blank tail.
    bottom=start+int(rows[-1])+1
    if end-bottom<.055*h:
        raise UnsafeCrop('No safe blank section after 8A note')
    pad=max(3,round(h*.006))
    box=_clip_box((max(0,l-pad),max(0,t-pad),min(w,r+pad),min(h,bottom+pad)),image.size)
    return Crop(image.crop(box),'DYNAMIC_8A_NOTE',{'page':box},
                {'outer_border':outer,'horizontal_lines':[x.pos for x in full],
                 'note_start':start,'note_end':bottom,'note_detection':'geometry, not OCR'})


def _crop_upright(image, category):
    image=image.convert('RGB')
    if category not in {'LAND_TYPE_1','LAND_TYPE_2'}:
        raise UnsafeCrop('Old/unknown form: preserve full page')
    gray,hs,vs=analyze(image)
    outer=_outer(gray,hs,vs)
    result=(_crop7(image,gray,hs,vs,outer) if category=='LAND_TYPE_1' else
            _crop8(image,gray,hs,vs,outer))
    if result.image.width*result.image.height>=image.width*image.height*.95:
        raise UnsafeCrop('Crop has no meaningful pixel reduction')
    result.layout.update({'source_size':list(image.size),'aspect_ratio':round(image.width/image.height,5),
                          'validation':'geometry passed; target row not independently verified'})
    return result


def crop_page(image, category):
    """Try original orientation first, then validated cardinal rotations.
    If no unique rotated layout passes, fail closed to the source page.
    Coordinates in Crop.boxes always refer to the chosen oriented raster.
    """
    image=image.convert('RGB')
    if category not in {'LAND_TYPE_1','LAND_TYPE_2'}:
        raise UnsafeCrop('Old/unknown form: preserve full page')
    try:
        result=_crop_upright(image,category)
        result.layout['rotation_applied_ccw']=0
        result.layout['coordinate_space']='original rendered raster'
        return result
    except UnsafeCrop as original_error:
        candidates=[]
        for angle,op in ((90,Image.Transpose.ROTATE_90),(180,Image.Transpose.ROTATE_180),(270,Image.Transpose.ROTATE_270)):
            try:
                result=_crop_upright(image.transpose(op),category)
                result.layout.update({'rotation_applied_ccw':angle,'coordinate_space':'rotated rendered raster',
                                      'original_raster_size':list(image.size)})
                candidates.append(result)
            except UnsafeCrop:
                pass
        if len(candidates)==1:
            return candidates[0]
        raise UnsafeCrop(f'{original_error}; no unique validated rotated layout') from original_error


def mixed_ceiling(image, ratio):
    """Corroborate a detected mixed-page boundary with a unique long rule.
    No crop is permitted when the boundary cannot be confirmed geometrically.
    """
    gray,hs,_=analyze(image)
    h,w=gray.shape
    target=h*ratio
    matches=[ln for ln in hs if abs(ln.pos-target)<=h*.018 and ln.hi-ln.lo>=w*.70]
    if len(matches)!=1 or matches[0].pos<h*.25:
        raise UnsafeCrop('Mixed 7/12 boundary not uniquely corroborated by a full-width rule')
    return matches[0].pos
