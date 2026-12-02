"""Evidence comparison helpers; no reference value is ever used as extraction."""
import re
import unicodedata
from difflib import SequenceMatcher


def name_tokens(value):
    value = unicodedata.normalize('NFKC', str(value or '')).casefold()
    try:
        from unidecode import unidecode
        value = unidecode(value).lower()
    except ImportError:
        pass
    return re.findall(r'[^\W\d_]+',value,flags=re.UNICODE)


def phonetic(token):
    # Marathi romanization commonly adds inherent vowels and h for aspiration.
    # This is supporting evidence only, never used for identifiers.
    token = token.replace('ph','f').replace('sh','s').replace('ch','c')
    token = re.sub(r'([kgtdpb])h',r'\1',token)
    token = re.sub('[aeiou]','',token)
    return re.sub(r'(.)\1+',r'\1',token)


def name_similarity(reference, actual):
    a,b=name_tokens(reference),name_tokens(actual)
    if not a or len(a)!=len(b): return 0.0
    def sim(x,y):
        if x==y: return 100.0
        px,py=phonetic(x),phonetic(y)
        if px and px==py and len(px)>=2: return 95.0
        return 100*SequenceMatcher(None,x,y).ratio()
    # Distinctive conflicting surname/other component cannot be averaged away.
    return min(sim(x,y) for x,y in zip(a,b))


def name_status(reference, names, model_flag, complete):
    if not reference or not names: return -1
    scores=[name_similarity(reference,n) for n in names]
    threshold=90
    if any(name_tokens(reference)==name_tokens(n) for n in names): return 1
    if max(scores)>=threshold: return 1
    # Model-assisted Marathi-English equivalence for real extracted names only.
    # No fuzzy approval for clear different names; uncertain cases are review.
    if model_flag==1 and max(scores)>=75: return 1
    if model_flag==0 and complete and max(scores)<75: return 0
    return -1
