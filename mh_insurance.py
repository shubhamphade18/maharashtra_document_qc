"""Final, consent-adjusted area rule. Decimal inputs and exact rational comparisons."""
from decimal import Decimal
from fractions import Fraction

HEADERS = ['Over Insurance Area', 'Insurance Remaining Farmer Count',
           'Insurance Sahamati Count Used', 'Exact Area']


def calculate_insurance(area, land_count, sahamati_count, insured):
    """Return exact-area decision, never divide by zero or clamp invalid counts.

    Policy for zero remaining owners: the full recorded area is available,
    i.e. effective divisor 1. No consent document is represented by count 0;
    unknown/unverified consent by None. No rounding before comparison.
    """
    result = dict(remaining_count=None, sahamati_count=sahamati_count,
                  allowed_area=None, over_insurance_area=None,
                  over_insurance='', area_match=-1, reason='')
    if type(land_count) is not int or land_count < 1:
        result['reason'] = 'Verified land farmer count unavailable'
        return result
    if type(sahamati_count) is not int or sahamati_count < 0:
        result['reason'] = 'Verified Sahamati farmer count unavailable'
        return result
    remaining = land_count - sahamati_count
    if remaining < 0:
        result['reason'] = 'Sahamati farmer count exceeds land farmer count'
        return result
    result['remaining_count'] = remaining
    if (not isinstance(area, Decimal) or not area.is_finite() or area < 0 or
        not isinstance(insured, Decimal) or not insured.is_finite() or insured < 0):
        result['reason'] = 'Land area or reference insured area unavailable/invalid'
        return result
    divisor = max(1, remaining)
    exact = area / Decimal(divisor)
    # Compare exact fractions without Decimal context rounding.
    difference = Fraction(insured) - Fraction(area) / divisor
    over = difference > 0
    result.update(allowed_area=exact, area_match=0 if over else 1,
                  over_insurance='Over Insurance' if over else 'All OK',
                  over_insurance_area=Decimal(difference.numerator) / Decimal(difference.denominator) if over else Decimal(0),
                  reason=(f'Land count {land_count} - Sahamati count {sahamati_count} = {remaining}; '
                          f'area {area} / {divisor} = {exact}; insured {insured}' +
                          ('; zero-count policy: full recorded area' if remaining == 0 else '')))
    return result
