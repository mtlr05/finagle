'''Turn a validated case into constructor arguments and an ordered method list.

The company class replays capital actions in a fixed order and keeps only the
last debt target and the last distribution. The case therefore carries intents,
and this module is the only place those intents become method calls.
'''

import copy
import math

from finagle.agent.schema import is_leaf, unwrap

# A path from one of these was stated. An assumption, or a filing figure
# repeated with no path attached, was not.
_STATED_SOURCES = ('prompt', 'article', 'attachment')
_ASSUMED_PATHS = (
    ('capex', 'forecast_capex'),
    ('sbc', 'forecast_sbc'),
)


class CompileError(ValueError):
    '''The case cannot be compiled into company method calls.'''


def normalize_assumed_paths(case):
    '''Cut an unstated capex or stock-based-compensation path back to year 0.

    Returns ``(case, warnings)``. ``case`` is a deep copy. A path is cut when
    its source is ``assumption`` and it already covers every year, or when it
    repeats the year-0 amount and the source is not ``prompt``, ``article``,
    or ``attachment``. A path a source stated is kept, including a full list.
    Running this twice leaves the case as the first run left it.
    '''
    if not isinstance(case, dict):
        return case, []
    case = copy.deepcopy(case)
    year = _whole_year(case.get('year'))
    baseline = case.get('baseline') if isinstance(case.get('baseline'), dict) else {}
    forecast = case.get('forecast')
    if not isinstance(forecast, dict):
        return case, []

    warnings = []
    for name, method in _ASSUMED_PATHS:
        node = forecast.get(name)
        if not is_leaf(node):
            continue
        values = node.get('value')
        if not isinstance(values, list) or len(values) <= 1:
            continue
        year0 = _year0_amount(baseline.get(name))
        if year0 is None:
            continue
        source = node.get('source')
        repeats = all(_same_number(item, year0) for item in values)
        full = source == 'assumption' and year is not None and len(values) == year + 1
        if source in _STATED_SOURCES or not (full or repeats):
            continue
        evidence = (
            'forecast.%s was a path no source stated, so it was cut back to '
            'year 0 and %s extends it.' % (name, method)
        )
        forecast[name] = {
            'value': [year0],
            'source': 'assumption',
            'evidence': evidence,
        }
        warnings.append(evidence)
    return case, warnings


def _whole_year(value):
    if isinstance(value, bool) or not isinstance(value, int):
        return None
    if value < 1:
        return None
    return value


def _year0_amount(node):
    if not is_leaf(node):
        return None
    value = node.get('value')
    if isinstance(value, list):
        value = value[0] if value else None
    if _is_number(value):
        return value
    return None


def _same_number(left, right):
    if not _is_number(left) or not _is_number(right):
        return False
    return math.isclose(float(left), float(right), rel_tol=1e-9, abs_tol=1e-9)


def compile_case(case):
    '''Return financials, constructor kwargs, and steps for ``run_case``.

    Steps that need the financials dict set ``pass_financials``. Acquisition
    steps that still need a fraction set ``resolve_frac``; the runner fills
    ``ebitda_frac`` from EBITDA in the deal year just before that deal.

    An assumed capex or stock-based-compensation path is cut back to year 0
    first, so ``forecast_capex`` and ``forecast_sbc`` still run.
    '''
    if not isinstance(case, dict):
        raise CompileError('case must be an object')
    case, _warnings = normalize_assumed_paths(case)
    data = unwrap(case)
    path = data.get('path') or 'ebitda'
    if path == 'earnings':
        return _compile_earnings(data)
    if path == 'fcfe':
        return _compile_fcfe(data)
    if path != 'ebitda':
        raise CompileError('path must be ebitda, earnings, or fcfe')
    return _compile_ebitda(data)


def _require(data, *keys):
    current = data
    walked = []
    for key in keys:
        walked.append(key)
        if not isinstance(current, dict) or key not in current or current[key] is None:
            raise CompileError('case is missing %s' % '.'.join(walked))
        current = current[key]
    return current


def _as_list(value):
    if isinstance(value, list):
        return list(value)
    return [value]


def _is_number(value):
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def _passthrough_needed(data):
    '''A full capex list still has to store a non-zero pass-through for the plug.'''
    lam = (data.get('rates') or {}).get('lam')
    return _is_number(lam) and float(lam) != 0.0


def _capex_method(baseline, forecast, year, revenue, forecast_ebitda):
    '''1 when terminal capex can follow revenue, otherwise 2.

    Method 1 needs the revenue path ``forecast_ebitda`` will store, or a
    revenue series that already covers every year. A growth-only EBITDA
    forecast replaces revenue with zeros, so that case stays on method 2.
    '''
    margin = forecast.get('margin_path') if isinstance(forecast.get('margin_path'), dict) else {}
    revenue0 = baseline.get('revenue')
    if (
        forecast_ebitda
        and margin.get('me') not in (None, 0)
        and margin.get('mc') not in (None, 0)
        and margin.get('gsnext') is not None
        and _is_number(revenue0)
        and float(revenue0) != 0
    ):
        return 1
    if (
        not forecast_ebitda
        and isinstance(revenue, list)
        and len(revenue) == year + 1
        and all(_is_number(item) and float(item) != 0 for item in revenue)
    ):
        return 1
    return 2


def _revenue_prefix(baseline, forecast):
    '''Year-0 revenue, then each stated sales-growth rate compounded forward.

    Missing year-0 revenue stays ``[0]`` so a case without sales still loads.
    ``forecast_ebitda`` keeps this prefix and fills only the open later years.
    '''
    revenue = baseline.get('revenue')
    if not _is_number(revenue):
        return [0]
    series = [float(revenue)]
    growth = forecast.get('sales_growth')
    if growth is None:
        return series
    rates = growth if isinstance(growth, list) else [growth]
    level = series[0]
    for rate in rates:
        if not _is_number(rate):
            break
        level = level * (1.0 + float(rate))
        series.append(level)
    return series


def _explicit_rates(growth):
    '''Numeric EBITDA growth rates, in order, stopping at the first gap.'''
    if isinstance(growth, list):
        rates = []
        for rate in growth:
            if not _is_number(rate):
                break
            rates.append(float(rate))
        return rates
    if _is_number(growth):
        return [float(growth)]
    return []


def _handoff_margin(baseline, forecast, growth):
    '''EBITDA divided by revenue at the end of the explicit growth list.

    Returns None when the sales prefix does not reach that year, so the
    caller keeps the case margin (the year-0 assumption, or a stated margin).
    '''
    rates = _explicit_rates(growth)
    if not rates:
        return None
    revenue = _revenue_prefix(baseline, forecast)
    length = len(rates)
    if length >= len(revenue):
        return None
    ebitda = baseline.get('ebitda')
    sales = revenue[length]
    if not _is_number(ebitda) or not _is_number(sales) or float(sales) == 0:
        return None
    level = float(ebitda)
    for rate in rates:
        level *= 1.0 + rate
    margin = level / float(sales)
    if margin == 0:
        return None
    return margin


def _compile_ebitda(data):
    year = int(_require(data, 'year'))
    baseline = _require(data, 'baseline')
    forecast = data.get('forecast') or {}
    if not isinstance(forecast, dict):
        raise CompileError('forecast must be an object')

    explicit = forecast.get('ebitda')
    growth = forecast.get('ebitda_growth')
    if explicit is not None and growth is not None:
        raise CompileError('forecast.ebitda and forecast.ebitda_growth cannot both be set')
    if explicit is None and growth is None:
        raise CompileError('case is missing forecast.ebitda_growth or forecast.ebitda')

    if explicit is not None:
        ebitda_series = _as_list(explicit)
        forecast_ebitda = False
    else:
        ebitda_series = [_require(baseline, 'ebitda')]
        forecast_ebitda = True

    if forecast.get('capex') is not None:
        capex_series = _as_list(forecast['capex'])
    else:
        capex_series = [_require(baseline, 'capex')]
    forecast_capex = len(capex_series) < year + 1

    sbc_rate = forecast.get('sbc_rate_terminal')
    if forecast.get('sbc') is not None:
        sbc_series = _as_list(forecast['sbc'])
    else:
        sbc_series = [_require(baseline, 'sbc')]
    forecast_sbc = len(sbc_series) < year + 1

    financials = {
        'date': _require(baseline, 'date'),
        'revenue': _revenue_prefix(baseline, forecast),
        'ebitda': ebitda_series,
        'capex': capex_series,
        'sbc': sbc_series,
        'dwc': _dwc_series(forecast, year, baseline),
        'tax': _as_list(_require(baseline, 'tax')),
        'da': _as_list(_require(baseline, 'da')),
        'debt': _debt_series(data, baseline, year),
        'interest': _as_list(_require(baseline, 'interest')),
        'cash': _require(baseline, 'cash'),
        'nol': _require(baseline, 'nol'),
        'noa': _require(baseline, 'noa'),
    }

    steps = []
    if forecast_ebitda:
        args = {
            'ebitda_ttm': _require(baseline, 'ebitda'),
            'gf': growth if not isinstance(growth, list) else list(growth),
        }
        margin = forecast.get('margin_path')
        if margin:
            args['me'] = _require(margin, 'me')
            handoff = _handoff_margin(baseline, forecast, growth)
            if handoff is not None:
                args['me'] = handoff
            args['mc'] = _require(margin, 'mc')
            args['gsnext'] = _require(margin, 'gsnext')
        steps.append({
            'method': 'forecast_ebitda',
            'args': args,
            'pass_financials': True,
        })
    if (forecast.get('dwc') or {}).get('mode') == 'revenue':
        steps.append({
            'method': 'forecast_dwc',
            'args': {
                'dwc_f': list(financials['dwc']),
                'wc0': _require(baseline, 'wc'),
            },
            'pass_financials': True,
        })
    if forecast_sbc:
        args = {'sbc_f': list(sbc_series)}
        if sbc_rate is not None:
            args['sbc_rate_t'] = sbc_rate
        steps.append({
            'method': 'forecast_sbc',
            'args': args,
            'pass_financials': True,
        })
    if forecast_capex or _passthrough_needed(data):
        capex_args = {
            'capex_f': list(capex_series),
            'method': _capex_method(
                baseline, forecast, year, financials['revenue'], forecast_ebitda),
        }
        rates = data.get('rates') or {}
        if rates.get('lam') is not None:
            capex_args['lam'] = rates['lam']
        if rates.get('inflation') is not None:
            capex_args['inflation'] = rates['inflation']
        steps.append({
            'method': 'forecast_capex',
            'args': capex_args,
            'pass_financials': True,
        })

    load_in_constructor = not steps
    if not load_in_constructor:
        steps.append({
            'method': 'load_financials',
            'args': {},
            'pass_financials': True,
        })

    steps.append({'method': 'fcf_from_ebitda', 'args': {}})
    steps.extend(_acquisition_steps(data.get('acquisitions') or []))
    steps.extend(_disposal_steps(data.get('disposals') or []))

    debt = _require(data, 'debt')
    if debt.get('mode') == 'target':
        steps.append({
            'method': 'fcf_to_debt',
            'args': {
                'leverage': _require(debt, 'leverage'),
                'year_d': int(_require(debt, 'start_year')),
            },
        })

    steps.extend(_distribution_steps(data.get('distribution') or {'mode': 'none'}, data.get('market') or {}))
    steps.append({'method': 'value', 'args': {}})

    constructor = _common_constructor(data)
    constructor['rd'] = _require(data, 'rates', 'rd')
    constructor['t'] = _require(data, 'rates', 't')
    constructor['roict'] = _require(data, 'rates', 'roict')
    te = (data.get('rates') or {}).get('te')
    if te is not None:
        constructor['te'] = te
    if load_in_constructor:
        constructor['financials'] = financials

    return {
        'path': 'ebitda',
        'financials': financials,
        'constructor': constructor,
        'steps': steps,
    }


def _dwc_series(forecast, year, baseline=None):
    dwc = forecast.get('dwc') or {}
    mode = dwc.get('mode')
    if mode == 'zero':
        return [0] * (year + 1)
    if mode == 'path':
        return _as_list(_require(dwc, 'values'))
    if mode == 'revenue':
        if dwc.get('values') is not None:
            return _as_list(dwc['values'])
        if not isinstance(baseline, dict):
            raise CompileError('forecast.dwc mode revenue needs baseline.dwc')
        return [_require(baseline, 'dwc')]
    raise CompileError('forecast.dwc.mode must be zero, path, or revenue')


def _debt_series(data, baseline, year):
    debt = _require(data, 'debt')
    mode = debt.get('mode')
    values = debt.get('values')
    if mode == 'hold':
        return [_require(baseline, 'debt')] * (year + 1)
    if mode == 'path':
        return _as_list(_require(debt, 'values'))
    if mode == 'target':
        if values is None:
            return [_require(baseline, 'debt')] * (year + 1)
        return _as_list(values)
    raise CompileError('debt.mode must be hold, path, or target')


def _acquisition_steps(deals):
    steps = []
    for deal in deals:
        args = {
            'adjust_cash': bool(_require(deal, 'pay_from_cash')),
            'year_a': int(_require(deal, 'year')),
            'multiple': _require(deal, 'multiple'),
            'leverage': _require(deal, 'leverage'),
            'gnext': _require(deal, 'next_growth'),
            'cap_frac': _require(deal, 'capex_frac'),
        }
        step = {'method': 'fcf_to_acquire', 'args': args}
        if deal.get('ebitda_frac') is not None:
            args['ebitda_frac'] = deal['ebitda_frac']
        elif deal.get('acquired_ebitda') is not None:
            step['resolve_frac'] = {
                'kind': 'acquired_ebitda',
                'acquired_ebitda': deal['acquired_ebitda'],
                'year': int(deal['year']),
            }
        elif deal.get('deal_value') is not None:
            step['resolve_frac'] = {
                'kind': 'deal_value',
                'deal_value': deal['deal_value'],
                'multiple': deal['multiple'],
                'year': int(deal['year']),
            }
        else:
            raise CompileError(
                'each acquisition needs ebitda_frac, acquired_ebitda, or deal_value'
            )
        steps.append(step)
    return steps


def _disposal_steps(disposals):
    steps = []
    for disposal in disposals:
        steps.append({
            'method': 'noa_to_dispose',
            'args': {
                'dnoa': _require(disposal, 'amount'),
                'tax': 0 if disposal.get('tax') is None else disposal['tax'],
                'year_dis': int(_require(disposal, 'year')),
            },
        })
    return steps


def _distribution_steps(distribution, market):
    mode = distribution.get('mode') or 'none'
    if mode == 'none':
        return []
    price = distribution.get('price')
    if price is None:
        price = market.get('price')
    price_path = distribution.get('price_path') or 'proportional'
    if mode == 'max_buybacks':
        return [{
            'method': 'fcf_to_buyback',
            'args': {'price': _required_price(price), 'dp': price_path},
        }]
    if mode == 'buyback_schedule':
        return [{
            'method': 'fcf_to_allocate',
            'args': {
                'price': _required_price(price),
                'dp': price_path,
                'buybacks': _as_list(_require(distribution, 'schedule')),
            },
        }]
    if mode == 'retain':
        return [{'method': 'fcf_to_bs', 'args': {}}]
    raise CompileError('distribution.mode is not recognized')


def _required_price(price):
    if price is None:
        raise CompileError('distribution.price is missing')
    return price


def _common_constructor(data):
    constructor = {
        'ticker': _require(data, 'ticker'),
        're': _require(data, 'rates', 're'),
        'gt': _require(data, 'rates', 'gt'),
        'year': int(_require(data, 'year')),
    }
    market = data.get('market') or {}
    if market.get('shares') is not None:
        constructor['shares'] = market['shares']
    if market.get('price') is not None:
        constructor['price'] = market['price']
    if data.get('dividend_per_share') is not None:
        constructor['dividend'] = data['dividend_per_share']
    return constructor


def _compile_earnings(data):
    earnings = _require(data, 'earnings')
    financials = {
        'date': _require(data, 'baseline', 'date'),
        'e': _require(earnings, 'e'),
    }
    constructor = _common_constructor(data)
    constructor['financials'] = financials
    steps = [
        {
            'method': 'fcf_from_earnings',
            'args': {
                'payout': _require(earnings, 'payout'),
                'gf': _require(earnings, 'gf'),
                'ROE': _require(earnings, 'roe'),
            },
        },
        {'method': 'value', 'args': {}},
    ]
    return {
        'path': 'earnings',
        'financials': financials,
        'constructor': constructor,
        'steps': steps,
    }


def _compile_fcfe(data):
    financials = {'date': _require(data, 'baseline', 'date')}
    constructor = _common_constructor(data)
    constructor['financials'] = financials
    constructor['fcfe'] = _as_list(_require(data, 'fcfe'))
    return {
        'path': 'fcfe',
        'financials': financials,
        'constructor': constructor,
        'steps': [{'method': 'value', 'args': {}}],
    }
