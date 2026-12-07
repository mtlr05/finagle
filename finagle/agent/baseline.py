'''Map the latest 10-K into case leaves.

``last_10k`` is called as it stands. Share count is read from the same
company-facts filing and returned beside the dollar baseline, because the
company constructor takes shares itself and would ignore a shares column
inside the financials dict.
'''

from datetime import datetime

from finagle.sec import (
    FACTS_URL,
    SUBMISSIONS_URL,
    TICKER_URL,
    _best,
    _cash,
    _cik_for_ticker,
    _first,
    _get_json,
    _present,
    baseline_from_facts,
    last_10k,
)

_SHARE_TAG = 'EntityCommonStockSharesOutstanding'
# Cover-page share counts are dated after the fiscal period, often near the filing.
_COVER_WINDOW_DAYS = 150
_NOT_IN_10K = ['nol', 'noa', 're', 'rd', 't', 'gt', 'roict', 'price', 'dividend']
_CURRENT_DEBT = ('LongTermDebtCurrent', 'ShortTermBorrowings', 'CommercialPaper')


def get_10k_baseline(ticker, user_agent, scale=1_000_000):
    '''Year-0 leaves from the latest 10-K, plus shares outstanding.

    Dollar amounts and the share count are divided by ``scale`` (one million
    by default). ``baseline`` matches the keys ``last_10k`` resolved. Debt is
    the baseline year only.
    '''
    baseline = last_10k(ticker, user_agent, scale=scale)
    leaves = leaves_from_baseline(baseline)
    period_end = None
    if 'date' in leaves:
        period_end = leaves['date']['value']
    cik = _cik_for_ticker(_get_json(TICKER_URL, user_agent), ticker)
    facts = _get_json(FACTS_URL.format(cik=cik), user_agent)
    shares = shares_from_facts(facts, period_end, scale=scale)
    _add_gross_margin(leaves, facts, period_end, scale)
    _add_working_capital(leaves, facts, period_end, scale)
    return _result(ticker, period_end, scale, leaves, shares)


def sec_baseline(ticker, user_agent, period_end=None, scale=1_000_000):
    '''Year-0 leaves from the 10-K for one fiscal year.

    With no ``period_end`` this is ``get_10k_baseline``. Otherwise the
    submissions feed must list a 10-K whose report date is ``period_end``;
    when none does, ``ok`` is false and ``periods`` lists the 10-K report
    dates that exist. ``latest_period_end`` is the newest 10-K either way.
    '''
    if period_end is None:
        result = get_10k_baseline(ticker, user_agent, scale=scale)
        result['latest_period_end'] = result['period_end']
        return result
    if user_agent is None or not str(user_agent).strip():
        raise ValueError('user_agent is required')
    if not scale:
        raise ValueError('scale must be non-zero')
    ticker = str(ticker).strip()
    period_end = str(period_end)
    cik = _cik_for_ticker(_get_json(TICKER_URL, user_agent), ticker)
    submissions = _get_json(SUBMISSIONS_URL.format(cik=cik), user_agent)
    periods = _10k_periods(submissions)
    latest = periods[0] if periods else None
    if period_end not in periods:
        return {
            'ok': False,
            'ticker': ticker,
            'period_end': period_end,
            'latest_period_end': latest,
            'periods': periods,
            'error': 'no 10-K with report date %s' % period_end,
        }
    facts = _get_json(FACTS_URL.format(cik=cik), user_agent)
    leaves = leaves_from_baseline(baseline_from_facts(facts, period_end, scale=scale))
    if 'date' in leaves:
        leaves['date']['evidence'] = '10-K report date'
        leaves['date'].pop('note', None)
    shares = shares_from_facts(facts, period_end, scale=scale)
    _add_gross_margin(leaves, facts, period_end, scale)
    _add_working_capital(leaves, facts, period_end, scale)
    result = _result(ticker, period_end, scale, leaves, shares)
    result['latest_period_end'] = latest
    return result


def _add_working_capital(leaves, facts, period_end, scale):
    '''Non-cash working capital, and the change from the prior 10-K.

    WC is current assets minus cash and short-term investments, minus
    current liabilities net of current debt. Year-0 dwc is that balance
    minus the same balance 350 to 380 days earlier. A missing prior year
    leaves dwc unset.
    '''
    if not period_end or not scale:
        return
    usgaap = (facts or {}).get('facts', {}).get('us-gaap', {})
    current = _working_capital(usgaap, period_end, scale)
    if current is None:
        return
    wc, tags = current
    leaves['wc'] = _wc_leaf(
        wc, tags, period_end,
        'Non-cash working capital: current assets minus cash and short-term '
        'investments, minus current liabilities net of current debt.',
    )
    prior_end = _prior_instant(usgaap, period_end)
    if prior_end is None:
        return
    prior = _working_capital(usgaap, prior_end, scale)
    if prior is None:
        return
    prior_wc, prior_tags = prior
    leaves['dwc'] = _wc_leaf(
        wc - prior_wc,
        '%s minus %s' % (tags, prior_tags),
        period_end,
        'Year-0 working capital minus the prior-year balance at %s.' % prior_end,
    )


def _wc_leaf(value, evidence, period_end, note):
    return {
        'value': value,
        'source': '10k',
        'evidence': evidence,
        'period_end': period_end,
        'basis': 'fiscal_year',
        'currency': 'USD',
        'note': note,
    }


def _working_capital(usgaap, period_end, scale):
    assets = _best(usgaap, 'AssetsCurrent', period_end, 'instant')
    liabilities = _best(usgaap, 'LiabilitiesCurrent', period_end, 'instant')
    if assets is None or liabilities is None:
        return None
    cash = _cash(usgaap, period_end)
    if cash.get('raw') is None:
        return None
    debt, debt_tags = _current_debt(usgaap, period_end)
    raw = assets['val'] - cash['raw'] - (liabilities['val'] - debt)
    cash_tags = cash.get('tags') or 'cash'
    debt_label = debt_tags or '0'
    tags = 'AssetsCurrent - (%s) - (LiabilitiesCurrent - %s)' % (cash_tags, debt_label)
    return raw / scale, tags


def _current_debt(usgaap, period_end):
    current = _best(usgaap, 'DebtCurrent', period_end, 'instant')
    if current is not None:
        return current['val'], current['tag']
    pieces = _present(usgaap, _CURRENT_DEBT, period_end)
    if not pieces:
        return 0.0, ''
    return sum(piece['val'] for piece in pieces), ', '.join(piece['tag'] for piece in pieces)


def _prior_instant(usgaap, period_end):
    '''The AssetsCurrent 10-K instant 350 to 380 days before period_end.'''
    try:
        end = datetime.strptime(period_end, '%Y-%m-%d')
    except (TypeError, ValueError):
        return None
    concept = (usgaap or {}).get('AssetsCurrent') or {}
    found = []
    for fact in concept.get('units', {}).get('USD', []):
        if fact.get('form') != '10-K' or fact.get('fp') != 'FY' or fact.get('start'):
            continue
        text = fact.get('end')
        try:
            fact_end = datetime.strptime(text, '%Y-%m-%d')
        except (TypeError, ValueError):
            continue
        days = (end - fact_end).days
        if 350 <= days <= 380:
            found.append(text)
    if not found:
        return None
    return min(set(found), key=lambda text: abs((end - datetime.strptime(text, '%Y-%m-%d')).days - 365))


def _add_gross_margin(leaves, facts, period_end, scale):
    '''Gross profit divided by revenue, when the 10-K has both.'''
    revenue = (leaves.get('revenue') or {}).get('value')
    if not revenue or not scale:
        return
    usgaap = (facts or {}).get('facts', {}).get('us-gaap', {})
    found = _first(usgaap, ('GrossProfit',), period_end, 'flow')
    if not found or found.get('val') is None:
        return
    gross = found['val'] / scale
    leaves['gross_margin'] = {
        'value': gross / revenue,
        'source': '10k',
        'evidence': 'us-gaap:GrossProfit / revenue',
        'period_end': period_end,
        'basis': 'fiscal_year',
        'note': 'Gross profit %.6g million divided by revenue %.6g million.' % (gross, revenue),
    }


def _10k_periods(submissions):
    recent = (submissions or {}).get('filings', {}).get('recent', {})
    periods = []
    for form, report_date in zip(recent.get('form', []), recent.get('reportDate', [])):
        if form == '10-K' and report_date and report_date not in periods:
            periods.append(report_date)
    return periods


def _result(ticker, period_end, scale, leaves, shares):
    return {
        'ok': True,
        'ticker': str(ticker).strip(),
        'period_end': period_end,
        'scale': scale,
        'units': 'millions of dollars; shares in millions',
        'baseline': leaves,
        'shares': shares,
        'not_in_10k': list(_NOT_IN_10K),
        'note': (
            'Figures are a 10-K fiscal year, not trailing twelve months. '
            'List fields are year 0 only. Copy the leaves you accept into '
            'the case; this does not load a company.'
        ),
    }


def leaves_from_baseline(baseline):
    '''Turn a ``last_10k`` Baseline into provenance leaves.

    One-element lists become scalars so they match year-0 case fields.
    Missing facts stay in the result with a null value and the helper's note.
    '''
    leaves = {}
    frame = baseline.provenance
    financials = baseline.financials or {}
    for row in frame.to_dict(orient='records'):
        key = row['key']
        if key in financials:
            value = financials[key]
            if isinstance(value, list) and len(value) == 1:
                value = value[0]
        else:
            value = None
        tags = row.get('tags') or ''
        note = row.get('note') or ''
        evidence = tags or note or 'latest 10-K'
        leaf = {
            'value': value,
            'source': '10k',
            'evidence': evidence,
            'period_end': row.get('period end'),
            'basis': 'fiscal_year',
        }
        if key != 'date':
            leaf['currency'] = 'USD'
        if note:
            leaf['note'] = note
        leaves[key] = leaf
    return leaves


def shares_from_facts(facts, period_end, scale=1_000_000):
    '''Shares outstanding, in millions, from ``dei:EntityCommonStockSharesOutstanding``.

    Prefer an undimensioned 10-K instant on ``period_end``. Otherwise use the
    cover-page count dated within 150 days after that period. A dimensioned
    fact is used only when no total is present, and the note says it may be
    one class.
    '''
    missing = {
        'value': None,
        'source': '10k',
        'evidence': 'dei:' + _SHARE_TAG,
        'period_end': period_end,
        'note': _SHARE_TAG + ' was not found in the latest 10-K.',
    }
    if not scale:
        raise ValueError('scale must be non-zero')
    dei = (facts or {}).get('facts', {}).get('dei', {})
    concept = dei.get(_SHARE_TAG) or {}
    rows = []
    for unit_rows in (concept.get('units') or {}).values():
        for fact in unit_rows:
            if fact.get('form') == '10-K' and not fact.get('start'):
                rows.append(fact)
    if not rows:
        return missing

    on_period = [fact for fact in rows if fact.get('end') == period_end]
    pool = on_period or _cover_facts(rows, period_end)
    if not pool:
        return missing
    undimensioned = [fact for fact in pool if not _dimensioned(fact)]
    chosen_pool = undimensioned or pool
    chosen = max(chosen_pool, key=lambda fact: (fact.get('filed') or '', fact.get('accn') or ''))
    raw = chosen.get('val')
    if raw is None:
        return missing
    note_parts = []
    if chosen.get('end') != period_end:
        note_parts.append(
            'Share count is as of %s, the 10-K cover date, not the fiscal period end.'
            % chosen.get('end')
        )
    if _dimensioned(chosen):
        note_parts.append('This fact has dimensions; it may be one share class rather than the total.')
    leaf = {
        'value': raw / scale,
        'source': '10k',
        'evidence': 'dei:' + _SHARE_TAG,
        'period_end': chosen.get('end') or period_end,
    }
    if note_parts:
        leaf['note'] = ' '.join(note_parts)
    return leaf


def _cover_facts(rows, period_end):
    found = []
    for fact in rows:
        days = _days_after(period_end, fact.get('end'))
        if days is not None and 0 < days <= _COVER_WINDOW_DAYS:
            found.append(fact)
    return found


def _dimensioned(fact):
    for key in ('segment', 'dimensions'):
        if fact.get(key):
            return True
    return False


def _days_after(period_end, end):
    if not period_end or not end:
        return None
    try:
        start = datetime.strptime(period_end, '%Y-%m-%d')
        stop = datetime.strptime(end, '%Y-%m-%d')
    except (TypeError, ValueError):
        return None
    return (stop - start).days
