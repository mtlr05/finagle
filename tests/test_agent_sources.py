import copy
import json
import os
import sys

import pandas as pd
import pytest

from finagle.agent import (
    apply_defaults, build_baseline, compile_case, read_pdf, update_case,
    validate_case, yahoo_baseline,
)
from finagle.agent.schema import leaf

ROOT = os.path.dirname(os.path.dirname(__file__))
FY23 = '2023-12-31'
FY22 = '2022-12-31'
UA = 'Name you@example.com'


@pytest.fixture(autouse=True)
def _offline_inflation(monkeypatch):
    '''Keep these merges off the network. Inflation tests live in their own file.'''
    def fake(currency, fetch=None):
        return {
            'ok': True,
            'value': 0.02,
            'leaf': {
                'value': 0.02,
                'source': 'fred',
                'evidence': 'test inflation',
                'as_of': '2026-01-01',
            },
        }

    monkeypatch.setattr('finagle.agent.defaults.expected_inflation', fake)

YAHOO_ROWS = {
    FY23: {
        'Total Revenue': 1300e6, 'Operating Income': 200e6, 'Tax Provision': 40e6,
        'Interest Expense': 25e6, 'Depreciation And Amortization': 45e6,
        'Stock Based Compensation': 15e6, 'Capital Expenditure': -50e6,
        'Total Debt': 420e6, 'Cash Cash Equivalents And Short Term Investments': 95e6,
    },
    FY22: {
        'Total Revenue': 1100e6, 'Operating Income': 150e6, 'Tax Provision': 30e6,
        'Interest Expense': 20e6, 'Depreciation And Amortization': 40e6,
        'Stock Based Compensation': 10e6, 'Capital Expenditure': -45e6,
        'Total Debt': 400e6, 'Cash Cash Equivalents And Short Term Investments': 80e6,
    },
}
_INCOME = ('Total Revenue', 'Operating Income', 'Tax Provision', 'Interest Expense')
_CASH = ('Depreciation And Amortization', 'Stock Based Compensation', 'Capital Expenditure')
_BALANCE = ('Total Debt', 'Cash Cash Equivalents And Short Term Investments')


def _table(rows_by_period, names):
    return pd.DataFrame({
        pd.Timestamp(period): {name: rows.get(name) for name in names if name in rows}
        for period, rows in rows_by_period.items()
    })


class FakeTicker:
    def __init__(self, rows_by_period, info):
        self.income_stmt = _table(rows_by_period, _INCOME)
        self.cashflow = _table(rows_by_period, _CASH)
        self.balance_sheet = _table(rows_by_period, _BALANCE)
        self.info = info


class FakeFx:
    def __init__(self, rate):
        self.rate = rate

    def history(self, period):
        return pd.DataFrame({'Close': [self.rate]}, index=[pd.Timestamp('2024-08-02')])


class FakeYahoo:
    def __init__(self, rows_by_period=None, info=None, fx=None):
        self.rows = YAHOO_ROWS if rows_by_period is None else rows_by_period
        self.info = info or {
            'sharesOutstanding': 52e6, 'previousClose': 44.0,
            'currency': 'USD', 'financialCurrency': 'USD',
        }
        self.fx = fx
        self.calls = []

    def __call__(self, symbol):
        self.calls.append(symbol)
        if symbol.endswith('=X'):
            return FakeFx(self.fx)
        return FakeTicker(self.rows, self.info)


def _sec_leaves(period, **values):
    defaults = dict(revenue=1250.0, ebitda=255.0, capex=48.0, da=42.0, tax=39.0,
                    interest=None, sbc=13.0, debt=410.0, cash=92.0)
    defaults.update(values)
    leaves = {'date': leaf(period, '10k', '10-K report date', period_end=period, basis='fiscal_year')}
    for key, value in defaults.items():
        leaves[key] = leaf(value, '10k', 'us-gaap tag for ' + key, period_end=period,
                           basis='fiscal_year', currency='USD')
    return leaves


class FakeSec:
    def __init__(self, years=(FY23, FY22)):
        self.years = {year: _sec_leaves(year) for year in years}
        self.latest = max(years)
        self.calls = []

    def __call__(self, ticker, user_agent, period_end=None):
        self.calls.append((ticker, period_end))
        period = period_end or self.latest
        if period not in self.years:
            return {'ok': False, 'periods': sorted(self.years, reverse=True),
                    'latest_period_end': self.latest, 'error': 'no 10-K'}
        return {
            'ok': True, 'period_end': period, 'latest_period_end': self.latest,
            'baseline': copy.deepcopy(self.years[period]),
            'shares': leaf(49.0, '10k', 'dei:EntityCommonStockSharesOutstanding', period_end=period),
        }


@pytest.fixture
def sec(monkeypatch):
    fake = FakeSec()
    monkeypatch.setattr('finagle.agent.sources.sec_baseline', fake)
    return fake


def _article(period=FY23, currency='USD', **values):
    leaves = {}
    for key, value in values.items():
        leaves[key] = leaf(value, 'article', 'quoted ' + key, period_end=period,
                           basis='fiscal_year', currency=currency)
    return leaves


def test_each_field_comes_from_the_first_source_that_has_it(sec):
    article = _article(ebitda=240.0)
    article['ebitda_definition'] = leaf('before_sbc', 'article', 'adds back SBC')
    attachment = {
        'ebitda': leaf(999.0, 'attachment', 'p. 9: EBITDA', period_end=FY23,
                       basis='fiscal_year', currency='USD'),
        'capex': leaf(36.0, 'attachment', 'p. 47: Capital expenditure 36', period_end=FY23,
                      basis='fiscal_year', currency='USD'),
    }
    yahoo = FakeYahoo()
    result = build_baseline('XMPL', article=article, attachment=attachment,
                            user_agent=UA, yahoo_client=yahoo)

    assert result['ok']
    assert result['period_end'] == FY23
    assert result['period_source'] == 'article'
    used = result['sources_used']
    assert used['ebitda'] == 'article'
    assert used['ebitda_definition'] == 'article'
    assert used['capex'] == 'attachment'
    assert used['revenue'] == '10k'
    assert used['interest'] == 'yahoo'
    assert used['shares'] == '10k'
    assert used['price'] == 'yahoo'
    assert result['baseline']['ebitda']['value'] == 240.0
    assert result['baseline']['capex']['value'] == 36.0
    assert result['baseline']['interest']['value'] == 25.0
    assert result['missing'] == []
    assert result['baseline']['nol']['value'] == 0
    assert result['baseline']['nol']['source'] == 'assumption'
    assert result['baseline']['noa']['source'] == 'assumption'
    assert result['case']['year'] == 10
    assert result['rates']['t']['value'] == 0.21
    assert result['rates']['rd']['value'] == pytest.approx(25.0 / 410.0)
    assert result['forecast']['dwc']['mode']['value'] == 'zero'
    assert result['distribution']['mode']['value'] == 'none'
    assert [status['status'] for status in result['layers'].values()] == ['used'] * 4
    assert list(result['layers']) == ['article', 'attachment', '10k', 'yahoo']
    assert sec.calls == [('XMPL', FY23)]
    assert result['warnings'] == []


def test_the_merged_baseline_validates():
    root_case = os.path.join(ROOT, 'examples', 'article_case.json')
    with open(root_case, encoding='utf-8') as handle:
        case = json.load(handle)
    article = case['baseline']
    result = build_baseline('XMPL', article=article, yahoo_client=FakeYahoo(rows_by_period={}))
    assert result['ok']
    assert result['period_end'] == FY23
    assert set(result['sources_used'].values()) <= {'article', 'assumption'}
    assert result['layers']['10k']['status'] == 'no_user_agent'
    assert result['layers']['yahoo']['status'] == 'no_data_for_year'
    case['baseline'] = result['baseline']
    report = validate_case(case)
    assert report['errors'] == []
    assert report['missing'] == []


def test_lower_sources_only_fill_the_article_year(sec):
    yahoo = FakeYahoo()
    result = build_baseline('XMPL', article=_article(period=FY22, ebitda=180.0),
                            user_agent=UA, yahoo_client=yahoo)
    assert result['period_end'] == FY22
    assert sec.calls == [('XMPL', FY22)]
    assert result['baseline']['revenue']['period_end'] == FY22
    assert result['baseline']['interest']['value'] == 20.0
    assert result['baseline']['date']['value'] == FY22
    assert any('newer fiscal year ending 2023-12-31' in text and 'SEC' in text
               for text in result['warnings'])
    assert any('Yahoo' in text for text in result['warnings'])


def test_trailing_twelve_months_and_other_years_are_skipped(sec):
    article = _article(ebitda=240.0)
    article['revenue'] = leaf(1250.0, 'article', 'twelve months ended June 30', period_end='2024-06-30',
                              basis='ttm', currency='USD')
    article['capex'] = leaf(30.0, 'article', 'capex in fiscal 2022', period_end=FY22,
                            basis='fiscal_year', currency='USD')
    result = build_baseline('XMPL', article=article, user_agent=UA, yahoo_client=FakeYahoo())
    assert result['period_end'] == FY23
    reasons = {item['field']: item['reason'] for item in result['skipped']}
    assert 'ttm' in reasons['revenue']
    assert FY22 in reasons['capex']
    assert result['sources_used']['revenue'] == '10k'
    assert result['sources_used']['capex'] == '10k'


def test_a_canadian_ticker_never_calls_the_sec(sec):
    yahoo = FakeYahoo()
    result = build_baseline('XMPL.TO', user_agent=UA, yahoo_client=yahoo)
    assert result['ok']
    assert sec.calls == []
    assert result['canadian']
    assert result['layers']['10k'] == {'status': 'skipped_canadian'}
    assert result['period_source'] == 'yahoo'
    assert result['period_end'] == FY23
    assert result['baseline']['ebitda']['value'] == pytest.approx(260.0)
    assert result['baseline']['ebitda_definition']['value'] == 'before_sbc'
    assert result['sources_used']['ebitda_definition'] == 'yahoo'
    assert yahoo.calls[0] == 'XMPL.TO'
    assert '^TNX' in yahoo.calls


def test_country_ca_also_skips_the_sec(sec):
    result = build_baseline('XMPL.V', country='CA', user_agent=UA, yahoo_client=FakeYahoo())
    assert result['ok']
    assert sec.calls == []


def test_a_canadian_ticker_without_a_suffix_is_rejected(sec):
    yahoo = FakeYahoo()
    result = build_baseline('XMPL', country='CA', user_agent=UA, yahoo_client=yahoo)
    assert not result['ok']
    assert 'XMPL.TO' in result['error']
    assert sec.calls == []
    assert yahoo.calls == []


def test_a_tsx_listing_reporting_in_dollars_gets_a_converted_price():
    yahoo = FakeYahoo(
        info={'sharesOutstanding': 52e6, 'previousClose': 60.0,
              'currency': 'CAD', 'financialCurrency': 'USD'},
        fx=0.73,
    )
    result = build_baseline('XMPL.TO', yahoo_client=yahoo)
    assert result['currency'] == 'USD'
    assert result['price']['currency'] == 'USD'
    assert result['price']['value'] == pytest.approx(60.0 * 0.73)
    assert 'CADUSD=X' in result['price']['evidence']
    assert 'CADUSD=X' in yahoo.calls


def test_a_lower_source_in_another_currency_is_skipped():
    yahoo = FakeYahoo(
        info={'sharesOutstanding': 52e6, 'previousClose': 60.0,
              'currency': 'CAD', 'financialCurrency': 'USD'},
        fx=0.73,
    )
    result = build_baseline('XMPL.TO', article=_article(currency='CAD', ebitda=330.0),
                            yahoo_client=yahoo)
    assert result['currency'] == 'CAD'
    assert result['baseline']['ebitda']['value'] == 330.0
    assert 'revenue' not in result['baseline']
    skipped = {item['field']: item['reason'] for item in result['skipped']}
    assert skipped['revenue'] == 'in USD, but the baseline is in CAD'
    assert result['price']['currency'] == 'CAD'
    assert result['price']['value'] == 60.0


def test_yfinance_not_installed_is_reported(sec, monkeypatch):
    monkeypatch.setitem(sys.modules, 'yfinance', None)
    result = build_baseline('XMPL', user_agent=UA)
    assert result['ok']
    assert result['layers']['yahoo']['status'] == 'not_installed'
    assert result['sources_used']['revenue'] == '10k'
    assert result['price'] is None
    assert 'interest' in result['missing']


def test_a_failing_yfinance_call_is_reported(sec):
    def broken(symbol):
        raise ConnectionError('Yahoo is down')

    result = build_baseline('XMPL', user_agent=UA, yahoo_client=broken)
    assert result['ok']
    assert result['layers']['yahoo']['status'] == 'error'
    assert 'Yahoo is down' in result['layers']['yahoo']['detail']
    assert result['layers']['10k']['status'] == 'used'


def test_no_source_with_a_year_is_not_ok():
    result = build_baseline('XMPL.TO', yahoo_client=FakeYahoo(rows_by_period={}))
    assert not result['ok']
    assert result['layers']['yahoo']['status'] == 'no_data_for_year'


def test_an_explicit_period_end_wins(sec):
    result = build_baseline('XMPL', article=_article(ebitda=240.0), period_end=FY22,
                            user_agent=UA, yahoo_client=FakeYahoo())
    assert result['period_end'] == FY22
    assert result['period_source'] == 'argument'
    assert result['sources_used']['ebitda'] == '10k'


def test_a_52_week_year_end_is_the_same_fiscal_year():
    rows = {'2023-12-30': YAHOO_ROWS[FY23]}
    result = build_baseline('XMPL.TO', article=_article(ebitda=240.0), yahoo_client=FakeYahoo(rows))
    assert result['period_end'] == FY23
    revenue = result['baseline']['revenue']
    assert revenue['source'] == 'yahoo'
    assert revenue['period_end'] == FY23
    assert '2023-12-30' in revenue['note']


def test_yahoo_baseline_maps_annual_rows():
    result = yahoo_baseline('XMPL', client=FakeYahoo())
    assert result['ok']
    assert result['period_end'] == FY23
    assert result['periods'] == [FY23, FY22]
    leaves = result['baseline']
    assert leaves['revenue']['value'] == 1300.0
    assert leaves['revenue']['evidence'] == 'Total Revenue'
    assert leaves['capex']['value'] == 50.0
    assert leaves['interest']['value'] == 25.0
    assert leaves['ebitda']['value'] == pytest.approx(200.0 + 45.0 + 15.0)
    assert leaves['ebitda']['evidence'] == (
        'Operating Income + Depreciation And Amortization + Stock Based Compensation'
    )
    assert leaves['debt']['basis'] == 'fiscal_year'
    assert leaves['debt']['currency'] == 'USD'
    assert result['shares']['value'] == 52.0
    assert result['price']['value'] == 44.0


def test_blank_interest_expense_uses_signed_net_interest_income():
    yahoo = FakeYahoo()
    ticker = yahoo('XMPL')
    ticker.income_stmt.loc['Interest Expense', :] = float('nan')
    ticker.income_stmt.loc['Net Interest Income', pd.Timestamp(FY23)] = -1.165e6
    ticker.income_stmt.loc['Net Interest Income', pd.Timestamp(FY22)] = 0.330e6

    def client(symbol):
        return ticker

    latest = yahoo_baseline('XMPL', client=client)
    assert latest['baseline']['interest']['value'] == pytest.approx(1.165)
    assert latest['baseline']['interest']['evidence'] == 'Net Interest Income'
    assert 'sign flipped' in latest['baseline']['interest']['note']

    prior = yahoo_baseline('XMPL', period_end=FY22, client=client)
    assert prior['baseline']['interest']['value'] == pytest.approx(-0.330)


def test_a_stated_tax_rate_is_not_replaced(sec):
    result = build_baseline(
        'XMPL',
        prompt={'rates': {'t': leaf(0.265, 'prompt', 'statutory 26.5 percent')}},
        user_agent=UA,
        yahoo_client=FakeYahoo(),
    )
    assert result['rates']['t']['value'] == 0.265
    assert result['rates']['t']['source'] == 'prompt'


def test_cost_of_debt_stays_empty_when_debt_is_zero():
    case = {'baseline': _stated('article', interest=1.2, debt=0)}
    apply_defaults(case, fetch_yield=False)
    assert 'rd' not in case['rates']


def test_yahoo_baseline_falls_back_and_marks_missing_rows():
    rows = {FY23: dict(YAHOO_ROWS[FY23])}
    rows[FY23].pop('Stock Based Compensation')
    rows[FY23].pop('Depreciation And Amortization')
    rows[FY23]['Reconciled Depreciation'] = 44e6
    yahoo = FakeYahoo(rows)
    yahoo_rows = FakeTicker(rows, yahoo.info)
    yahoo_rows.income_stmt.loc['Reconciled Depreciation'] = [44e6]

    result = yahoo_baseline('XMPL', client=lambda symbol: yahoo_rows)
    leaves = result['baseline']
    assert leaves['da']['value'] == 44.0
    assert leaves['da']['evidence'] == 'Reconciled Depreciation'
    assert leaves['sbc']['value'] is None
    assert 'Stock Based Compensation' in leaves['sbc']['note']
    assert leaves['ebitda']['value'] == pytest.approx(244.0)
    assert 'was not added' in leaves['ebitda']['note']


def test_yahoo_baseline_for_a_missing_year_lists_the_years():
    result = yahoo_baseline('XMPL', period_end='2020-12-31', client=FakeYahoo())
    assert not result['ok']
    assert result['periods'] == [FY23, FY22]


def _stated(source, period=FY23, currency='USD', **values):
    return {
        key: leaf(value, source, 'stated ' + key, period_end=period,
                  basis='fiscal_year', currency=currency)
        for key, value in values.items()
    }


class _Yield:
    def __init__(self, raw):
        self.raw = raw
        self.calls = []

    def __call__(self, symbol):
        self.calls.append(symbol)
        return self

    @property
    def info(self):
        return {'previousClose': self.raw}

    def history(self, period):
        return None


def test_prompt_beats_the_article_and_attachments_beat_the_sec(sec):
    prompt = _stated('prompt', ebitda=500)
    article = _stated('article', revenue=1000)
    attachments = [
        {'name': 'investor presentation', 'leaves': _stated('attachment', revenue=1100, capex=30)},
        {'name': 'annual financials', 'leaves': _stated('attachment', capex=36, tax=10)},
    ]
    result = build_baseline(
        'XMPL', prompt=prompt, article=article, attachments=attachments,
        user_agent=UA, yahoo_client=FakeYahoo(),
    )
    assert result['ok']
    used = result['sources_used']
    assert used['ebitda'] == 'prompt'
    assert used['revenue'] == 'article'
    assert used['capex'] == 'attachment:investor presentation'
    assert used['tax'] == 'attachment:annual financials'
    assert used['da'] == '10k'
    assert result['baseline']['ebitda']['value'] == 500
    assert result['baseline']['capex']['value'] == 30
    assert sec.calls == [('XMPL', FY23)]


def test_defaults_use_margins_the_yield_and_year_zero_leverage():
    case = {
        'baseline': _stated(
            'article', ebitda=240, revenue=1200, debt=400,
        ),
        'distribution': {'mode': leaf('buyback_schedule', 'article', 'a buyback program')},
    }
    case['baseline']['gross_margin'] = leaf(0.4, '10k', 'GrossProfit / revenue',
                                            period_end=FY23, basis='fiscal_year')
    quote = _Yield(4.25)
    filled = apply_defaults(case, currency='USD', yahoo_client=quote)
    margin = case['forecast']['margin_path']
    assert margin['me']['value'] == pytest.approx(0.2)
    assert margin['mc']['value'] == pytest.approx((0.2 + 0.4) / 2)
    assert case['rates']['risk_free']['value'] == pytest.approx(0.0425)
    assert case['rates']['re']['value'] == pytest.approx(0.055 + 0.0425)
    assert case['rates']['gt']['value'] == pytest.approx(0.0425)
    assert case['rates']['roict']['value'] == 0.15
    assert case['debt']['leverage']['value'] == pytest.approx(400 / 240)
    assert case['debt']['mode']['value'] == 'target'
    assert case['debt']['start_year']['value'] == 1
    assert case['distribution']['price_path']['value'] == 'proportional'
    assert quote.calls == ['^TNX']
    assert 'forecast.margin_path.me' in filled['filled']


def test_contribution_margin_equals_me_when_gross_margin_is_missing():
    case = {
        'baseline': _stated('article', ebitda=240, revenue=1200),
        'rates': {'gt': leaf(0.02, 'assumption', 'stated so the sales path can be completed')},
    }
    apply_defaults(case, currency='USD', yahoo_client=_Yield(None), fetch_yield=False)
    margin = case['forecast']['margin_path']
    assert margin['mc']['value'] == margin['me']['value']
    assert 'Gross margin was not found' in margin['mc']['evidence']


def test_a_yield_above_twenty_is_the_cboe_index():
    from finagle.agent.yahoo import risk_free_rate
    quote = risk_free_rate('CAD', client=_Yield(42.5))
    assert quote['value'] == pytest.approx(0.0425)
    assert '1,000' in quote['leaf']['evidence']
    missing = risk_free_rate('XYZ', client=_Yield(4))
    assert not missing['ok']


def test_terminal_growth_cannot_exceed_the_yield():
    case = {
        'ticker': 'X',
        'year': 2,
        'rates': {
            'gt': leaf(0.05, 'prompt', 'use 5 percent'),
            'risk_free': leaf(0.04, 'yahoo', '^TNX last close'),
        },
    }
    errors = validate_case(case)['errors']
    assert any('above the 10-year yield' in error for error in errors)


def test_sales_growth_becomes_ebitda_growth_only_when_none_was_stated():
    stated = {'baseline': _stated('article', ebitda=200, revenue=1000)}
    stated['forecast'] = {'sales_growth': leaf([0.10, 0.05], 'article', 'sales up 10 then 5')}
    apply_defaults(stated, fetch_yield=False)
    assert stated['forecast']['ebitda_growth']['value'] == pytest.approx([0.10, 0.05])
    assert stated['forecast']['margin_path']['gsnext']['value'] == pytest.approx(0.05)

    kept = {'baseline': _stated('article', ebitda=200, revenue=1000)}
    kept['forecast'] = {
        'sales_growth': leaf([0.10], 'article', 'sales'),
        'ebitda_growth': leaf([0.08], 'article', 'EBITDA up 8 percent'),
    }
    apply_defaults(kept, fetch_yield=False)
    assert kept['forecast']['ebitda_growth']['value'] == [0.08]
    assert kept['forecast']['ebitda_growth']['source'] == 'article'


def test_sales_growth_rolls_the_margin_and_keeps_year_zero_me():
    case = {'baseline': _stated('article', ebitda=100, revenue=400)}
    case['baseline']['gross_margin'] = leaf(
        0.50, 'article', 'gross margin', period_end=FY23, basis='fiscal_year')
    case['forecast'] = {'sales_growth': leaf([0.10, 0.20], 'article', 'sales up 10 then 20')}
    apply_defaults(case, fetch_yield=False)
    margin = case['forecast']['margin_path']
    assert margin['me']['value'] == pytest.approx(100 / 400)
    assert margin['mc']['value'] == pytest.approx((0.25 + 0.50) / 2)
    # Year 1 still uses the year-0 margin. Year 2 uses EBITDA / revenue after year 1.
    me1 = 115 / 440
    assert case['forecast']['ebitda_growth']['value'] == pytest.approx([
        0.375 / 0.25 * 0.10,
        0.375 / me1 * 0.20,
    ])

    revised = update_case(case, {
        'forecast': {'sales_growth': leaf([0.10], 'prompt', 'one year of sales growth')},
    }, run=False)
    assert revised['case']['forecast']['margin_path']['me']['value'] == pytest.approx(0.25)
    assert revised['case']['forecast']['ebitda_growth']['value'] == pytest.approx([0.15])


def test_ebitda_growth_fades_like_the_sales_rate_that_produced_it():
    '''A stated EBITDA growth rate implies the sales path, so the fade matches.'''
    def case(forecast):
        forecast = dict(forecast)
        forecast['ebitda_basis'] = leaf('organic', 'assumption', 'organic')
        forecast['dwc'] = {'mode': leaf('zero', 'assumption', 'no working-capital change')}
        return {
            'path': 'ebitda',
            'ticker': 'FADE',
            'year': 4,
            'market': {'shares': leaf(10, 'assumption', 'shares')},
            'rates': {
                're': leaf(0.10, 'assumption', 'cost of equity'),
                'rd': leaf(0.05, 'assumption', 'cost of debt'),
                't': leaf(0.21, 'assumption', 'tax rate'),
                'gt': leaf(0.02, 'assumption', 'terminal growth'),
                'roict': leaf(0.15, 'assumption', 'terminal ROIC'),
            },
            'baseline': {
                'date': leaf('2025-12-31', 'assumption', 'year 0'),
                'revenue': leaf(400, 'assumption', 'revenue'),
                'ebitda': leaf(100, 'assumption', 'ebitda'),
                'gross_margin': leaf(0.50, 'assumption', 'gross margin'),
                'capex': leaf(1, 'assumption', 'capex'),
                'da': leaf(1, 'assumption', 'da'),
                'tax': leaf(1, 'assumption', 'tax'),
                'interest': leaf(1, 'assumption', 'interest'),
                'sbc': leaf(0, 'assumption', 'sbc'),
                'debt': leaf(5, 'assumption', 'debt'),
                'cash': leaf(2, 'assumption', 'cash'),
                'nol': leaf(0, 'assumption', 'nol'),
                'noa': leaf(0, 'assumption', 'noa'),
            },
            'forecast': forecast,
            'debt': {'mode': leaf('hold', 'assumption', 'hold year-0 debt')},
            'distribution': {'mode': leaf('none', 'assumption', 'pay out free cash flow')},
        }

    sales = case({'sales_growth': leaf([0.30], 'prompt', 'sales growth 30 percent')})
    apply_defaults(sales, fetch_yield=False)
    ebitda_rate = sales['forecast']['ebitda_growth']['value']

    ebitda = case({
        'ebitda_growth': leaf(list(ebitda_rate), 'prompt', 'EBITDA growth from 30 percent sales'),
    })
    apply_defaults(ebitda, fetch_yield=False)

    assert ebitda['forecast']['sales_growth']['source'] == 'assumption'
    assert ebitda['forecast']['sales_growth']['value'] == pytest.approx([0.30])
    assert ebitda['forecast']['margin_path']['gsnext']['value'] == pytest.approx(0.30)
    assert sales['forecast']['margin_path']['gsnext']['value'] == pytest.approx(0.30)

    def forecast_args(item):
        step = next(row for row in compile_case(item)['steps'] if row['method'] == 'forecast_ebitda')
        return step['args']

    sales_args = forecast_args(sales)
    stated_args = forecast_args(ebitda)
    for key in ('gf', 'me', 'mc', 'gsnext'):
        assert stated_args[key] == pytest.approx(sales_args[key])


def test_update_recomputes_a_derived_margin_without_reading_sources(monkeypatch):
    def boom(*args, **kwargs):
        raise AssertionError('a source was read again')

    monkeypatch.setattr('finagle.agent.sources.sec_baseline', boom)
    monkeypatch.setattr('finagle.agent.yahoo.yahoo_baseline', boom)
    monkeypatch.setattr('finagle.agent.yahoo.risk_free_rate', boom)
    with open(os.path.join(ROOT, 'examples', 'article_case.json'), encoding='utf-8') as handle:
        case = json.load(handle)
    apply_defaults(case, fetch_yield=False)
    me = case['forecast']['margin_path']['me']['value']
    assert me == pytest.approx(240 / 1200)

    revised = update_case(case, {
        'rates': {'gt': leaf(0.02, 'prompt', 'use 2 percent terminal growth')},
    }, run=False)
    assert revised['case']['baseline']['ebitda']['value'] == 240
    assert revised['case']['rates']['gt']['source'] == 'prompt'
    assert revised['case']['forecast']['margin_path']['me']['value'] == me

    edited = update_case(case, {
        'baseline': {'ebitda': leaf(
            300, 'prompt', 'use 300', period_end=FY23, basis='fiscal_year', currency='USD',
        )},
    }, run=False)
    assert edited['case']['forecast']['margin_path']['me']['value'] == pytest.approx(300 / 1200)
    assert 'baseline.ebitda' in edited['case']['forecast']['margin_path']['me']['derived_from']


def _chart_doc(page, name='article', ocr=None):
    return {
        'name': name,
        'pages': [{
            'page': page,
            'text': 'prose',
            'charts': [{'png': 'page_%d.png' % page, 'ocr': ocr, 'needs_visual_read': ocr is None}],
        }],
    }


def test_build_baseline_rejects_an_uncited_chart_page():
    result = build_baseline(
        'XMPL',
        article={'revenue': leaf(100, 'article', 'revenue was 100', period_end=FY23, basis='fiscal_year', currency='USD')},
        documents=[_chart_doc(9, ocr='364.9')],
        period_end=FY23,
        yahoo_client=FakeYahoo(),
        user_agent=UA,
    )
    assert result['ok'] is False
    assert result['unread_charts'][0]['page'] == 9
    assert result['unread_charts'][0]['ocr'] == '364.9'
    assert 'case' not in result


def test_build_baseline_accepts_a_chart_citation_and_a_blank_image(sec):
    article = {
        'revenue': leaf(
            364.9, 'article', 'p. 9 chart OCR: 2026 revenue 364.9',
            period_end=FY23, basis='fiscal_year', currency='USD',
        ),
    }
    deck = {
        'name': 'Harrow 2Q26 investor presentation',
        'leaves': {
            'cash': leaf(1, 'attachment', 'p. 2 image: no numeric labels', period_end=FY23, basis='fiscal_year', currency='USD'),
        },
    }
    documents = [
        _chart_doc(9, ocr='364.9'),
        _chart_doc(2, name='Harrow 2Q26 investor presentation'),
    ]
    result = build_baseline(
        'XMPL', article=article, attachments=[deck], documents=documents,
        period_end=FY23, yahoo_client=FakeYahoo(), user_agent=UA,
    )
    assert result.get('unread_charts') in (None, [])
    assert result['ok'] is True
    assert result['baseline']['revenue']['value'] == 364.9


def test_read_pdf_writes_the_ocr_block_and_skips_a_logo(tmp_path):
    def reader(path):
        return [
            {'page': 1, 'text': 'logo only', 'images': [{'area_fraction': 0.01}]},
            {'page': 3, 'text': 'edge', 'images': [{'area_fraction': 0.08, 'ocr': 'edge label'}]},
            {'page': 9, 'text': '2026 Revenue Prediction', 'images': [{'area_fraction': 0.2, 'ocr': '2026 revenue 364.9'}]},
        ]

    result = read_pdf(tmp_path / 'article.pdf', tmp_path, name='article', reader=reader)
    text = (tmp_path / 'article_extract.txt').read_text(encoding='utf-8')
    assert '--- chart p. 9 ---' in text
    assert 'OCR: 2026 revenue 364.9' in text
    assert '--- chart p. 3 ---' in text
    assert '--- chart p. 1 ---' not in text
    assert result['name'] == 'article'
    assert result['pages'][0]['charts'] == []
    assert result['pages'][2]['charts'][0]['needs_visual_read'] is False


def test_read_pdf_marks_a_chart_unread_when_ocr_is_missing(tmp_path):
    def reader(path):
        return [{'page': 9, 'text': 'chart page', 'images': [{'area_fraction': 0.5}]}]

    result = read_pdf(tmp_path / 'note.pdf', tmp_path, reader=reader)
    text = (tmp_path / 'note_extract.txt').read_text(encoding='utf-8')
    assert 'UNREAD CHART: open page_9.png' in text
    assert result['pages'][0]['charts'][0]['ocr'] is None
    assert result['pages'][0]['charts'][0]['needs_visual_read'] is True


def test_working_capital_defaults_to_its_share_of_revenue():
    case = {
        'baseline': {'wc': leaf(12.0, '10k', 'current assets', period_end=FY23,
                                basis='fiscal_year', currency='USD')},
        'forecast': {},
        'rates': {},
    }
    filled = apply_defaults(case, fetch_yield=False)
    assert case['forecast']['dwc']['mode']['value'] == 'revenue'
    assert 'share of revenue' in case['forecast']['dwc']['mode']['evidence']
    assert case['baseline']['dwc']['value'] == 0
    assert case['baseline']['dwc']['source'] == 'assumption'
    assert 'forecast.dwc.mode' in filled['filled']
    assert 'baseline.dwc' in filled['filled']


def test_missing_working_capital_stays_at_no_change():
    case = {'baseline': {}, 'forecast': {}, 'rates': {}}
    apply_defaults(case, fetch_yield=False)
    assert case['forecast']['dwc']['mode']['value'] == 'zero'
    assert 'could not be loaded' in case['forecast']['dwc']['mode']['evidence']


def test_yahoo_baseline_reads_working_capital_from_the_prior_column():
    rows = {period: dict(values) for period, values in YAHOO_ROWS.items()}
    rows[FY23].update({
        'Current Assets': 200e6, 'Current Liabilities': 90e6, 'Current Debt': 20e6,
    })
    rows[FY22].update({
        'Current Assets': 150e6, 'Current Liabilities': 70e6, 'Current Debt': 10e6,
    })
    names = _BALANCE + ('Current Assets', 'Current Liabilities', 'Current Debt')
    handle = FakeTicker(rows, FakeYahoo().info)
    handle.balance_sheet = _table(rows, names)
    result = yahoo_baseline('XMPL', client=lambda symbol: handle)
    # FY23: 200 - 95 - (90 - 20) = 35. FY22: 150 - 80 - (70 - 10) = 10.
    assert result['baseline']['wc']['value'] == pytest.approx(35.0)
    assert result['baseline']['wc']['source'] == 'yahoo'
    assert result['baseline']['dwc']['value'] == pytest.approx(25.0)
    assert 'dwc' not in result['not_in_yahoo']


def test_yahoo_gross_profit_becomes_a_margin():
    rows = {FY23: dict(YAHOO_ROWS[FY23])}
    handle = FakeTicker(rows, FakeYahoo().info)
    handle.income_stmt.loc['Gross Profit'] = [520e6]
    result = yahoo_baseline('XMPL', client=lambda symbol: handle)
    margin = result['baseline']['gross_margin']
    assert margin['value'] == pytest.approx(520 / 1300)
    assert margin['basis'] == 'fiscal_year'
    assert 'currency' not in margin
