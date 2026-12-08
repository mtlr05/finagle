import json
import os

import pandas as pd
import pytest

from finagle.agent.compile import compile_case, normalize_assumed_paths
from finagle.agent.runner import notebook_code, run_case, sanity_flags


def _exec_notebook(code):
    '''Run the generated cell without writing the Excel workbook.'''
    code = code.replace('\nco.display_fin()\n', '\n# co.display_fin()\n')
    namespace = {}
    exec(code, namespace)
    return namespace


def leaf(value):
    return {
        'value': value,
        'source': 'assumption',
        'evidence': 'replay of an existing notebook case',
    }


def stated(value):
    '''A capex or SBC path taken from a notebook, not invented by the agent.'''
    return {
        'value': value,
        'source': 'prompt',
        'evidence': 'figures from the existing notebook case',
    }


def _rates(rd, re, t, gt, roict):
    return {
        'rd': leaf(rd),
        're': leaf(re),
        't': leaf(t),
        'gt': leaf(gt),
        'roict': leaf(roict),
    }


def _baseline(date, ebitda, capex, da, tax, interest, sbc, debt, cash, nol, noa):
    return {
        'date': leaf(date),
        'ebitda': leaf(ebitda),
        'ebitda_definition': leaf('before_sbc'),
        'capex': leaf(capex),
        'da': leaf(da),
        'tax': leaf(tax),
        'interest': leaf(interest),
        'sbc': leaf(sbc),
        'debt': leaf(debt),
        'cash': leaf(cash),
        'nol': leaf(nol),
        'noa': leaf(noa),
    }


def disck_case():
    ebitda = [13.7, 13.8, 14.0, 14.7, 16.0, 18.1, 19.6, 21.4, 23.7, 26.4, 29.7]
    capex = [1.4, 1.5, 1.6, 1.6, 1.8, 2.0, 2.0, 2.1, 2.2, 2.4, 2.5]
    debt = [51.7, 43.3, 34.6, 36.6, 40.0, 45.2, 48.9, 53.6, 59.3, 74.3, 80]
    return {
        'path': 'ebitda',
        'ticker': 'DISCK',
        'year': 10,
        'market': {'shares': leaf(2.3)},
        'rates': _rates(0.065, 0.10, 0.21, 0.02, 0.75),
        'baseline': _baseline(
            '2021-12-31', 13.7, 1.4, [6.8, 7.0, 7.3, 8.0, 9.0],
            0.68, 3.6, 0, 51.7, 0, 0, 0,
        ),
        'forecast': {
            'ebitda_basis': leaf('organic'),
            'acquisition_disclosure': {'status': leaf('none')},
            'ebitda': leaf(ebitda),
            'capex': stated(capex),
            'sbc': stated([0] * 11),
            'dwc': {'mode': leaf('zero')},
        },
        'debt': {
            'mode': leaf('target'),
            'leverage': leaf(2.5),
            'start_year': leaf(1),
            'values': leaf(debt),
        },
        'distribution': {
            'mode': leaf('max_buybacks'),
            'price': leaf(28.22),
            'price_path': leaf('proportional'),
        },
    }


def frg_acquire_case():
    capex = [40, 46.0, 50.6, 55.7, 61.2, 67.3, 73.2, 78.6, 83.3, 87.2, 90.1]
    return {
        'path': 'ebitda',
        'ticker': 'FRG',
        'year': 10,
        'market': {'shares': leaf(0.744 + 40.295)},
        'rates': _rates(0.065, 0.10, 0.21, 0.02, 0.15),
        'baseline': _baseline(
            '2021-12-26', 330, 40, [51.847, 54.4],
            0, 70, 0, 1072.9, 159.72, 127.4, 55.86,
        ),
        'forecast': {
            'ebitda_basis': leaf('organic'),
            'acquisition_disclosure': {
                'status': leaf('future_deals'),
                'deal_spend': leaf([6.52 * 330 * 0.2696]),
            },
            'ebitda_growth': leaf([0.15, 0.1, 0.1, 0.1, 0.1]),
            'capex': stated(capex),
            'sbc': stated([0] * 11),
            'dwc': {'mode': leaf('zero')},
        },
        'debt': {
            'mode': leaf('target'),
            'leverage': leaf(2.5),
            'start_year': leaf(1),
        },
        'acquisitions': [{
            'year': leaf(0),
            'ebitda_frac': leaf(0.2696),
            'multiple': leaf(6.52),
            'leverage': leaf(6.52),
            'next_growth': leaf(0.1),
            'capex_frac': leaf(0.22),
            'pay_from_cash': leaf(True),
        }],
        'distribution': {
            'mode': leaf('max_buybacks'),
            'price': leaf(45),
            'price_path': leaf('proportional'),
        },
    }


def pl_allocate_case():
    ebitda = [-64, -35, 42, 162, 242, 354, 502, 694, 933, 1219, 1548, 1907, 2278, 2637, 2956, 3205]
    capex = [26, 38, 50, 61, 87, 120, 161, 210, 268, 332, 400, 468, 531, 584, 622, 641]
    return {
        'path': 'ebitda',
        'ticker': 'PL',
        'year': 15,
        'market': {'shares': leaf(270 + 12.8 + 21.459 + 8)},
        'rates': _rates(0.075, 0.10, 0.21, 0.02, 0.15),
        'baseline': _baseline(
            '2023-01-31', -64, 26, 60,
            0, 0, 80, 0, 598 - 45, 114.6, 0,
        ),
        'forecast': {
            'ebitda_basis': leaf('organic'),
            'acquisition_disclosure': {'status': leaf('none')},
            'ebitda': leaf(ebitda),
            'capex': stated(capex),
            'sbc': stated([80, 80, 80, 80, 80]),
            'sbc_rate_terminal': leaf(0.17),
            'dwc': {'mode': leaf('zero')},
        },
        'debt': {
            'mode': leaf('target'),
            'leverage': leaf(1),
            'start_year': leaf(4),
        },
        'distribution': {
            'mode': leaf('buyback_schedule'),
            'schedule': leaf([0]),
            'price': leaf(10),
            'price_path': leaf('constant'),
        },
    }


def _assert_matches(result, pickle_name):
    assert result['ok'], {
        'validation': result['validation'],
        'error': result.get('error'),
        'log': result['log'],
        'flags': result['sanity_flags'],
    }
    answer = pd.read_pickle(os.path.join(os.path.dirname(__file__), pickle_name))
    equity = [row['equity'] for row in result['years']]
    firm = [row['firm'] for row in result['years']]
    assert equity == pytest.approx(list(answer.loc['equity']), rel=1e-9, abs=1e-9)
    assert firm == pytest.approx(list(answer.loc['firm']), rel=1e-9, abs=1e-9)


def test_disck_matches_the_ebitda_snapshot():
    result = run_case(disck_case())
    _assert_matches(result, 'fcf_from_ebitda.pkl')
    assert [step['method'] for step in result['steps']] == [
        'fcf_from_ebitda', 'fcf_to_debt', 'fcf_to_buyback', 'value',
    ]
    assert 'import finagle as cmp' in result['notebook_code']
    assert result['value_per_share'] == pytest.approx(result['equity'] / 2.3)


def test_frg_acquisition_matches_the_snapshot():
    result = run_case(frg_acquire_case())
    _assert_matches(result, 'fcf_to_acquire.pkl')
    methods = [step['method'] for step in result['steps']]
    assert methods == [
        'forecast_ebitda', 'load_financials', 'fcf_from_ebitda',
        'fcf_to_acquire', 'fcf_to_debt', 'fcf_to_buyback', 'value',
    ]
    acquire = next(step for step in result['steps'] if step['method'] == 'fcf_to_acquire')
    assert acquire['args']['ebitda_frac'] == pytest.approx(0.2696)
    assert 'ebitda_frac=' in result['notebook_code']


def test_pl_allocate_matches_the_snapshot():
    result = run_case(pl_allocate_case())
    _assert_matches(result, 'fcf_to_allocate.pkl')
    assert [step['method'] for step in result['steps']] == [
        'forecast_sbc', 'load_financials', 'fcf_from_ebitda',
        'fcf_to_debt', 'fcf_to_allocate', 'value',
    ]
    allocate = next(step for step in result['steps'] if step['method'] == 'fcf_to_allocate')
    assert allocate['args']['buybacks'] == [0]
    assert allocate['args']['dp'] == 'constant'


def test_run_does_not_write_the_log_into_the_working_directory(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    result = run_case(disck_case())
    assert result['ok']
    assert list(tmp_path.iterdir()) == []


def test_acquired_ebitda_becomes_a_fraction_of_that_years_ebitda():
    case = {
        'path': 'ebitda',
        'ticker': 'DEAL',
        'year': 3,
        'market': {'shares': leaf(10)},
        'rates': _rates(0.05, 0.10, 0.21, 0.02, 0.30),
        'baseline': _baseline(
            '2021-12-31', 10, 1, 1, 1, 0.5, 0, 5, 10, 0, 0,
        ),
        'forecast': {
            'ebitda_basis': leaf('organic'),
            'acquisition_disclosure': {
                'status': leaf('future_deals'),
                'deal_spend': leaf([0, 17.6]),
            },
            'ebitda': leaf([10, 11, 12, 13]),
            'capex': stated([1, 1, 1, 1]),
            'sbc': stated([0, 0, 0, 0]),
            'dwc': {'mode': leaf('zero')},
        },
        'debt': {'mode': leaf('hold')},
        'acquisitions': [{
            'year': leaf(1),
            'acquired_ebitda': leaf(2.2),
            'multiple': leaf(8),
            'leverage': leaf(0),
            'next_growth': leaf(0.1),
            'capex_frac': leaf(0.1),
            'pay_from_cash': leaf(False),
        }],
        'distribution': {'mode': leaf('none')},
    }
    result = run_case(case)
    assert result['ok'], {'error': result.get('error'), 'log': result['log']}
    acquire = next(step for step in result['steps'] if step['method'] == 'fcf_to_acquire')
    assert acquire['args']['ebitda_frac'] == pytest.approx(2.2 / 11)
    assert 'ebitda_frac=' in result['notebook_code']


def test_deal_value_uses_the_multiple_before_the_fraction():
    case = {
        'path': 'ebitda',
        'ticker': 'DEAL2',
        'year': 3,
        'market': {'shares': leaf(10)},
        'rates': _rates(0.05, 0.10, 0.21, 0.02, 0.30),
        'baseline': _baseline(
            '2021-12-31', 10, 1, 1, 1, 0.5, 0, 5, 10, 0, 0,
        ),
        'forecast': {
            'ebitda_basis': leaf('organic'),
            'acquisition_disclosure': {
                'status': leaf('future_deals'),
                'deal_spend': leaf([0, 22]),
            },
            'ebitda': leaf([10, 11, 12, 13]),
            'capex': stated([1, 1, 1, 1]),
            'sbc': stated([0, 0, 0, 0]),
            'dwc': {'mode': leaf('zero')},
        },
        'debt': {'mode': leaf('hold')},
        'acquisitions': [{
            'year': leaf(1),
            'deal_value': leaf(22),
            'multiple': leaf(10),
            'leverage': leaf(0),
            'next_growth': leaf(0.1),
            'capex_frac': leaf(0.1),
            'pay_from_cash': leaf(False),
        }],
        'distribution': {'mode': leaf('none')},
    }
    result = run_case(case)
    assert result['ok'], {'error': result.get('error'), 'log': result['log']}
    acquire = next(step for step in result['steps'] if step['method'] == 'fcf_to_acquire')
    assert acquire['args']['ebitda_frac'] == pytest.approx(2.2 / 11)


def test_direct_fcfe_matches_the_snapshot():
    case = {
        'path': 'fcfe',
        'ticker': 'abc',
        'year': 6,
        'rates': {'re': leaf(0.0557 + 0.0214), 'gt': leaf(0.0214)},
        'baseline': {'date': leaf('2021-12-31')},
        'fcfe': leaf([0, 155.76, 161.20, 166.84, 172.67, 178.71, 182.53]),
    }
    result = run_case(case)
    assert result['ok'], {'error': result.get('error'), 'log': result['log'], 'validation': result['validation']}
    answer = pd.read_pickle(os.path.join(os.path.dirname(__file__), 'value.pkl'))
    equity = [row['equity'] for row in result['years']]
    assert equity == pytest.approx(list(answer.loc['equity']), rel=1e-9, abs=1e-9)
    assert result['value_per_share'] is None
    assert result['firm'] is None


def test_validation_failure_does_not_run():
    result = run_case({'ticker': 'NOPE'})
    assert result['ok'] is False
    assert result['value_per_share'] is None
    assert result['validation']['missing']
    assert result['notebook_code'] == ''


def test_notebook_code_reruns_the_resolved_acquisition(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    result = run_case(frg_acquire_case())
    assert result['ok']
    namespace = _exec_notebook(result['notebook_code'])
    assert namespace['co'].fin['equity'].iloc[0] == pytest.approx(result['equity'])


def test_earnings_path_reports_equity_only():
    case = {
        'path': 'earnings',
        'ticker': 'xyz',
        'year': 5,
        'market': {'shares': leaf(1)},
        'rates': {'re': leaf(0.12), 'gt': leaf(0.01)},
        'baseline': {'date': leaf('2021-12-31')},
        'earnings': {
            'e': leaf(1),
            'payout': leaf(0.5),
            'gf': leaf([0.05, 0.04]),
            'roe': leaf(0.15),
        },
    }
    result = run_case(case)
    assert result['ok'], {
        'error': result.get('error'),
        'log': result['log'],
        'validation': result['validation'],
    }
    assert result['value_per_share'] is None
    assert result['firm'] is None
    answer = pd.read_pickle(os.path.join(os.path.dirname(__file__), 'fcf_from_earnings.pkl'))
    equity = [row['equity'] for row in result['years']]
    assert equity == pytest.approx(list(answer.loc['equity']), rel=1e-9, abs=1e-9)


def test_acquisition_reporting_shows_mna_and_reconciles_ebitda():
    case = {
        'path': 'ebitda',
        'ticker': 'DEAL',
        'year': 3,
        'market': {'shares': leaf(10)},
        'rates': _rates(0.05, 0.10, 0.21, 0.02, 0.30),
        'baseline': _baseline(
            '2021-12-31', 10, 1, 1, 1, 0.5, 0, 5, 10, 0, 0,
        ),
        'forecast': {
            'ebitda_basis': leaf('organic'),
            'acquisition_disclosure': {
                'status': leaf('future_deals'),
                'deal_spend': leaf([0, 17.6]),
            },
            'ebitda': leaf([10, 11, 12, 13]),
            'capex': stated([1, 1, 1, 1]),
            'sbc': stated([0, 0, 0, 0]),
            'dwc': {'mode': leaf('zero')},
        },
        'debt': {'mode': leaf('hold')},
        'acquisitions': [{
            'year': leaf(1),
            'acquired_ebitda': leaf(2.2),
            'multiple': leaf(8),
            'leverage': leaf(0),
            'next_growth': leaf(0.1),
            'capex_frac': leaf(0.1),
            'pay_from_cash': leaf(False),
        }],
        'distribution': {'mode': leaf('none')},
        'article': {'ebitda_total': leaf([10, 11, 14.2, 15.42])},
    }
    result = run_case(case)
    assert result['ok'], {'error': result.get('error'), 'log': result['log'], 'flags': result['sanity_flags']}
    assert result['years'][1]['MnA'] == pytest.approx(17.6)
    assert result['years'][0]['MnA'] == pytest.approx(0)
    assert 'dDebt' in result['years'][1]
    summary = result['acquisitions_summary']
    assert len(summary) == 1
    assert summary[0]['year'] == 1
    assert summary[0]['mna'] == pytest.approx(17.6)
    assert summary[0]['acquired_ebitda'] == pytest.approx(2.2)
    assert summary[0]['multiple'] == pytest.approx(8)
    assert result['ebitda_reconciliation'][2]['model'] == pytest.approx(14.2)
    assert result['ebitda_reconciliation'][2]['gap'] == pytest.approx(0, abs=1e-9)
    assert result['sanity_flags'] == []


def test_a_gap_in_ebitda_or_deal_spend_is_flagged():
    case = {
        'path': 'ebitda',
        'ticker': 'DEAL',
        'year': 3,
        'market': {'shares': leaf(10)},
        'rates': _rates(0.05, 0.10, 0.21, 0.02, 0.30),
        'baseline': _baseline(
            '2021-12-31', 10, 1, 1, 1, 0.5, 0, 5, 10, 0, 0,
        ),
        'forecast': {
            'ebitda_basis': leaf('organic'),
            'acquisition_disclosure': {
                'status': leaf('future_deals'),
                'deal_spend': leaf([0, 100]),
            },
            'ebitda': leaf([10, 11, 12, 13]),
            'capex': stated([1, 1, 1, 1]),
            'sbc': stated([0, 0, 0, 0]),
            'dwc': {'mode': leaf('zero')},
        },
        'debt': {'mode': leaf('hold')},
        'acquisitions': [{
            'year': leaf(1),
            'acquired_ebitda': leaf(2.2),
            'multiple': leaf(8),
            'leverage': leaf(0),
            'next_growth': leaf(0.1),
            'capex_frac': leaf(0.1),
            'pay_from_cash': leaf(False),
        }],
        'distribution': {'mode': leaf('none')},
        'article': {'ebitda_total': leaf([10, 11, 20, 15.42])},
    }
    result = run_case(case)
    assert result['ok']
    assert 'model EBITDA differs from the article total by more than 5%' in result['sanity_flags']
    assert 'MnA differs from disclosed deal spend by more than 10%' in result['sanity_flags']


def test_negative_terminal_depreciation_is_a_warning(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    case = json.load(open(os.path.join(os.path.dirname(__file__), '..', 'examples', 'article_case.json')))
    case['baseline']['capex']['value'] = 1
    case['baseline']['sbc']['value'] = 0
    # A stated full path keeps capex near 1, so the depreciation plug goes negative.
    case['forecast']['capex']['value'] = [1 + 0.1 * i for i in range(11)]
    case['forecast']['ebitda_growth']['value'] = [0]
    case['rates']['gt']['value'] = 0.04
    case['rates']['roict']['value'] = 0.05
    result = run_case(case)
    assert result['ok'], {'error': result.get('error'), 'log': result['log'], 'validation': result['validation']}
    assert result['value_per_share'] > 0
    assert result['case']['ticker'] == 'XMPL'
    assert any('negative depreciation' in row['message'] and row['level'] == 'WARNING' for row in result['log'])
    assert not any(row['level'] == 'ERROR' for row in result['log'])


def test_sales_growth_seeds_the_revenue_prefix(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    revenue0 = 272.303
    g1 = 0.3401
    g2 = 0.2329
    case = {
        'path': 'ebitda',
        'ticker': 'SALES',
        'year': 4,
        'market': {'shares': leaf(10)},
        'rates': _rates(0.05, 0.10, 0.21, 0.02, 0.15),
        'baseline': _baseline(
            '2025-12-31', 61.923, 0.887, 18.906, 3.771, 24.18, 12.502,
            250, 72.927, 0, 0,
        ),
        'forecast': {
            'ebitda_basis': leaf('organic'),
            'acquisition_disclosure': {'status': leaf('none')},
            'ebitda_growth': leaf([0.73, 0.50]),
            'sales_growth': leaf([g1, g2]),
            'margin_path': {
                'me': leaf(0.2274),
                'mc': leaf(0.4890),
                'gsnext': leaf(g2),
            },
            'capex': leaf([0.887] * 5),
            'sbc': leaf([12.502] * 5),
            'dwc': {'mode': leaf('zero')},
        },
        'debt': {'mode': leaf('hold')},
        'distribution': {'mode': leaf('none')},
    }
    case['baseline']['revenue'] = leaf(revenue0)
    year1 = revenue0 * (1 + g1)
    compiled = compile_case(case)
    assert compiled['financials']['revenue'] == pytest.approx([
        revenue0, year1, year1 * (1 + g2),
    ])
    methods = [step['method'] for step in compiled['steps']]
    assert 'forecast_sbc' in methods
    capex_step = next(step for step in compiled['steps'] if step['method'] == 'forecast_capex')
    assert capex_step['args']['method'] is None

    result = run_case(case)
    assert result['ok'], {
        'error': result.get('error'),
        'log': result.get('log'),
        'validation': result.get('validation'),
    }
    assert result['case']['forecast']['capex']['value'] == [0.887]
    assert any(
        'forecast.capex was a path no source stated' in warning
        for warning in result['validation']['warnings']
    )
    assert repr(revenue0) in result['notebook_code']
    namespace = _exec_notebook(result['notebook_code'])
    forecast = namespace['co']._forecasts['revenue']
    assert forecast[0] == pytest.approx(revenue0)
    assert forecast[1] == pytest.approx(year1)


def test_forecast_ebitda_uses_the_handoff_margin(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    from finagle.agent.defaults import apply_defaults

    revenue0 = 400.0
    ebitda0 = 100.0
    sales = [0.10, 0.20]
    case = {
        'path': 'ebitda',
        'ticker': 'ROLL',
        'year': 4,
        'market': {'shares': leaf(10)},
        'rates': _rates(0.05, 0.10, 0.21, 0.02, 0.15),
        'baseline': _baseline(
            '2025-12-31', ebitda0, 1, 1, 1, 1, 1,
            5, 2, 0, 0,
        ),
        'forecast': {
            'ebitda_basis': leaf('organic'),
            'acquisition_disclosure': {'status': leaf('none')},
            'sales_growth': leaf(sales),
            'dwc': {'mode': leaf('zero')},
        },
        'debt': {'mode': leaf('hold')},
        'distribution': {'mode': leaf('none')},
    }
    case['baseline']['revenue'] = leaf(revenue0)
    case['baseline']['gross_margin'] = leaf(0.50)
    apply_defaults(case, fetch_yield=False)
    assert case['forecast']['margin_path']['me']['value'] == pytest.approx(ebitda0 / revenue0)

    compiled = compile_case(case)
    step = next(item for item in compiled['steps'] if item['method'] == 'forecast_ebitda')
    revenue_l = revenue0 * (1 + sales[0]) * (1 + sales[1])
    ebitda = ebitda0
    for rate in case['forecast']['ebitda_growth']['value']:
        ebitda *= 1 + rate
    assert step['args']['me'] == pytest.approx(ebitda / revenue_l)
    assert step['args']['me'] != pytest.approx(ebitda0 / revenue0)

    result = run_case(case)
    assert result['ok'], result.get('error')
    assert result['case']['forecast']['margin_path']['me']['value'] == pytest.approx(0.25)
    code = result['notebook_code']
    assert '# co.forecast_ebitda(ebitda_ttm, gf, financials)\n' in code
    assert '\nco.forecast_ebitda(ebitda_ttm, gf, financials, me=me, mc=mc, gsnext=gsnext)\n' in code
    assert "# co.fcf_to_buyback(price=price, dp='proportional')" in code
    assert '\nco.display_fin()\n' in code
    namespace = _exec_notebook(code)
    forecast = namespace['co']._forecasts['revenue']
    gsnext = case['forecast']['margin_path']['gsnext']['value']
    assert forecast[3] == pytest.approx(revenue_l * (1 + gsnext))

    short = {
        'path': 'ebitda',
        'ticker': 'SHORT',
        'year': 4,
        'market': {'shares': leaf(10)},
        'rates': _rates(0.05, 0.10, 0.21, 0.02, 0.15),
        'baseline': _baseline(
            '2025-12-31', ebitda0, 1, 1, 1, 1, 1,
            5, 2, 0, 0,
        ),
        'forecast': {
            'ebitda_basis': leaf('organic'),
            'acquisition_disclosure': {'status': leaf('none')},
            'ebitda_growth': leaf([0.10, 0.10]),
            'sales_growth': leaf([0.05]),
            'margin_path': {
                'me': leaf(0.25),
                'mc': leaf(0.40),
                'gsnext': leaf(0.05),
            },
            'dwc': {'mode': leaf('zero')},
        },
        'debt': {'mode': leaf('hold')},
        'distribution': {'mode': leaf('none')},
    }
    short['baseline']['revenue'] = leaf(revenue0)
    compiled = compile_case(short)
    step = next(item for item in compiled['steps'] if item['method'] == 'forecast_ebitda')
    assert step['args']['me'] == pytest.approx(0.25)


def _capex_case(revenue=None, margin=False, explicit_ebitda=False, sales_growth=None):
    year = 2
    baseline = _baseline('2021-12-31', 10, 1, 1, 1, 1, 0, 5, 2, 0, 0)
    if revenue is not None:
        baseline['revenue'] = leaf(revenue)
    forecast = {
        'ebitda_basis': leaf('organic'),
        'acquisition_disclosure': {'status': leaf('none')},
        'dwc': {'mode': leaf('zero')},
    }
    if explicit_ebitda:
        forecast['ebitda'] = leaf([10, 11, 12])
    else:
        forecast['ebitda_growth'] = leaf([0.10])
    if sales_growth is not None:
        forecast['sales_growth'] = leaf(sales_growth)
    if margin:
        forecast['margin_path'] = {
            'me': leaf(0.20),
            'mc': leaf(0.30),
            'gsnext': leaf(0.05),
        }
    return {
        'path': 'ebitda',
        'ticker': 'CAPEX',
        'year': year,
        'market': {'shares': leaf(10)},
        'rates': _rates(0.05, 0.10, 0.21, 0.02, 0.15),
        'baseline': baseline,
        'forecast': forecast,
        'debt': {'mode': leaf('hold')},
        'distribution': {'mode': leaf('none')},
    }


def test_revenue_mode_compiles_forecast_dwc_before_capex():
    case = _capex_case(revenue=100, margin=True)
    case['baseline']['wc'] = leaf(15)
    case['baseline']['dwc'] = leaf(2)
    case['forecast']['dwc'] = {'mode': leaf('revenue')}
    compiled = compile_case(case)
    methods = [step['method'] for step in compiled['steps']]
    assert methods[:4] == [
        'forecast_ebitda', 'forecast_dwc', 'forecast_sbc', 'forecast_capex',
    ]
    step = next(item for item in compiled['steps'] if item['method'] == 'forecast_dwc')
    assert step['args'] == {'dwc_f': [2], 'wc0': 15}
    assert step['pass_financials'] is True
    code = notebook_code(compiled, compiled['steps'])
    assert 'co.forecast_dwc(' in code
    assert code.index('forecast_dwc') < code.index('forecast_capex')


def test_compiler_leaves_the_capex_method_to_the_default_when_revenue_is_forecast():
    compiled = compile_case(_capex_case(revenue=100, margin=True))
    methods = [step['method'] for step in compiled['steps']]
    assert methods[:3] == ['forecast_ebitda', 'forecast_sbc', 'forecast_capex']
    capex = next(step for step in compiled['steps'] if step['method'] == 'forecast_capex')
    assert capex['args']['method'] is None

    full_revenue = _capex_case(revenue=100, explicit_ebitda=True, sales_growth=[0.1, 0.1])
    compiled = compile_case(full_revenue)
    capex = next(step for step in compiled['steps'] if step['method'] == 'forecast_capex')
    assert capex['args']['method'] is None
    assert 'forecast_ebitda' not in [step['method'] for step in compiled['steps']]


def test_compiler_leaves_the_capex_method_to_the_default_without_a_revenue_forecast():
    compiled = compile_case(_capex_case())
    methods = [step['method'] for step in compiled['steps']]
    assert methods[:3] == ['forecast_ebitda', 'forecast_sbc', 'forecast_capex']
    capex = next(step for step in compiled['steps'] if step['method'] == 'forecast_capex')
    assert capex['args']['method'] is None

    short_revenue = _capex_case(revenue=100, explicit_ebitda=True)
    compiled = compile_case(short_revenue)
    capex = next(step for step in compiled['steps'] if step['method'] == 'forecast_capex')
    assert capex['args']['method'] is None


def test_a_stated_full_capex_list_is_kept():
    case = _capex_case()
    case['forecast']['capex'] = {
        'value': [1, 2, 3],
        'source': 'article',
        'evidence': 'capex of 1, 2 and 3',
    }
    case['forecast']['sbc'] = {
        'value': [0, 0, 0],
        'source': 'article',
        'evidence': 'no stock-based compensation',
    }
    normalized, warnings = normalize_assumed_paths(case)
    assert normalized['forecast']['capex']['value'] == [1, 2, 3]
    assert warnings == []
    compiled = compile_case(case)
    assert 'forecast_capex' not in [step['method'] for step in compiled['steps']]


def test_a_short_assumed_capex_path_that_changes_is_kept():
    case = _capex_case()
    case['year'] = 4
    case['forecast']['capex'] = leaf([1, 1.5])
    normalized, warnings = normalize_assumed_paths(case)
    assert normalized['forecast']['capex']['value'] == [1, 1.5]
    assert warnings == []


def test_normalizing_an_assumed_path_twice_is_the_same():
    case = _capex_case()
    case['forecast']['capex'] = leaf([1, 1, 1])
    case['forecast']['sbc'] = leaf([0, 0])
    once, warnings = normalize_assumed_paths(case)
    twice, again = normalize_assumed_paths(once)
    assert once == twice
    assert once['forecast']['capex']['value'] == [1]
    assert once['forecast']['sbc']['value'] == [0]
    assert again == []
    assert any('forecast.capex' in warning for warning in warnings)
    assert any('forecast.sbc' in warning for warning in warnings)


def test_sanity_flags_follow_the_cash_rules():
    assert sanity_flags(0.1, 0.02, [1, -0.1], [0, -5, 1], 0.08) == ['negative cash']
    assert sanity_flags(0.1, 0.02, [1], [0, -5, -1], 0.08) == ['negative FCFE after year 1']
    assert 're <= gt' in sanity_flags(0.02, 0.02, [], [], 0.03)
    assert 'wacc <= gt' in sanity_flags(0.1, 0.02, [], [], 0.02)
    assert sanity_flags(0.1, 0.02, [0], [1, 1, 1], 0.08) == []


def test_a_full_capex_list_still_stores_a_nonzero_pass_through():
    case = _capex_case()
    case['forecast']['capex'] = stated([1, 2, 3])
    case['forecast']['sbc'] = stated([0, 0, 0])
    case['rates']['lam'] = leaf(0.25)
    case['rates']['inflation'] = leaf(0.023)
    compiled = compile_case(case)
    capex = next(step for step in compiled['steps'] if step['method'] == 'forecast_capex')
    assert capex['args']['lam'] == 0.25
    assert capex['args']['inflation'] == 0.023
    result = run_case(case)
    assert 'lam=' in result['notebook_code']
    assert 'inflation=' in result['notebook_code']
