from finagle.agent.catalog import VALUE_FROM_ARTICLE, describe_inputs
from finagle.agent.schema import CASE_JSON_SCHEMA, case_tool_schema
from finagle.agent.validate import validate_case


def leaf(value, **extra):
    item = {
        'value': value,
        'source': 'assumption',
        'evidence': 'stated for this test',
    }
    item.update(extra)
    return item


def minimal_case():
    return {
        'path': 'ebitda',
        'ticker': 'TEST',
        'year': 2,
        'market': {'shares': leaf(10), 'price': leaf(20)},
        'rates': {
            're': leaf(0.10),
            'rd': leaf(0.05),
            't': leaf(0.21),
            'gt': leaf(0.02),
            'roict': leaf(0.15),
        },
        'baseline': {
            'date': leaf('2021-12-31'),
            'ebitda': leaf(10),
            'ebitda_definition': leaf('before_sbc'),
            'capex': leaf(1),
            'da': leaf(1),
            'tax': leaf(1),
            'interest': leaf(1),
            'sbc': leaf(0),
            'debt': leaf(5),
            'cash': leaf(2),
            'nol': leaf(0),
            'noa': leaf(0),
        },
        'forecast': {
            'ebitda_basis': leaf('organic'),
            'acquisition_disclosure': {'status': leaf('none')},
            'ebitda_growth': leaf([0.10]),
            'dwc': {'mode': leaf('zero')},
        },
        'debt': {'mode': leaf('hold')},
        'distribution': {'mode': leaf('none')},
    }


def test_minimal_case_is_complete():
    report = validate_case(minimal_case())
    assert report['errors'] == []
    assert report['missing'] == []
    assert report['warnings'] == []


def test_duplicate_debt_target_is_rejected():
    case = minimal_case()
    case['debt_target'] = {'mode': leaf('target'), 'leverage': leaf(2)}
    report = validate_case(case)
    assert any('only one debt target' in error for error in report['errors'])


def test_revenue_mode_needs_year_zero_working_capital():
    case = minimal_case()
    case['forecast']['dwc'] = {'mode': leaf('revenue')}
    report = validate_case(case)
    assert 'baseline.wc' in report['missing']
    assert 'baseline.dwc' in report['missing']


def test_revenue_mode_accepts_a_short_prefix():
    case = minimal_case()
    case['baseline']['wc'] = leaf(12)
    case['baseline']['dwc'] = leaf(1)
    case['forecast']['dwc'] = {'mode': leaf('revenue'), 'values': leaf([1, 2])}
    report = validate_case(case)
    assert report['errors'] == []
    assert report['missing'] == []


def test_a_revenue_prefix_cannot_run_past_the_horizon():
    case = minimal_case()
    case['baseline']['wc'] = leaf(12)
    case['forecast']['dwc'] = {'mode': leaf('revenue'), 'values': leaf([1, 2, 3, 4])}
    report = validate_case(case)
    assert any('longer' in error and 'dwc' in error for error in report['errors'])


def test_short_dwc_path_is_rejected():
    case = minimal_case()
    case['forecast']['dwc'] = {
        'mode': leaf('path'),
        'values': leaf([0, 1]),
    }
    report = validate_case(case)
    assert any('short' in error and 'dwc' in error for error in report['errors'])


def test_bare_number_is_missing_provenance():
    case = minimal_case()
    case['rates']['re'] = 0.10
    report = validate_case(case)
    assert any('rates.re' in error and 'missing provenance' in error for error in report['errors'])


def test_units_far_from_a_normal_multiple_warn():
    case = minimal_case()
    case['market']['shares'] = leaf(10_000_000)
    report = validate_case(case)
    assert report['errors'] == []
    assert any('millions' in warning for warning in report['warnings'])


def test_cost_of_equity_must_exceed_terminal_growth():
    case = minimal_case()
    case['rates']['re'] = leaf(0.02)
    case['rates']['gt'] = leaf(0.02)
    report = validate_case(case)
    assert any('re must be greater than gt' in error for error in report['errors'])


def reported(value, period_end='2021-12-31', **extra):
    item = {
        'value': value,
        'source': 'article',
        'evidence': 'quoted for this test',
        'period_end': period_end,
        'basis': 'fiscal_year',
        'currency': 'USD',
    }
    item.update(extra)
    return item


def test_reported_fiscal_year_leaves_are_accepted():
    case = minimal_case()
    case['baseline']['date'] = reported('2021-12-31')
    case['baseline']['ebitda'] = reported(10)
    case['market']['price'] = leaf(20, currency='USD')
    report = validate_case(case)
    assert report['errors'] == []


def test_a_figure_from_another_year_is_an_error():
    case = minimal_case()
    case['baseline']['ebitda'] = reported(10, period_end='2020-12-31')
    report = validate_case(case)
    assert any(
        'baseline.ebitda is for 2020-12-31, not the baseline year ending 2021-12-31' in error
        for error in report['errors']
    )


def test_mixed_period_ends_without_a_date_are_an_error():
    case = minimal_case()
    del case['baseline']['date']
    case['baseline']['ebitda'] = reported(10, period_end='2020-12-31')
    case['baseline']['capex'] = reported(1, period_end='2021-12-31')
    report = validate_case(case)
    assert any('different period ends' in error for error in report['errors'])


def test_trailing_twelve_months_is_rejected():
    case = minimal_case()
    case['baseline']['revenue'] = reported(100, basis='ttm')
    report = validate_case(case)
    assert any(
        'baseline.revenue is ttm' in error and 'last completed fiscal year' in error
        for error in report['errors']
    )


def test_reported_leaf_needs_basis_and_period_end():
    case = minimal_case()
    item = reported(10)
    del item['basis']
    del item['period_end']
    case['baseline']['ebitda'] = item
    errors = validate_case(case)['errors']
    assert 'baseline.ebitda needs basis fiscal_year' in errors
    assert 'baseline.ebitda needs period_end' in errors


def test_baseline_currencies_must_match():
    case = minimal_case()
    case['baseline']['ebitda'] = reported(10, currency='CAD')
    case['baseline']['capex'] = reported(1, currency='USD')
    report = validate_case(case)
    assert any('more than one currency: CAD, USD' in error for error in report['errors'])


def test_price_in_the_listing_currency_is_an_error():
    case = minimal_case()
    case['baseline']['ebitda'] = reported(10, currency='USD')
    case['market']['price'] = leaf(20, currency='CAD')
    report = validate_case(case)
    assert any(
        'market.price is in CAD but the financials are in USD' in error
        for error in report['errors']
    )


def test_attachment_and_yahoo_are_sources():
    case = minimal_case()
    case['baseline']['ebitda'] = reported(10, source='attachment', evidence='p. 47: EBITDA 10')
    case['baseline']['capex'] = reported(1, source='yahoo', evidence='Capital Expenditure')
    assert validate_case(case)['errors'] == []


def test_a_stale_price_warns():
    case = minimal_case()
    case['market']['price'] = leaf(20, as_of='2020-01-01')
    case['article'] = {'published': leaf('2024-06-01')}
    report = validate_case(case)
    assert any('older than the article date' in warning for warning in report['warnings'])


def test_ebitda_after_sbc_is_rejected():
    case = minimal_case()
    case['baseline']['ebitda_definition'] = leaf('after_sbc')
    report = validate_case(case)
    assert any('before stock-based compensation' in error for error in report['errors'])


def test_full_ebitda_path_cannot_also_carry_growth():
    case = minimal_case()
    case['forecast']['ebitda'] = leaf([10, 11, 12])
    report = validate_case(case)
    assert any('cannot both be set' in error for error in report['errors'])


def test_schema_names_the_case_fields():
    assert CASE_JSON_SCHEMA['properties']['ticker']['type'] == 'string'
    assert 'leaf' in CASE_JSON_SCHEMA['$defs']
    tool_schema = case_tool_schema()
    assert 'ticker' in tool_schema['properties']['case']['properties']
    assert 'leaf' in tool_schema['$defs']


def _deal(year):
    return {
        'year': leaf(year),
        'deal_value': leaf(20),
        'multiple': leaf(8),
        'leverage': leaf(0),
        'next_growth': leaf(0.05),
        'capex_frac': leaf(0.1),
        'pay_from_cash': leaf(False),
    }


def test_total_ebitda_plus_acquisitions_is_double_counting():
    case = minimal_case()
    case['forecast']['ebitda_basis'] = leaf('total')
    case['forecast']['acquisition_disclosure'] = {
        'status': leaf('future_deals'),
        'deal_spend': leaf([0, 20]),
    }
    case['acquisitions'] = [_deal(1)]
    report = validate_case(case)
    assert any('counted twice' in error for error in report['errors'])


def test_future_deals_without_an_acquisition_is_rejected():
    case = minimal_case()
    case['forecast']['acquisition_disclosure'] = {
        'status': leaf('future_deals'),
        'deal_spend': leaf([0, 20]),
    }
    report = validate_case(case)
    assert any('no acquisitions' in error for error in report['errors'])


def test_none_disclosure_with_an_acquisition_is_rejected():
    case = minimal_case()
    case['acquisitions'] = [_deal(1)]
    report = validate_case(case)
    assert any('disclosure is none' in error for error in report['errors'])


def test_a_deal_in_the_last_forecast_year_is_rejected():
    case = minimal_case()
    case['forecast']['acquisition_disclosure'] = {
        'status': leaf('future_deals'),
        'deal_spend': leaf([0, 0, 20]),
    }
    case['acquisitions'] = [_deal(2)]
    report = validate_case(case)
    assert any('last forecast year' in error for error in report['errors'])
    assert not any('outside the forecast horizon' in error for error in report['errors'])


def test_fast_ebitda_growth_without_acquisitions_warns():
    case = minimal_case()
    case['forecast']['ebitda_growth'] = leaf([0.25, 0.20])
    report = validate_case(case)
    assert report['errors'] == []
    assert any('no acquisitions' in warning for warning in report['warnings'])


def test_acquisition_wording_without_acquisitions_warns():
    case = minimal_case()
    case['forecast']['ebitda_growth'] = leaf(
        [0.05], evidence='includes acquired EBITDA from the deal program',
    )
    report = validate_case(case)
    assert report['errors'] == []
    assert any('MnA stays zero' in warning for warning in report['warnings'])


def test_organic_growth_with_a_matching_deal_is_clean():
    case = minimal_case()
    case['forecast']['acquisition_disclosure'] = {
        'status': leaf('future_deals'),
        'deal_spend': leaf([0, 20]),
    }
    case['acquisitions'] = [_deal(1)]
    report = validate_case(case)
    assert report['errors'] == []
    assert report['missing'] == []
    assert report['warnings'] == []


def test_catalog_and_prompt_tell_the_bot_what_to_supply():
    catalog = describe_inputs()
    paths = [field['path'] for field in catalog['fields']]
    assert 'baseline.ebitda' in paths
    assert 'distribution' in paths
    assert 'article.price_target' in paths
    assert 'forecast.ebitda_basis' in paths
    assert 'forecast.acquisition_disclosure.status' in paths
    assert 'article.ebitda_total' in paths
    assert 'millions of the reporting currency' in catalog['units']['money']
    assert 'before stock-based compensation' in catalog['ebitda_definition']
    assert catalog['baseline_sources']['priority'] == ['prompt', 'article', 'attachment', '10k', 'yahoo']
    assert 'describe_inputs' in VALUE_FROM_ARTICLE
    assert 'build_baseline' in VALUE_FROM_ARTICLE
    assert 'update_case' in VALUE_FROM_ARTICLE
    assert 'trailing twelve months' in VALUE_FROM_ARTICLE
    assert 'TSX' in VALUE_FROM_ARTICLE
    assert '0.055' in catalog['baseline_sources']['defaults']
    assert 'validate_case' in VALUE_FROM_ARTICLE
    assert 'run_case' in VALUE_FROM_ARTICLE
    assert 'price target' in VALUE_FROM_ARTICLE.lower()
    assert 'ebitda_basis' in VALUE_FROM_ARTICLE
    assert 'acquisition_disclosure' in VALUE_FROM_ARTICLE
    assert 'MnA' in VALUE_FROM_ARTICLE
    assert any('MnA' in item for item in catalog['do_not'])
    assert 'leave forecast.capex and forecast.sbc unset' in VALUE_FROM_ARTICLE
    assert 'forecast_capex' in VALUE_FROM_ARTICLE
    assert 'forecast_sbc' in VALUE_FROM_ARTICLE
    assert any('forecast_capex' in item and 'forecast_sbc' in item for item in catalog['do_not'])
    assert 'chart' in VALUE_FROM_ARTICLE.lower()
    assert 'OCR' in VALUE_FROM_ARTICLE
    assert 'read from axis' in VALUE_FROM_ARTICLE
    assert 'presentation URL' in VALUE_FROM_ARTICLE
    assert 'read from axis' in catalog['baseline_sources']['attachment']
    assert 'read_pdf' in VALUE_FROM_ARTICLE
    assert 'unread_charts' in VALUE_FROM_ARTICLE


def test_package_import_does_not_pull_in_the_agent():
    import finagle
    text = open(finagle.__file__, encoding='utf-8').read()
    assert 'agent' not in text
