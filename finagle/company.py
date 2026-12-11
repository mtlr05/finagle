import pandas as pd
import xlrd
from string import ascii_letters
import datetime
import numpy as np
from scipy import interpolate
import logging
from openpyxl import load_workbook
from openpyxl.utils.dataframe import dataframe_to_rows
import os
import copy

pd.set_option('mode.chained_assignment', None)


class _ReopenFileHandler(logging.Handler):
    '''Append log records without holding the file open.

    Tests delete ``{ticker}.log`` after ``value()``. A normal FileHandler
    keeps the file locked on Windows, so each record reopens the file.
    '''

    def __init__(self, filename):
        super().__init__()
        self.filename = filename
        with open(filename, 'w', encoding='utf-8'):
            pass

    def emit(self, record):
        try:
            msg = self.format(record)
            with open(self.filename, 'a', encoding='utf-8') as handle:
                handle.write(msg + '\n')
        except Exception:
            self.handleError(record)


class company:
    '''A class to model the financials of a publicly traded company.

    It has a number of method types which should be run in order:
    __init__(), will load the data into the appropriate attributes and
    fcf_from_X(), there are several of these methods. They are all meant to be
    used for calculating fcf
    fcf_to_X(), these are methods which are used to model how the FCF is to be
    used: paying down debt, buying back shares value(), this method is use for
    calculating a DCF from the cashflows, This shold be run only once other
    methods described have been run display_fin(), this method is used to
    process the financials. It should be used once all modelling is completed
    
    the financials dictonary should have the following keys:
    date = date of the last reporting quarter, list size 1
    ebitda = earnings before, interest, tax, depreciation or amortization, list size 1 or years
    capex = capital expenditure, list size 1 or years
    dwc = change in non-cash working capital. forecast_dwc keeps an explicit
    prefix and then holds working capital at its share of revenue. Otherwise
    a list covering every year.
    tax = ttm reported taxes, list size 1
    da = ttm depreciation and amortization, list size 1
    debt = short and long term debt, list of size years
    cash = excess cash, short term investments on balancesheet not used for working capital, list size 1
    nol = net operating loss, i.e. tax losses subtracted from ebit for the purpose of calculating taxes, list size 1
    noa = other non-operating assets, examples: land, properties, other even business's not included in the cashflows, list size 1.

    Args:
        financials (dict): python dictionary of financial input data.
        Each value can be a single value or a list. First value in the 0 index
        location shoulds be the value which corresponds to the trailing twelve
        months (ttm) actual keys required by the object will depend on which
        subsequent methods are used. See methods doc string for specific
        guidance.
        ticker (str): ticker symbol of the company
        re (float): cost of equity
        rd (float): cost of debt
        t (float): marginal tax rate
        te (float): effective tax rate for year 1
        shares (int): shares outstanding. Should include all classes if
        multiple classes exist
        price (float): current share price
        gt (float): terminal growth, required for model closure
        roict (float): terminal return on invested capital, used for
        calculating depreciation and, with forecast_capex, terminal capex.
        The reinvestment rate is (gt - lam * inflation) / (roict - lam * inflation).
        lam of 0 is gt/roict. lam of 1 is the Bradley-Jarrell rate.
        forecast_capex method 1 sets terminal depreciation to
        capex * (1 - (1 + gt)**-N) / (N * gt), method 2 to the last
        depreciation-to-revenue ratio, and method 3 holds capex at the last
        capex-to-EBITDA ratio.
        year (int): final forecast year. The terminal year, also called the perpetuity year, is the following year and is not stored.
        fcfe (list,None): free cash flow to equity
        fcff (list,None): free cash flow to firm
        roict (float): return on invested capital in the terminal year, 15%
        default, mostly creates impact via taxes (by calculating depreciation)
        since gt and capex are explicitly specified
        dividend (float,list)): current dividend policy

    Attributes:
        logfile (str): name of logfile
        ticker (str): ticker symbol of the company
        gt (float): terminal growth, required for model closure
        re (float): cost of equity
        rd (float): cost of debt
        t (float): marginal tax rate
        te (float): effective tax rate for year 1
        roict (float): terminal return on invested capital, used for
        calculating depreciation
        shares (int): shares outstanding. Should include all classes if
        multiple classes exist
        price (float): current share price
        year (int): final forecast year. The terminal year, also called the perpetuity year, is the following year and is not stored.
        years (list): list of years, starting at 0 (current year)
        now (date): todays date
        buybacks (bool):
        dividend (list): current dividend policy
    '''

    def __init__(self, financials=None, ticker=None, re=None, rd=None, t=None, te=None,
                 shares=1, price=0, gt=0, fcfe=None, fcff=None, fcf=None,
                 roict=0.15, year=6, dividend=0):

        # setup logging on this company only; do not configure the root logger
        self.logfile = ticker + '.log'
        self.log = logging.getLogger(f'finagle.{ticker}')
        self.log.setLevel(logging.INFO)
        self.log.propagate = False
        self.log.handlers.clear()
        file_handler = _ReopenFileHandler(self.logfile)
        file_handler.setFormatter(logging.Formatter(
            '%(asctime)s %(levelname)s:%(message)s'))
        self.log.addHandler(file_handler)
        self.log.info(ticker)

        self._forecasts = {}
        self._reset_actions()
        self.data_for_earnings = False
        self.data_for_ebitda = False

        # read in various attributes
        self.ticker = ticker
        self.gt = gt
        self.re = re
        self.rd = rd
        self.t = t
        self.te = te
        self.roict = roict
        # lam, inflation. lam of 0 leaves the reinvestment rate at gt/roict.
        self._reinvest = (0.0, 0.02)
        # 'growth' when forecast_capex method 1 set terminal depreciation
        self._da_bridge = None
        self.shares = shares
        self.price = price
        self.year = year
        self.years = list(range(year+1))
        self.now = datetime.date.today()
        self.buybacks = False

        if isinstance(dividend, list):
            self.dividend = dividend
        elif isinstance(dividend, float):
            self.dividend = [dividend]
        elif isinstance(dividend, int):
            self.dividend = [dividend]

        # create financial dataframe
        if financials is None:
            pass
        else:
            self.load_financials(financials=financials)

            # initialize the FCF columns, if you want to do a DCF directly
            # without calculating from financials, this requires a financial
            # dict with a date for the ttm year
            self.fin['fcfe'] = fcfe
            self.fin['fcff'] = fcff
            self.fin['fcf'] = fcf
            # buybacks will always be 0 here, initially ignore dividend policy
            # and distribute all cash
            self.fin['dividend'] = (
                self.fin['fcfe']-self.fin['buybacks'])/self.fin['shares']
            self._capture_base()

    def _reset_actions(self):
        '''Drop recorded capital actions. Load starts a new case.'''
        self._deals = []
        self._disposals = []
        self._debt = None
        self._distribution = None
        self._earnings = None
        self._deal_ebitdas = []
        self.buyback_schedule = None

    def _capture_base(self):
        '''Snapshot inputs after load, before calculated columns are written.'''
        self._base_fin = self.fin.copy(deep=True)
        self._base_cash0 = getattr(self, 'cash0', None)

    def _ebitda_series(self, financials):
        '''EBITDA used by later forecasts.

        A forecast stored on the instance wins over the caller's dict, which
        still holds the pre-forecast list.
        '''
        if 'ebitda' in self._forecasts:
            return self._forecasts['ebitda']
        return financials['ebitda']

    def _build_statements(self):
        '''Replay stored actions onto the loaded inputs.

        This is the only writer of calculated columns. Order is fixed:
        free cash flow, deals, disposals, debt target, then one distribution.
        '''
        if not hasattr(self, '_base_fin'):
            self.log.error('load financials before building statements')
            return

        self.fin = self._base_fin.copy(deep=True)
        if self._base_cash0 is not None:
            self.cash0 = self._base_cash0
        self.buybacks = False
        self._deal_ebitdas = []

        if self.data_for_ebitda:
            self._calc_fcf_from_ebitda()
            for deal in self._deals:
                self._deal_ebitdas.append(self._calc_fcf_to_acquire(**deal))
            for disposal in self._disposals:
                self._calc_noa_to_dispose(**disposal)
            if self._debt is not None:
                self._calc_fcf_to_debt(**self._debt)
            if self._distribution is not None:
                kind, kwargs = self._distribution
                if kind == 'buyback':
                    self._calc_fcf_to_buyback(**kwargs)
                elif kind == 'allocate':
                    self._calc_fcf_to_allocate(**kwargs)
                elif kind == 'bs':
                    self._calc_fcf_to_bs()
        elif self._earnings is not None:
            self._calc_fcf_from_earnings(**self._earnings)

    def __stream(self, sf, st):
        '''create a periodic stream of values based of yearly forecasts and
        terminal values

        Args:
            sf: forecasted stream values
            st: stream value in terminal year

        Returns:
            values:
        '''

        if np.isnan(st) is True:
            self.log.error('Terminal value is a NaN, cannot create forecast')

        if isinstance(sf, list):
            length = np.count_nonzero(~np.isnan(sf))
        elif isinstance(sf, float):
            length = 1
            sf = [sf]
        else:
            length = np.count_nonzero(~np.isnan(sf))
            sf = list(sf.iloc[0:length])

        x = list(range(length))
        x.append(self.year)
        s = sf+[st]
        f = interpolate.interp1d(x, s)
        values = f(self.years)
        return values

    def __datacheck(self):
        '''check for all required columns, check sufficient number of years,
        create flags for which fcf_from_x functions may be used
        '''

        self.data_for_earnings = False
        self.data_for_ebitda = False

        if 'ebitda' in self.fin.columns:
            if self.year < len(self.fin.ebitda)-1:
                self.year = len(self.fin.ebitda)-1
                self.years = list(range(self.year+1))
                self.log.warning("Warning: length of EBITDA forecast appear larger then the 'year' parameter used at initialization")

            required = ['revenue', 'tax', 'interest', 'capex', 'noa', 'nol',
                        'ebitda', 'dwc', 'debt', 'cash', 'da', 'sbc']
            missing = [col for col in required if col not in self.fin.columns]
            forecast_cols = ['ebitda', 'capex', 'dwc', 'debt', 'sbc']
            gaps = []
            for col in forecast_cols:
                if col not in self.fin.columns:
                    continue
                mask = self.fin[col].isna()
                if mask.any():
                    positions = [int(i) for i in np.flatnonzero(mask.to_numpy())]
                    gaps.append(f'{col} NaN at year index {positions}')
            if missing or gaps:
                parts = []
                if missing:
                    parts.append('missing columns: ' + ', '.join(missing))
                if gaps:
                    parts.append('incomplete forecasts: ' + '; '.join(gaps))
                raise ValueError(
                    'EBITDA inputs are incomplete (' + '; '.join(parts) + ')')

            self.data_for_ebitda = True

        if 'e' in self.fin.columns:
            self.data_for_earnings = True

        if self.data_for_ebitda is True:
            self.log.info('datacheck complete: financial dataset appears complete for fcf_from_ebitda')

        if self.data_for_earnings is True:
            self.log.info('datacheck complete: financial dataset appears complete for fcf_from_earnings')

    def __pv(self, cfs, g, r, cft=None):
        '''calculate the present value of future cash flows. To be even more
        clear, any flows from the current year are not included in the present
        value calculation - only future years. The last cf in cfs is the final
        forecast year. cft is the cash flow in the terminal year.

        Args:
            cfs: array of cash flows
            g:
            r:
            cft: termal cash flow

        Returns:
            value:
        '''
        if isinstance(r, float):
            r = [r for cf in cfs]
        else:
            r = list(r)

        if cft is None:
            value = [cfs.iloc[-1]*(1+g)/(r[-1]-g)]
        else:
            value = [cft/(r[-1]-g)]
        r = r[::-1]
        for i, cf in enumerate(cfs[:0:-1], 1):
            value.insert(0, (cf+value[0])/(1+r[i]))
        return value

    def __wacc(self):
        '''return weighted average cost of capital

        Returns:
            self.fin['wacc']:
        '''
        self.fin['EV'] = self.fin.debt + self.fin.equity
        self.fin['wacc'] = (self.fin.debt*self.rd*(1-self.t) +
                            self.fin.equity*self.re)/self.fin.EV
        return self.fin['wacc']

    def __iset(self, column, indexer, value):
        '''Assign one column by row position in a single step.

        self.fin is indexed by date, so positions are resolved to those labels.
        A Series is written in position order rather than aligned on its index.
        '''
        if isinstance(value, pd.Series):
            value = value.to_numpy()
        incoming = np.asarray(value)
        if not np.can_cast(incoming.dtype, self.fin[column].dtype, casting='safe'):
            self.fin[column] = self.fin[column].astype(incoming.dtype)
        self.fin.loc[self.fin.index[indexer], column] = value

    def _as_revenue(self, value):
        '''Return a supplied revenue, or None when the year was not given.'''
        if isinstance(value, (bool, np.bool_)):
            return None
        if isinstance(value, (int, float, np.integer, np.floating)):
            number = float(value)
            if np.isnan(number):
                return None
            return number
        return None

    def _revenue_inputs(self, financials, n):
        '''Revenue from the caller's dict, with missing years left as NaN.

        A bare number is year 0. None and NaN are missing. Zero is an input.
        '''
        given = [np.nan] * n
        if not isinstance(financials, dict) or 'revenue' not in financials:
            return given
        raw = financials['revenue']
        if isinstance(raw, (str, bytes)):
            return given
        number = self._as_revenue(raw)
        if number is not None:
            if n:
                given[0] = number
            return given
        try:
            values = list(raw)
        except TypeError:
            return given
        for i, value in enumerate(values):
            if i >= n:
                break
            number = self._as_revenue(value)
            if number is not None:
                given[i] = number
        return given

    def _fill_margin_revenue(self, revenue, ebitda, financials, length):
        '''Keep supplied revenue and fill the open years linearly in EBITDA.

        Indices after ``length`` are already calculated. Supplied values
        replace NaN on the earlier years. Years strictly between the last
        supplied revenue and the first calculated revenue then move in
        proportion to EBITDA. The caller's dict is not modified.
        '''
        n = len(revenue)
        given = self._revenue_inputs(financials, n)
        last_uncalculated = min(length, n - 1)
        for i in range(last_uncalculated + 1):
            if not np.isnan(given[i]):
                revenue[i] = given[i]

        first = length + 1
        if first >= n:
            return revenue

        supplied = [i for i in range(first) if not np.isnan(given[i])]
        if not supplied:
            return revenue

        last = supplied[-1]
        filled = self._proportional_bridge(
            revenue[last], revenue[first], ebitda, last, first)
        if filled is None:
            self.log.error(
                'EBITDA does not change between the last supplied revenue '
                'and the first calculated revenue; cannot interpolate')
            return revenue

        for index, value in zip(range(last + 1, first), filled):
            revenue[index] = value
        return revenue

    def _proportional_bridge(self, start_value, end_value, driver, start, end):
        '''Open values between ``start`` and ``end``, moving with ``driver``.

        The endpoints are not included. Returns None when ``driver`` does not
        change, so the caller can log and choose a fallback.
        '''
        span = driver[end] - driver[start]
        if span == 0:
            return None
        return [
            start_value + (end_value - start_value) * (
                driver[i] - driver[start]) / span
            for i in range(start + 1, end)
        ]

    def _prefixed_series(self, raw):
        '''Return ``(values, length)`` using the forecast prefix rule.

        ``length`` counts non-NaN entries. A list keeps every item, including
        a trailing gap. A bare number is one year.
        '''
        if isinstance(raw, list):
            length = int(np.count_nonzero(~np.isnan(np.asarray(raw, dtype=float))))
            return list(raw), length
        if isinstance(raw, bool):
            return [], 0
        if isinstance(raw, (int, np.integer)):
            return [raw], 1
        if isinstance(raw, (float, np.floating)):
            if np.isnan(raw):
                return [np.nan], 0
            return [raw], 1
        if raw is None:
            return [], 0
        try:
            if hasattr(raw, 'iloc'):
                length = int(np.count_nonzero(~np.isnan(raw)))
                return list(raw.iloc[0:length]), length
            values = list(raw)
        except TypeError:
            return [], 0
        length = int(np.count_nonzero(~np.isnan(np.asarray(values, dtype=float))))
        return values, length

    def _lookup_series(self, financials, key):
        '''A stored forecast wins over the caller's dict.'''
        if key in self._forecasts:
            return list(self._forecasts[key])
        if not isinstance(financials, dict) or key not in financials:
            return None
        values, _length = self._prefixed_series(financials[key])
        if isinstance(financials[key], list):
            return list(financials[key])
        return values

    def _finite_nonzero(self, series, index):
        if series is None or index < 0 or index >= len(series):
            return False
        try:
            number = float(series[index])
        except (TypeError, ValueError):
            return False
        return bool(np.isfinite(number) and number != 0.0)

    def _depreciation_anchor(self, financials):
        '''Last supplied depreciation index, or None when it is not a prefix.'''
        if not isinstance(financials, dict):
            return None, None
        values, length = self._prefixed_series(financials.get('da'))
        if length <= 0 or length - 1 >= len(values):
            return None, None
        anchor = values[length - 1]
        try:
            anchor = float(anchor)
        except (TypeError, ValueError):
            return None, None
        if not np.isfinite(anchor):
            return None, None
        return length - 1, anchor

    def _revenue_anchor_usable(self, financials):
        '''True when revenue can scale depreciation to the terminal year.'''
        index, _anchor = self._depreciation_anchor(financials)
        if index is None:
            return False
        revenue = self._lookup_series(financials, 'revenue')
        return (
            self._finite_nonzero(revenue, index)
            and self._finite_nonzero(revenue, self.year)
        )

    def forecast_ebitda(self, ebitda_ttm, gf, financials=None,me=None,mc=None,gsnext=None):
        '''creates an ebitda forecast and stores it on the instance

        Args:
            ebitda_ttm: last year ebitda
            gf: ebitda growth rates
            financials:
            mc: ebitda contribution margin of the final year of forecast
            me: ebitda margin of the final year of forecast
            gsnext: sales growth forecast of the year following the last EBITDA growth rates forecast

        When me, mc, and gsnext are set, revenue after the explicit growth
        rates follows the margin path. Revenue supplied in financials is kept
        on the earlier years, including zero. Open years between the last
        supplied revenue and the first calculated revenue are linear in
        EBITDA. Otherwise revenue is filled with 0. The caller's dict is not
        modified.

        Return:
            ebitda:

        '''
        g = self.__stream(gf, self.gt)            
        ebitda = [ebitda_ttm]
        revenue = [np.nan]
        margin_length = None
        
        if mc and me and gsnext is not None:

            if isinstance(gf, list):
                length = np.count_nonzero(~np.isnan(gf))
            elif isinstance(gf, float):
                length = 1
                gf = [gf] 
            margin_length = length

            gfs = [0 for x in range(length)]
            gfs.append(gsnext)
            gs = self.__stream(gfs,self.gt)            

            for i in range(self.year):
                if i < length: 
                    revenue.append(np.nan)
                    ebitda.append(ebitda[i]*(1+g[i]))
                else:
                    #print(me)
                    #print(ebitda[i]*mc/me*(gs[i])) #incremental ebitda
                    revenue.append(ebitda[i]/me*(1+gs[i])) #sales in the following year
                    ebitda.append(ebitda[i]*(1+mc/me*(gs[i])))
                    me=ebitda[i+1]/(ebitda[i]/me*(1+gs[i]))
        
        else:
            for i in range(self.year):
                revenue.append(0)
                ebitda.append(ebitda[i]*(1+g[i]))

        if margin_length is not None and financials is not None:
            revenue = self._fill_margin_revenue(
                revenue, ebitda, financials, margin_length)

        if financials is not None:
            # keep the caller's dict unchanged; load_financials overlays these
            self._forecasts['ebitda'] = list(ebitda)
            self._forecasts['revenue'] = list(revenue)

        return ebitda

    def _reinvestment_ratio(self):
        '''After-tax net investment as a fraction of after-tax operating profit.

        ``b = (gt - lam * inflation) / (roict - lam * inflation)`` and
        ``C = b * (1 - t)``. ``lam`` of 0 is ``gt / roict``. ``lam`` of 1 is
        the Bradley-Jarrell rate. Returns None when the denominator is not
        positive, after logging an error.
        '''
        lam, inflation = getattr(self, '_reinvest', (0.0, 0.02))
        offset = lam * inflation
        denom = self.roict - offset
        if denom is None or not np.isfinite(denom) or denom <= 0:
            self.log.error(
                'roict minus the inflation offset is not positive; '
                'cannot calculate the reinvestment rate')
            return None
        if self.gt < offset:
            self.log.warning(
                'terminal growth is below the inflation offset, '
                'so net investment is negative')
        return (self.gt - offset) / denom * (1 - self.t)

    def forecast_capex(self, capex_f, financials, method=None, lam=0, inflation=0.02, N=15):
        '''creates a capital expenditures (capex) forecast and stores it on
        the instance.

        A list that already covers every year is left as given. Otherwise
        ``method`` 1, the default, is capex convergence. Terminal depreciation
        is ``f * capex_t`` with ``f = (1 - (1 + gt)**-N) / (N * gt)``, and 1 when
        ``gt`` is 0: straight-line lives of ``N`` years on capex that grew at
        ``gt``. With the ROIC identity this gives
        ``capex_t = (C * E - dwc_t) / (1 - f * (1 - C))``, where ``E`` is terminal
        EBITDA minus SBC. Capex and depreciation are bridged with log growth
        that fades linearly to ``gt``. Method 1 needs ``C`` above 0. An explicit
        ``method=1`` logs an error otherwise; the default falls back to method
        2, or to method 3 when revenue cannot anchor depreciation.

        ``method`` 2 sets terminal depreciation from the last
        depreciation-to-revenue ratio and solves terminal capex from the ROIC
        identity. Open capex years use the same log-growth fade as method 1.
        Depreciation stays on the revenue bridge. A capex endpoint that is not
        positive falls back to revenue, then to a straight line. It needs
        revenue that is non-zero at the last supplied depreciation year and at
        the terminal year. ``method`` 3 holds the last capex-to-EBITDA ratio.
        The caller's dictionary is not modified.

        The identity uses ``b = (gt - lam * inflation) / (roict - lam * inflation)``
        and ``C = b * (1 - t)``. ``lam`` of 0, the default, is ``gt / roict`` and
        ignores inflation. ``lam`` of 1 is the Bradley-Jarrell rate.
        ``inflation`` defaults to 0.02. The same pair is stored for the
        terminal depreciation plug.

        Args:
            capex_f:
            financials:
            method: 1, 2, 3, or None for method 1 with the fallback above
            lam: inflation pass-through, from 0 to 1
            inflation: expected inflation, as a decimal
            N: straight-line asset life in years for method 1

        Returns:
            capex:
        '''
        try:
            lam = float(lam)
            inflation = float(inflation)
        except (TypeError, ValueError):
            self.log.error('forecast_capex lam and inflation must be numbers')
            return None
        if not np.isfinite(lam) or not np.isfinite(inflation) or lam < 0 or lam > 1:
            self.log.error(
                'forecast_capex lam must be from 0 to 1 and inflation must be a finite number')
            return None
        try:
            N = float(N)
        except (TypeError, ValueError):
            self.log.error('forecast_capex N must be a number')
            return None
        if not np.isfinite(N) or N < 1:
            self.log.error('forecast_capex N must be a finite number of at least 1')
            return None
        self._reinvest = (lam, inflation)
        self._da_bridge = None
        if self.gt == 0 and lam > 0:
            self.log.warning(
                'gt is 0 with lam %g, so the reinvestment ratio is negative '
                '(net investment below zero); check gt and lam' % lam)

        _values, length = self._prefixed_series(capex_f)
        if length <= 0:
            self.log.error('capex forecast is empty')
            return None
        if length >= self.year + 1:
            return self._forecast_capex_at_ebitda_ratio(capex_f, financials)

        explicit = method is not None
        if method is None:
            method = 1
        else:
            try:
                method = int(method)
            except (TypeError, ValueError):
                self.log.error('forecast_capex method must be 1, 2, or 3')
                return None

        if method == 1:
            return self._forecast_capex_convergence(
                capex_f, financials, N=N, explicit=explicit)
        if method == 2:
            if not self._revenue_anchor_usable(financials):
                self.log.error(
                    'forecast_capex method 2 needs revenue that is non-zero '
                    'at the last supplied depreciation year and at the terminal year')
                return None
            return self._forecast_capex_from_revenue(
                capex_f, financials, lam=lam, inflation=inflation)
        if method == 3:
            return self._forecast_capex_at_ebitda_ratio(capex_f, financials)
        self.log.error('forecast_capex method must be 1, 2, or 3')
        return None

    def _convergence_ratio(self, g, N):
        '''Depreciation over capex for straight-line lives of N years and capex growing at g.'''
        if abs(g) < 1e-12:
            return 1.0
        return (1 - (1 + g) ** (-N)) / (N * g)

    def _growth_fade_bridge(self, start_value, end_value, start, end):
        '''Open values between ``start`` and ``end`` whose log growth fades linearly to gt.

        With ``n = end - start``, the log growth into year ``i + 1`` is
        ``ln(1 + gt) + a * (end - i) / n``, and ``a`` is set so the path
        reaches ``end_value``. The endpoints are not included. Returns None
        when either endpoint is not positive, so the caller can choose a
        fallback.
        '''
        n = end - start
        try:
            start_value = float(start_value)
            end_value = float(end_value)
        except (TypeError, ValueError):
            return None
        if (n < 1 or not np.isfinite(start_value) or not np.isfinite(end_value)
                or start_value <= 0 or end_value <= 0 or self.gt <= -1):
            return None
        base = np.log1p(self.gt)
        a = (np.log(end_value / start_value) - n * base) / ((n + 1) / 2.0)
        level = np.log(start_value)
        out = []
        for i in range(start, end - 1):
            level += base + a * (end - i) / n
            out.append(float(np.exp(level)))
        return out

    def _forecast_capex_convergence(self, capex_f, financials, N=15, explicit=True):
        '''Terminal capex and depreciation from the ROIC identity and the convergence ratio.

        ``explicit`` is False when ``forecast_capex`` chose method 1 by
        default, which lets a reinvestment ratio at or below 0 fall back to
        method 2 or 3 instead of failing.
        '''
        values, length = self._prefixed_series(capex_f)
        capex = list(values[:length])
        ebitda = list(self._ebitda_series(financials))
        if len(ebitda) <= self.year:
            self.log.error('forecast_capex method 1 needs EBITDA through the terminal year')
            return None
        sbc_t = self._terminal_sbc(financials, ebitda)
        dwc = self._lookup_series(financials, 'dwc')
        if sbc_t is None or dwc is None or len(dwc) <= self.year:
            self.log.error(
                'forecast_capex method 1 needs terminal stock-based compensation and working capital')
            return None

        C = self._reinvestment_ratio()
        if C is None:
            return None
        if C <= 0:
            lam, inflation = self._reinvest
            message = (
                'forecast_capex method 1 needs a positive reinvestment ratio; gt (%g) is at or '
                'below lam * inflation (%g). Use method=2 to anchor depreciation to revenue.'
                % (self.gt, lam * inflation))
            if explicit:
                self.log.error(message)
                return None
            if self._revenue_anchor_usable(financials):
                self.log.warning(message + ' Falling back to method 2.')
                return self._forecast_capex_from_revenue(
                    capex_f, financials, lam=lam, inflation=inflation)
            self.log.warning(
                message + ' Falling back to method 3 because revenue cannot anchor depreciation.')
            return self._forecast_capex_at_ebitda_ratio(capex_f, financials)
        if C >= 1:
            self.log.warning(
                'terminal reinvestment ratio is at least 1, so the depreciation plug is unstable; check roict and growth')

        f = self._convergence_ratio(self.gt, N)
        denom = 1 - f * (1 - C)
        if not np.isfinite(denom) or abs(denom) < 1e-12:
            self.log.error(
                'forecast_capex method 1 denominator 1 - f * (1 - C) is zero; check N, gt, and roict')
            return None
        ebitda_ex_sbc = float(ebitda[self.year]) - sbc_t
        capex_t = (C * ebitda_ex_sbc - float(dwc[self.year])) / denom
        da_t = f * capex_t
        if capex_t <= 0:
            self.log.warning(
                'negative capex in terminal year, check working capital, roict, and growth assumptions')
        if da_t >= ebitda_ex_sbc:
            self.log.warning(
                'terminal depreciation is at or above EBITDA minus SBC, so terminal EBIT is not positive; '
                'check N, roict, and growth assumptions')

        k = length - 1
        filled = self._growth_fade_bridge(capex[k], capex_t, k, self.year)
        if filled is None:
            self.log.warning(
                'capex growth bridge needs positive capex at both ends; bridging with revenue')
            revenue = self._lookup_series(financials, 'revenue')
            if self._finite_nonzero(revenue, k) and self._finite_nonzero(revenue, self.year):
                filled = self._proportional_bridge(
                    float(capex[k]), capex_t, [float(x) for x in revenue], k, self.year)
            if filled is None:
                self.log.warning('capex bridge falls back to a straight time line')
                step = self.year - k
                filled = [
                    float(capex[k]) + (capex_t - float(capex[k])) * (i - k) / step
                    for i in range(k + 1, self.year)
                ]
        capex.extend(filled)
        capex.append(capex_t)

        self._da_bridge = 'growth'
        if financials is not None:
            self._forecasts['capex'] = list(capex)
        return capex

    def _forecast_capex_at_ebitda_ratio(self, capex_f, financials):
        if isinstance(capex_f, list):
            length = np.count_nonzero(~np.isnan(capex_f))
            capex = list(capex_f)
        elif isinstance(capex_f, float):
            length = 1
            capex = [capex_f]
        elif isinstance(capex_f, int):
            length = 1
            capex = [capex_f]
        else:
            length = np.count_nonzero(~np.isnan(capex_f))
            capex = list(capex_f.iloc[0:length])

        ebitda = self._ebitda_series(financials)
        # start scaling with ebitda where the forecast ends
        for i in range(length, self.year+1):
            capex.append(capex[length-1]/ebitda[length-1]*ebitda[i])

        if financials is not None:
            self._forecasts['capex'] = list(capex)

        return capex

    def _forecast_capex_from_revenue(self, capex_f, financials, lam=0, inflation=0.02):
        '''Terminal capex from the depreciation-to-revenue ratio and the ROIC identity.

        Open capex years use the log-growth fade. Depreciation stays on the
        revenue bridge. ``lam`` and ``inflation`` are stored for the
        depreciation plug. ``lam`` of 0 keeps ``gt / roict``. ``lam`` of 1 is
        the Bradley-Jarrell rate.
        '''
        try:
            lam = float(lam)
            inflation = float(inflation)
        except (TypeError, ValueError):
            self.log.error('forecast_capex lam and inflation must be numbers')
            return None
        if not np.isfinite(lam) or not np.isfinite(inflation) or lam < 0 or lam > 1:
            self.log.error(
                'forecast_capex lam must be from 0 to 1 and inflation must be a finite number')
            return None
        self._reinvest = (lam, inflation)

        values, length = self._prefixed_series(capex_f)
        capex = list(values[:length])
        ebitda = list(self._ebitda_series(financials))
        revenue = self._lookup_series(financials, 'revenue')
        if len(ebitda) <= self.year or revenue is None or len(revenue) <= self.year:
            self.log.error(
                'forecast_capex method 2 needs EBITDA and revenue through the terminal year')
            return None
        if not self.roict:
            self.log.error('roict is zero; cannot calculate terminal capex')
            return None

        index, anchor = self._depreciation_anchor(financials)
        da_t = anchor / float(revenue[index]) * float(revenue[self.year])
        sbc_t = self._terminal_sbc(financials, ebitda)
        dwc = self._lookup_series(financials, 'dwc')
        if sbc_t is None or dwc is None or len(dwc) <= self.year:
            self.log.error(
                'forecast_capex method 2 needs terminal stock-based compensation and working capital')
            return None

        C = self._reinvestment_ratio()
        if C is None:
            return None
        if C >= 1:
            self.log.warning(
                'terminal reinvestment ratio is at least 1, so the depreciation plug is unstable; check roict and growth')
        ebitda_ex_sbc = float(ebitda[self.year]) - sbc_t
        capex_t = da_t * (1 - C) - float(dwc[self.year]) + C * ebitda_ex_sbc
        if capex_t < 0:
            self.log.warning(
                'negative capex in terminal year, check depreciation, revenue, and growth assumptions')

        k = length - 1
        filled = self._growth_fade_bridge(capex[k], capex_t, k, self.year)
        if filled is None:
            self.log.warning(
                'capex growth bridge needs positive capex at both ends; bridging with revenue')
            if self._finite_nonzero(revenue, k) and self._finite_nonzero(revenue, self.year):
                filled = self._proportional_bridge(
                    float(capex[k]), capex_t, [float(x) for x in revenue], k, self.year)
            if filled is None:
                self.log.warning('capex bridge falls back to a straight time line')
                step = self.year - k
                filled = [
                    float(capex[k]) + (capex_t - float(capex[k])) * (i - k) / step
                    for i in range(k + 1, self.year)
                ]
        capex.extend(filled)
        capex.append(capex_t)

        if financials is not None:
            self._forecasts['capex'] = list(capex)
        return capex

    def _terminal_sbc(self, financials, ebitda):
        '''Terminal stock-based compensation used by the capex identity.

        A stored ``forecast_sbc`` result wins. A complete series in the dict
        is used as given. Otherwise the last SBC-to-EBITDA ratio is projected,
        which will differ from a later ``forecast_sbc`` call that sets a
        terminal rate.
        '''
        if 'sbc' in self._forecasts:
            stored = list(self._forecasts['sbc'])
            if len(stored) > self.year:
                return float(stored[self.year])
        values, length = self._prefixed_series(
            financials.get('sbc') if isinstance(financials, dict) else None)
        if length <= 0:
            return None
        if length > self.year and len(values) > self.year:
            try:
                number = float(values[self.year])
            except (TypeError, ValueError):
                return None
            if np.isfinite(number):
                return number
        if length - 1 >= len(ebitda) or ebitda[length - 1] == 0:
            return None
        self.log.warning(
            'terminal SBC projected at the last SBC-to-EBITDA ratio because forecast_sbc has not run')
        sbc = [float(values[i]) for i in range(length)]
        rate = sbc[length - 1] / float(ebitda[length - 1])
        rates = []
        for i in range(length):
            if ebitda[i] == 0:
                return None
            rates.append(sbc[i] / float(ebitda[i]))
        streamed = self.__stream(rates, rate)
        for i in range(length, self.year + 1):
            sbc.append(float(streamed[i]) * float(ebitda[i]))
        return float(sbc[self.year])

    def _finite_number(self, value):
        '''A finite number, kept as an int when it is a whole number.'''
        try:
            number = float(value)
        except (TypeError, ValueError):
            return None
        if not np.isfinite(number):
            return None
        if number.is_integer():
            return int(number)
        return number

    def forecast_dwc(self, dwc_f, financials, wc0):
        '''Hold non-cash working capital at its anchor share of revenue.

        ``dwc_f[0]`` is the year-0 change. It stays in the series and is not
        added to the anchor, because ``wc0`` is already the balance at the
        end of year 0. With ``k`` the last explicit index,
        ``WC_k = wc0 + dwc_f[1] + ... + dwc_f[k]``. Each later year is
        ``dwc[i+1] = WC[i] * (revenue[i+1] / revenue[i] - 1)``. When revenue
        is zero or missing, that year's dwc is 0 and WC is held. A list that
        already covers every year is kept as given. The series is stored for
        ``load_financials`` and returned. The caller's dictionary is not
        modified.

        Run this before ``forecast_capex``. Method 1 reads the stored dwc.
        '''
        values, length = self._prefixed_series(dwc_f)
        if length <= 0:
            self.log.error('dwc forecast is empty')
            return None
        anchor = self._finite_number(wc0)
        if anchor is None:
            self.log.error('forecast_dwc wc0 must be a finite number')
            return None
        if 'capex' in self._forecasts:
            self.log.warning(
                'forecast_dwc ran after forecast_capex; rerun forecast_capex '
                'so methods 1 and 2 use this dwc')

        dwc = []
        for item in values[:length]:
            number = self._finite_number(item)
            if number is None:
                self.log.error('dwc forecast must be finite numbers')
                return None
            dwc.append(number)

        if length < self.year + 1:
            wc = anchor + sum(dwc[1:])
            revenue = self._lookup_series(financials, 'revenue')
            warned = False
            for i in range(length - 1, self.year):
                if (
                    not self._finite_nonzero(revenue, i)
                    or not self._finite_nonzero(revenue, i + 1)
                ):
                    dwc.append(0)
                    if not warned:
                        self.log.warning(
                            'revenue is zero or missing, so dwc is 0 after the '
                            'explicit years and working capital is held')
                        warned = True
                    continue
                change = wc * (float(revenue[i + 1]) / float(revenue[i]) - 1.0)
                dwc.append(self._finite_number(change))
                wc += dwc[-1]

        self._forecasts['dwc'] = list(dwc)
        return dwc

    def forecast_sbc(self, sbc_f, financials, sbc_rate_t=None):
        '''creates an stock-based compensation (sbc) forecast and stores it on
        the instance.

        This is done by proving a forecast in the form of a list. The length of
        the forecast can be for all years or just a subset. The balance of the
        years not provided are then forecast using interpolation of the
        terminal fraction (sbc_rate_t) or at a constant rate using the last
        value in sbc_f. The forecast is stored for load_financials and returned
        as a list. The caller's dictionary is not modified.

        Args:
            sbc_f (float or list): current year sbc or forecast of multiple
            years
            sbc_rate_t (float): terminal sbc as a fraction of EBITDA, i.e. a
            number from 0-1, if None, then it scales from the last value in the
            forecast
            financials (dict): financials dictionary

        Returns:
            sbc: a list of the sbc.
        '''
        if isinstance(sbc_f, list):
            length = np.count_nonzero(~np.isnan(sbc_f))
            sbc = list(sbc_f)
        elif isinstance(sbc_f, float):
            length = 1
            sbc = [sbc_f]
        elif isinstance(sbc_f, int):
            length = 1
            sbc = [sbc_f]
        else:
            length = np.count_nonzero(~np.isnan(sbc_f))
            sbc = list(sbc_f.iloc[0:length])

        ebitda = self._ebitda_series(financials)
        if sbc_rate_t is None:
            sbc_rate_t = sbc[length-1]/ebitda[length-1]

        sbc_rate_f = []
        for i in range(length):
            sbc_rate_f.append(sbc[i]/ebitda[i])

        sbc_rate = self.__stream(sbc_rate_f, sbc_rate_t)
        #print(sbc_rate)
        for i in range(length, self.year+1):  
            # start scaling where the forecast ends
            sbc.append(sbc_rate[i]*ebitda[i])

        if financials is not None:
            self._forecasts['sbc'] = list(sbc)

        return sbc

    def load_financials(self, financials):
        '''Copy financials into the model and overlay stored forecasts.

        ``forecast_ebitda``, ``forecast_dwc``, ``forecast_sbc``, and
        ``forecast_capex`` store series on the instance and do not change
        ``self.fin``. This is the only step that copies those series in.
        Call it after the last ``forecast_*`` call, even when ``financials``
        was passed to the constructor. You can skip it only when no
        ``forecast_*`` method runs and ``financials`` went to the constructor.
        It also clears recorded capital actions, so it has to come before
        ``fcf_from_ebitda`` and every ``fcf_to_*`` call.

        Args:
            financials: the input dictionary. It is copied and not modified.

        Returns:
            None
        '''
        financials = copy.deepcopy(financials)
        for key, series in self._forecasts.items():
            financials[key] = list(series)
        financials['date'] = [datetime.datetime.strptime(
            financials['date'], '%Y-%m-%d')+datetime.timedelta(days=365*i) for i in range(self.year+1)]
        self.fin = pd.DataFrame({key: pd.Series(value)
                                for key, value in financials.items()})
        self.fin.set_index('date', inplace=True)
        self.fin['shares'] = self.shares
        self.fin['price'] = self.price
        self.fin['MnA'] = 0
        self.fin['buybacks'] = 0
        self.fin['cashBS'] = 0

        try:
            self.__iset('cashBS', 0, self.fin['cash'].iloc[0])
            self.cash0 = self.fin['cash'].iloc[0]
        except:
            self.log.info('no cash key')

        self._reset_actions()
        self.buybacks = False
        self.__datacheck()
        self._capture_base()
        self.log.info('input data used for the forecast is:')
        self.log.info(financials)
        self.log.info('load_financials() method complete')

    def fcf_from_earnings(self, payout=1, gf=0, ROE=1):
        '''
        Args:
            payout = list of yearly payout forecasts, or most recent years
            ROE = perpetual return on equity
            gf = list of yearly growth forecast's

        Returns:
        '''
        self._earnings = {'payout': payout, 'gf': gf, 'ROE': ROE}
        self._build_statements()

    def _calc_fcf_from_earnings(self, payout=1, gf=0, ROE=1):
        if self.data_for_earnings is False:
            self.log.error('financial dataset cannot be used for calculating FCF from earnings')

        g = self.__stream(gf, self.gt)

        for i in range(self.year):
            self.__iset('e', i+1, self.fin['e'].iloc[i]*(1+g[i]))

        payout_t = 1 - self.gt/ROE
        payouts = self.__stream(payout, payout_t)

        self.fin['fcfe'] = self.fin['e']*payouts
        self.log.info('fcf_from_earnings() method complete')

    def fcf_from_ebitda(self):
        '''
        Args:
        Returns:
        '''
        self._build_statements()

    def _calc_fcf_from_ebitda(self):
        if self.data_for_ebitda is False:
            self.log.error('financial dataset cannot be used for calculating FCF from EBITDA')
            return

        interest0 = self.fin['interest'].iloc[0]
        self.fin['interest'] = self.rd*self.fin.debt.shift(1)
        self.__iset('interest', 0, interest0)
        
        # Terminal depreciation is the plug that makes net investment match
        # growth and ROIC in the final forecast year:
        # capex + dwc - DA = b * (EBITDA - SBC - DA) * (1 - t)
        # b = (gt - lam * inflation) / (roict - lam * inflation)
        # lam of 0 is gt/roict. The pair is the one forecast_capex stored.

        C = self._reinvestment_ratio()
        if C is None:
            return
        ebitda_ex_sbc = self.fin['ebitda'].iloc[-1] - self.fin['sbc'].iloc[-1]
        dat = (self.fin['capex'].iloc[-1] + self.fin['dwc'].iloc[-1] - C * ebitda_ex_sbc)/(1 - C)
        if dat < 0:
            self.log.warning('negative depreciation in terminal year, check roic and growth assumptions')

        self._fill_depreciation(dat)
        self.fin['income_pretax'] = self.fin.ebitda - \
            self.fin.sbc - self.fin.da - self.fin.interest
        self.fin['dDebt'] = self.fin['debt']-self.fin['debt'].shift(1)
        # todo: calculate from interest0 and Debt0
        self.__iset('dDebt', 0, 0)
        
        #Calculating taxes

        self.fin['tax_cash'] = np.nan
        self.__iset('tax_cash', 0, self.fin['tax'].iloc[0])
  
        if self.te is None:
            tax0 = max(self.t*(self.fin['income_pretax'].iloc[0]),self.fin['tax'].iloc[0]) #important to avoid -'ve taxes with NOL's, also so they don't have unsustainably low taxes
            tax1 = tax0 + self.t * (self.fin['income_pretax'].iloc[1] - self.fin['income_pretax'].iloc[0]) 
            te = tax1/self.fin['income_pretax'].iloc[1]
        else:
            te = self.te #uses the value set during initialization
        
        self.fin['income_taxable'] = np.nan
        self.__iset('income_taxable', 0, max(self.fin['income_pretax'].iloc[0]*(1-self.fin['nol'].iloc[0] > 0), 0)) #zero the income in the baseline year if NOL>0
        for i in range(1, self.year+1):
            self.__iset('nol', i, max(self.fin['nol'].iloc[i-1] - self.fin['income_pretax'].iloc[i], 0))
            self.__iset('income_taxable', i, max(0, self.fin['income_pretax'].iloc[i] - self.fin['nol'].iloc[i-1]))
            if i == 1:
                self.__iset('tax', 1, te*max(self.fin['income_pretax'].iloc[1],0))
                self.__iset('tax_cash', i, self.fin['tax'].iloc[1] + self.t * min((self.fin['nol'].iloc[i] - self.fin['nol'].iloc[i-1]),0))
            else:
                self.__iset('tax', i, self.fin['tax'].iloc[i-1]+self.t * (max(self.fin['income_pretax'].iloc[i],0) - max(self.fin['income_pretax'].iloc[i-1],0)))
                self.__iset('tax_cash', i, self.fin['tax'].iloc[i]+self.t * min((self.fin['nol'].iloc[i] - self.fin['nol'].iloc[i-1]),0))
                     
        #calculating FCF

        self.fin['fcf'] = self.fin.ebitda - self.fin.sbc - \
            self.fin.tax_cash - self.fin.capex - self.fin.dwc - self.fin.interest
        self.fin['fcfe'] = self.fin.ebitda - self.fin.sbc - self.fin.tax_cash - \
            self.fin.capex - self.fin.dwc + self.fin.dDebt - self.fin.interest - self.fin.MnA
        self.fin['fcff'] = self.fin.ebitda - self.fin.sbc - self.fin.tax_cash - \
            self.fin.capex - self.fin.dwc - self.fin.interest*self.t - self.fin.MnA

        self.fin['dividend_policy'] = 0
        n_div = len(self.dividend)
        for i in range(self.year+1):
            if (i < n_div):
                self.__iset('dividend_policy', i, self.dividend[i] * \
                    self.fin['shares'].iloc[i])
            else:
                self.__iset('dividend_policy', i, max(self.dividend[n_div-1]*self.fin['shares'].iloc[n_div-1] /
                                                          self.fin['fcf'].iloc[n_div-1]*self.fin['fcf'].iloc[i], self.fin['dividend_policy'].iloc[i-1]))
        self.fin['dividend'] = (self.fin['fcfe']-self.fin['buybacks'])/self.fin['shares']
        self.__iset('cash', slice(1, None), self.fin['fcfe'].iloc[1:])
        self.fin['cash'] = self.fin['cash'].cumsum()
        self.__iset('noa', slice(1, None), self.fin['noa'].iloc[0])
        self.log.info('fcf_from_ebitda() method complete')

    def _fill_depreciation(self, dat):
        '''Fill open depreciation years up to the terminal plug.

        Supplied years stay as given. After ``forecast_capex`` method 1, open
        years follow log growth that fades linearly to gt, the same bridge as
        capex. Otherwise, or when an endpoint is not positive, open years move
        with revenue when that forecast is non-zero at the anchor and the
        terminal year, and with EBITDA otherwise. A flat driver falls back to a
        straight time line.
        '''
        values = np.asarray(self.fin['da'], dtype=float)
        length = int(np.count_nonzero(~np.isnan(values)))
        if length <= 0 or length - 1 >= len(values) or not np.isfinite(values[length - 1]):
            self.log.error(
                'depreciation prefix is missing; falling back to a straight time line')
            self.fin['da'] = self.__stream(self.fin['da'], dat)
            return

        k = length - 1
        if k > self.year:
            self.fin['da'] = self.__stream(self.fin['da'], dat)
            return
        if k == self.year:
            out = [float(values[i]) for i in range(self.year)]
            out.append(float(dat))
            self.fin['da'] = out
            return

        if getattr(self, '_da_bridge', None) == 'growth':
            filled = self._growth_fade_bridge(float(values[k]), float(dat), k, self.year)
            if filled is not None:
                out = [float(values[i]) for i in range(k + 1)]
                out.extend(filled)
                out.append(float(dat))
                self.fin['da'] = out
                return
            self.log.warning(
                'depreciation growth bridge needs positive endpoints; using the revenue or EBITDA bridge')

        revenue = list(self.fin['revenue']) if 'revenue' in self.fin.columns else None
        if self._finite_nonzero(revenue, k) and self._finite_nonzero(revenue, self.year):
            driver = revenue
            driver_name = 'revenue'
        else:
            driver = [float(value) for value in self.fin['ebitda']]
            driver_name = 'EBITDA'
        filled = self._proportional_bridge(
            float(values[k]), float(dat), driver, k, self.year)
        if filled is None:
            self.log.error(
                '%s does not change between the last supplied depreciation '
                'and the terminal year; cannot interpolate' % driver_name)
            self.fin['da'] = self.__stream(self.fin['da'], dat)
            return

        out = [float(values[i]) for i in range(k + 1)]
        out.extend(filled)
        out.append(float(dat))
        self.fin['da'] = out

    def fcf_to_debt(self, leverage=3, year_d=1):
        '''Adjust debt levels to desired target.

        Decrease (or increase) FCFE to reduce (or increase) debt towards target
        leverage prerequisite: Must first have fcf defined

        Args:
            leverage = desired Debt/EBITDA, default value is 3
        Returns:
        '''

        self._debt = {'leverage': leverage, 'year_d': year_d}
        self._build_statements()

    def _calc_fcf_to_debt(self, leverage=3, year_d=1):
        # increase debt if fcf is negative and cash is 0
        if self.data_for_ebitda is False:
            self.log.error('financial dataset cannot be used to optimize leverage')

        if self.fin['fcf'].empty:
            self.log.error('first calculate fcf')

        self.fin['debt_Target'] = [leverage*self.fin['ebitda'].iloc[i]
                                   if self.fin['ebitda'].iloc[i] > 0 else 0 for i in range(self.year+1)]

        # run the loop 3 times just to converge on the interest and FCF
        for i in range(3):
            for i in range(year_d-1, self.year):
                if (self.fin['debt'].iloc[i]-self.fin['debt_Target'].iloc[i+1] < 0):  # underlevered
                    dDebt = -1*(self.fin['debt'].iloc[i] -
                                self.fin['debt_Target'].iloc[i+1])
                else:  # overlevered
                    if i == 0:
                        dDebt = -1*min(self.fin['debt'].iloc[i]-self.fin['debt_Target'].iloc[i+1], self.fin['fcf'].iloc[i+1] +
                                       self.fin['cash'].iloc[i]-self.fin['MnA'].iloc[i+1]-self.fin['dividend_policy'].iloc[i+1])
                    else:
                        dDebt = -1*min(self.fin['debt'].iloc[i]-self.fin['debt_Target'].iloc[i+1],
                                       self.fin['fcf'].iloc[i+1]-self.fin['MnA'].iloc[i+1]-self.fin['dividend_policy'].iloc[i+1])
                self.__iset('debt', i+1, self.fin['debt'].iloc[i]+dDebt)
            self._calc_fcf_from_ebitda()
        self.log.info('fcf_to_debt() method complete')

    def fcf_to_bs(self):
        '''
        Args:

        Returns:
        '''
        self._distribution = ('bs', {})
        self._build_statements()

    def _calc_fcf_to_bs(self):
        self.__iset('cashBS', 0, self.fin['cash'].iloc[0])
        for i in range(self.year):
            self.__iset('cashBS', i+1, self.fin['cashBS'].iloc[i] + self.fin['fcfe'].iloc[i +
                                                                                              1] - self.fin['dividend_policy'].iloc[i+1] - self.fin['buybacks'].iloc[i+1])

        self.fin['dividend'] = self.fin['dividend_policy']/self.fin['shares']
        self.__iset('dividend', -1, self.fin['dividend'].iloc[-1] + self.fin['cashBS'].iloc[-1] / \
            self.fin['shares'].iloc[-1])  # all remaining cash distributed the year before terminal
        self.cash0 = 0  # discount future cash back to NPV
        self.log.info('fcf_to_bs() method complete')

    def fcf_to_buyback(self, price, dp='proportional'):
        '''Use cash balance to buyback shares and reduce sharecounts

        prerequisite: Must first have fcf defined

        Args:
            price: share price; could be todays shareprice or anything else
            dp: method for share price change, 'constant' or 'proportional',
            'constant' = maintain constant share price,
            'proportional' = constant EV/EBITDA to todays value

        Returns:
        '''
        self._distribution = ('buyback', {'price': price, 'dp': dp})
        self.buyback_schedule = None
        self._build_statements()

    def _calc_fcf_to_buyback(self, price, dp='proportional'):
        self.fin['price'] = price
        # limit buybacks to when fcf>0
        if dp == 'constant':
            for i in range(self.year):
                if i == 0:
                    self.__iset('buybacks', i+1, self.fin['fcfe'].iloc[i+1] + \
                        self.fin['cash'].iloc[0] - \
                        self.fin['dividend_policy'].iloc[i+1])
                    self.__iset('shares', i+1, self.fin['shares'].iloc[i] - \
                        self.fin['buybacks'].iloc[i+1] / \
                        self.fin['price'].iloc[i])
                else:
                    self.__iset('buybacks', i+1, self.fin['fcfe'].iloc[i +
                                                                           1] - self.fin['dividend_policy'].iloc[i+1])
                    self.__iset('shares', i+1, self.fin['shares'].iloc[i] - \
                        self.fin['buybacks'].iloc[i+1] / \
                        self.fin['price'].iloc[i])
        elif dp == 'proportional':
            EV = price*self.shares + \
                self.fin['debt'].iloc[0]-self.fin['cash'].iloc[0]
            # calculate the forward multiple
            multiple = EV/self.fin['ebitda'].iloc[1]
            for i in range(self.year-1):
                if i == 0:
                    self.__iset('buybacks', i+1, self.fin['fcfe'].iloc[i+1] + \
                        self.fin['cash'].iloc[0] - \
                        self.fin['dividend_policy'].iloc[i+1])
                    self.__iset('shares', i+1, self.fin['shares'].iloc[i] - \
                        self.fin['buybacks'].iloc[i+1] / \
                        self.fin['price'].iloc[i])
                else:
                    self.__iset('buybacks', i+1, self.fin['fcfe'].iloc[i +
                                                                           1] - self.fin['dividend_policy'].iloc[i+1])
                    self.__iset('shares', i+1, self.fin['shares'].iloc[i] - \
                        self.fin['buybacks'].iloc[i+1] / \
                        self.fin['price'].iloc[i])
                # calculate the new price
                # no need to include cash, since cash is being used fully for buybacks or dividend
                self.__iset('price', i+1, max((multiple*self.fin['ebitda'].iloc[i+2] - self.fin['debt'].iloc[i+1])/self.fin['shares'].iloc[i+1],self.fin['price'].iloc[i]))
                
            self.__iset('price', -1, self.fin['price'].iloc[-2])
            self.__iset('shares', -1, self.fin['shares'].iloc[-2] - self.fin['buybacks'].iloc[-1] / self.fin['price'].iloc[-1])

        self.fin['dividend'] = (
            self.fin['fcfe']-self.fin['buybacks'])/self.fin['shares']
        self.__iset('dividend', 0, self.dividend[0])
        self.__iset('dividend', 1, (
            self.fin['fcfe'].iloc[1]+self.cash0-self.fin['buybacks'].iloc[1])/self.fin['shares'].iloc[1])
        self.cash0 = 0  # all used for buybacks, you need to zero it so that it's not double counted in the valuation for the DDM model
        self.buybacks = True
        self.log.info('fcf_to_buyback() method complete')

    def fcf_to_allocate(self, price, dp='proportional', buybacks=None):
        '''A generalized method for allocating cash to dividends, buybacks or
        storing on the balance sheet

        prerequisite: Must first have fcf defined

        Args:
            price: share price; could be todays shareprice or anything else
            dp: method for share price change, 'constant' or 'proportional',
            'constant' = maintain constant share price,
            'proportional' = constant EV/EBITDA to todays value
            buybacks: (counter-intuitvly) 'None' means as much as possible and
            is the default. Otherwise input an array with the pedefined amount.
            The remaing cash is stored on the balance sheet.

        Returns:

        '''
        self._distribution = ('allocate', {
            'price': price, 'dp': dp, 'buybacks': buybacks})
        self._build_statements()

    def _calc_fcf_to_allocate(self, price, dp='proportional', buybacks=None):
        schedule = None
        if buybacks is None:
            pass
        elif isinstance(buybacks, list):
            schedule = list(buybacks)
        elif isinstance(buybacks, float):
            schedule = [buybacks]
        elif isinstance(buybacks, int):
            schedule = [buybacks]
        self.buyback_schedule = schedule

        # set buyback level
        if buybacks is None:  # all FCF not used for dividends are used for BB's
            self._calc_fcf_to_buyback(price, dp)
        else:  # set a specific BB level and accumulate the remaing cash onto the BS
            self.fin['buybacks'] = 0
            n_bb = len(schedule)
            for i in range(self.year+1):
                if (i < n_bb):
                    self.__iset('buybacks', i, schedule[i])
                else:
                    self.__iset('buybacks', i, schedule[n_bb-1] / \
                        self.fin['fcf'].iloc[n_bb-1]*self.fin['fcf'].iloc[i])

            # calculate price and shares
            self.fin['price'] = price
            if dp == 'constant':
                for i in range(self.year):
                    self.__iset('shares', i+1, self.fin['shares'].iloc[i] - \
                        self.fin['buybacks'].iloc[i+1] / \
                        self.fin['price'].iloc[i])
            elif dp == 'proportional':
                EV = price*self.shares + \
                    self.fin['debt'].iloc[0]-self.fin['cash'].iloc[0]
                # calculate the forward multiple
                multiple = EV/self.fin['ebitda'].iloc[1]
                for i in range(self.year-1):
                    self.__iset('shares', i+1, self.fin['shares'].iloc[i] - \
                        self.fin['buybacks'].iloc[i+1] / \
                        self.fin['price'].iloc[i])
                    # no need to include cash, since cash is being used fully for buybacks or dividend
                    self.__iset('price', i+1, max((multiple*self.fin['ebitda'].iloc[i+2] - self.fin['debt'].iloc[i+1])/self.fin['shares'].iloc[i+1],self.fin['price'].iloc[i]))
                #self.fin['shares'].iloc[-1] = self.fin['shares'].iloc[-2]
                self.__iset('price', -1, self.fin['price'].iloc[-2])
                self.__iset('shares', -1, self.fin['shares'].iloc[-2] - self.fin['buybacks'].iloc[-1] / self.fin['price'].iloc[-1])

        self._calc_fcf_to_bs()
        self.buybacks = True

    def fcf_to_acquire(self, adjust_cash, year_a=1, ebitda_frac=0.1, multiple=10, leverage=3, gnext=0.1, cap_frac=0.2):
        '''include the effect of an acquistion in the financial model

        Models the effect of an acquisition.
        Increases EBITDA according to multiple paid.
        Capital structure of the target is specified so that debt is adjusted
        accordingly.
        Cash outlay in excess of debt is included in the MnA key of the fin
        dataframe to reduce FCFE/FCFF accordingly.

        Args:
            ebitda_frac: EBITDA of the target, relative to the organic ebitda
            gnext: next years growth
            multiple: EV/EBITDA multiple of the acquisition
            leverage: Debt/EBITDA leverage target
            adjust_cash: adjust cash balance in year 0

        Returns:
            dEbitda: an array showing the change in EBITDA as result of the
            acquisition

        '''
        self._deals.append({
            'adjust_cash': adjust_cash,
            'year_a': year_a,
            'ebitda_frac': ebitda_frac,
            'multiple': multiple,
            'leverage': leverage,
            'gnext': gnext,
            'cap_frac': cap_frac,
        })
        self._build_statements()
        return self._deal_ebitdas[-1]

    def _calc_fcf_to_acquire(self, adjust_cash, year_a=1, ebitda_frac=0.1, multiple=10, leverage=3, gnext=0.1, cap_frac=0.2):
        if self.data_for_ebitda is False:
            self.log.error('financial dataset cannot be used to acquire')
        if self.fin['fcf'].empty:
            self.log.error('first calculate fcf')

        g = [ebitda_frac-1, gnext]
        for i in range(year_a):
            g.insert(0, 0)
        dEbitda = self.forecast_ebitda(self.fin['ebitda'].iloc[year_a], g)
        for i in range(year_a+1):
            dEbitda[i] = 0

        dCapex = cap_frac*np.array(dEbitda)
        dDebt = [leverage*dEbitda[year_a+1] if x >=
                 year_a else 0 for x in range(self.year+1)]
        self.fin['debt'] = self.fin['debt']+dDebt
        self.__iset('MnA', year_a, self.fin['MnA'].iloc[year_a] + \
            multiple*dEbitda[year_a+1])
        self.fin['capex'] = self.fin['capex']+dCapex
        self.fin['ebitda'] = self.fin['ebitda']+dEbitda
        # reset the depreciation so that it gets recalculated from fcf_from_ebitda
        self.__iset('da', slice(year_a+1, None), np.nan)

        if year_a == 0 and adjust_cash is True:
            # adjust the cash balance in year 0 to pay for the acquisition
            self.__iset('cash', 0, self.fin['cash'].iloc[0] - \
                (multiple-leverage)*dEbitda[1])
            self.cash0 = self.fin['cash'].iloc[0]

        if self.fin['cash'].iloc[year_a] < 0:
            self.log.error('cash<0, insufficient cash for the aquisition; lower the EBITDA or increase the leverage')

        self._calc_fcf_from_ebitda()
        self.log.info('fcf_to_acquire() method complete')

        return dEbitda

    def noa_to_dispose(self, dnoa, tax=0, year_dis=1):
        '''dispose of non-operating assets (noa). The effect of this is to
        reduce the amount of 'noa' and create a (negative) MnA entry in the
        'fin' dataframe

        Args:
            dnoa: gross amount of the transaction
            tax: tax rate (a fraction)
            year_dis: year in which it is disposed

        Returns:
        '''
        self._disposals.append({'dnoa': dnoa, 'tax': tax, 'year_dis': year_dis})
        self._build_statements()

    def _calc_noa_to_dispose(self, dnoa, tax=0, year_dis=1):
        self.__iset('MnA', year_dis, self.fin['MnA'].iloc[year_dis] - \
            dnoa*(1-tax))
        self.fin['noa'] = self.fin['noa'] - dnoa
        self._calc_fcf_from_ebitda()
        self.log.info('dispose_from_noa() method complete')

    def value(self):
        '''calculate the firm and equity values

        Firm value is calculated as the DCF of the FCFF. Equity value is
        calculated using the DCF of the FCFE. Value per share is also
        calculated by dividing by the current sharecount. Effects of capital
        allocation decisions such as dividends and buybacks can be factored
        into the analysis by looking at the dividend discount model (DDM).
        Results from the analysis are used to populate the 'fin' dataframe.

        Args:

        Returns:
            self.fin['equity']: DCF of the FCFE
            self.fin['firm']: DCF of the FCFF

        '''
        self._build_statements()

        if self.data_for_ebitda is True:
            # First perpetuity FCFE. Grow fcf, correct after-tax interest when
            # this year's debt change is not g times prior debt, and add next
            # year's borrowing. With no growth and no debt change, fcfet = fcf.
            fcf = self.fin['fcf'].iloc[-1]
            debt = self.fin['debt'].iloc[-1]
            d_debt = self.fin['dDebt'].iloc[-1]
            debt_prior = debt - d_debt
            g = self.gt
            self.fcfet = (
                fcf * (1 + g)
                + (1 - self.t) * self.rd * (g * debt_prior - d_debt)
                + g * debt
            )

            self.fin['equity'] = self.__pv(
                cfs=self.fin.fcfe, cft=self.fcfet, g=self.gt, r=self.re)
            self.__wacc()
            self.fin['firm'] = self.__pv(
                cfs=self.fin.fcff, g=self.gt, r=self.fin.wacc)
            self.fin['DDM'] = self.__pv(
                cfs=self.fin.dividend, cft=self.fcfet/self.fin['shares'].iloc[-1], g=self.gt, r=self.re)

            # adjustments for cash and non-operating assets
            self.fin['value_per_share'] = (
                self.fin['equity']+self.fin['noa'])/self.shares
            self.__iset('value_per_share', 0, self.fin['value_per_share'].iloc[0] + \
                self.fin['cash'].iloc[0]/self.shares)
            self.fin['value_per_share_DDM'] = self.fin['DDM'] + \
                self.fin['noa']/self.fin['shares']
            self.__iset('value_per_share_DDM', 0, self.fin['value_per_share_DDM'].iloc[0] + \
                self.cash0/self.fin['shares'].iloc[0])
            self.__iset('value_per_share_DDM', -1, self.fin['value_per_share_DDM'].iloc[-1] + \
                self.fin['cashBS'].iloc[-1]/self.fin['shares'].iloc[-1])
        else:
            self.fin['equity'] = self.__pv(
                cfs=self.fin.fcfe, g=self.gt, r=self.re)
            self.fin['firm'] = None

        if self.buybacks is True:
            # calculate value per share in buyback scenario, i.e. all cash used
            # to purchase shares until terminal year
            self.vpsbb = ((self.fin['equity'].iloc[-1]+self.fin['noa'].iloc[-1]
                           )/self.fin['shares'].iloc[-1])/(1+self.re)**self.year
        else:
            self.vpsbb = 0

        self.log.info('value() method complete')
        return self.fin['equity'], self.fin['firm']

    def display_fin(self):
        '''populates a copy of the excel template file with a summary of the
        financial analysis contained in the fin dataframe.

        Args:

        Returns:
            table: a summary table of the financial analysis
        '''
        table = self.fin[['revenue','ebitda', 'sbc', 'da', 'interest', 'income_pretax', 'nol', 'income_taxable', 'tax_cash', 'tax', 'capex', 'MnA', 'dDebt', 'dwc', 'fcf', 'fcfe', 'fcff',
                          'buybacks', 'dividend', 'cash', 'cashBS', 'noa', 'equity', 'debt', 'EV', 'wacc', 'firm', 'shares', 'price', 'value_per_share', 'value_per_share_DDM']].T.style.format("{:.1f}")

        wb = load_workbook(filename=os.path.join(
            os.path.dirname(__file__), '..\\')+'company_template.xlsx')
        ws = wb['raw data']

        for r in dataframe_to_rows(self.fin.T, index=True, header=True):
            ws.append(r)
        ws['A1'] = 'date'

        ws = wb['report']
        ws['B2'] = self.ticker
        ws['B3'] = self.now
        ws['B4'] = 'David May'

        ws['B6'] = self.rd
        ws['B7'] = self.re
        ws['B8'] = self.gt
        ws['B9'] = self.t

        ws['B11'] = self.fin['cash'].iloc[-1]
        ws['B12'] = self.fcfet
        ws['B13'] = self.fin['equity'].iloc[-1]
        ws['B15'] = self.shares
        ws['B17'] = self.fin['value_per_share_DDM'].iloc[0]

        ws2 = wb['report']

        wb.save(self.ticker+'.xlsx')
        return table
