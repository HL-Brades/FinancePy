##############################################################################
# Copyright (C) 2018, 2019, 2020 Dominic O'Kane
##############################################################################

import numpy as np
from scipy import optimize
from typing import cast

from ...utils.date import Date
from ...utils.day_count import DayCountTypes
from ...utils.error import FinError

from ...utils.global_vars import G_DAYS_IN_YEAR
from ...market.curves.discount_curve import DiscountCurve
from ...market.curves.interpolator import _uinterpolate, InterpTypes
from ...utils.helpers import input_time, table_to_string
from ...utils.frequency import annual_frequency, FrequencyTypes
from ...utils.helpers import check_argument_types, _func_name
from ...utils.helpers import label_to_string
from ...utils.global_vars import CLEAN
from ...utils.day_count import DayCount
from ...utils.check_values import check_positive_numbers

# from numba import njit, float64

########################################################################################

MIN_SURVIVAL_PROB = 1.0e-12


def f(q, *args):
    """Function that returns zero when the survival probability that gives a
    zero value of the CDS has been determined."""

    curve = args[0]
    value_dt = args[1]
    cds = args[2]
    recovery_rate = args[3]
    settlement_date = value_dt.add_weekdays(3)

    curve.set_last_q(q)

    # This is important - we calibrate a curve that makes the clean PV of the
    # CDS equal to zero and so we select the second element of the value tuple
    obj_fn = cds.value(
        value_dt=value_dt,
        issuer_curve=curve,
        contract_recovery_rate=recovery_rate,
        settle_dt=settlement_date,
    )
    return obj_fn[CLEAN]


########################################################################################


class CDSCurve:
    """Generate a survival probability curve implied by the value of CDS
    contracts given a Ibor curve and an assumed recovery rate. The recovery
    rate corresponds to the seniority of the debt for these CDS. A scheme for
    the interpolation of the survival probabilities is also required."""

    def __init__(
        self,
        anchor_dt: Date,
        cds_contracts: list,
        libor_curve: DiscountCurve,
        recovery_rate: float,
        dc_type: DayCountTypes = DayCountTypes.ACT_365F,
        interp_method: InterpTypes = InterpTypes.FLAT_FWD_RATES,
    ) -> None:
        """Construct a credit curve from a sequence of maturity-ordered CDS
        contracts and a Ibor curve using the same recovery rate and the
        same interpolation method."""

        check_argument_types(getattr(self, _func_name(), None), locals())

        if anchor_dt != libor_curve.anchor_dt:
            raise FinError("Ibor curve does not have same anchor date as Issuer curve.")

        self.anchor_dt = anchor_dt
        self.cds_contracts = cds_contracts
        self.recovery_rate = recovery_rate
        self.libor_curve = libor_curve
        self.interp_method = interp_method
        self.dc_type = dc_type
        self.built_ok = False

        self._times: np.ndarray = np.array([])
        self._qs: np.ndarray = np.array([])

        if len(self.cds_contracts) > 0:
            self.build_curve()
        else:
            pass  # In some cases we allow None to be passed

    ###########################################################################

    def set_times(self, times: np.ndarray):
        """Set the times vector"""
        self._times = times

    ###########################################################################

    def set_qs(self, qvector: np.ndarray):
        """Set the survival probability curve"""
        self._qs = qvector

    ###########################################################################

    def set_q(self, index, q):
        """Set the survival probability at a specific index."""
        n_points = len(self._qs)

        if index < 0 or index >= n_points:
            raise IndexError("Index out of bounds")

        self._qs[index] = q

    ###########################################################################

    def set_last_q(self, q):
        """Set the survival probability factor at last index."""
        n_points = len(self._qs)
        self._qs[n_points - 1] = q

    ###########################################################################

    def _validate(self, cds_contracts):
        """Ensure that contracts are in increasing maturity."""
        if len(cds_contracts) == 0:
            raise FinError("No CDS contracts have been supplied.")

        maturity_dt = cds_contracts[0].maturity_dt

        for cds in cds_contracts[1:]:
            if cds.maturity_dt <= maturity_dt:
                raise FinError("CDS contracts not in increasing maturity.")
            # next maturity becomes the current maturity for the next iteration
            maturity_dt = cds.maturity_dt

    ###########################################################################

    def survival_prob(self, dt):
        """Extract the survival probability to date dt. This function
        supports vectorisation."""

        if isinstance(dt, Date):
            # old by HH:
            t = float((dt - self.anchor_dt) / G_DAYS_IN_YEAR)
            # t, _, _ = DayCount(self.dc_type).year_frac(self.anchor_dt, dt)
        elif isinstance(dt, list):
            t = np.array(dt, dtype=float)
        elif check_positive_numbers(dt):
            t = float(cast(float, dt))
        else:
            raise FinError("Unknown time type (1)")

        # check if the time is negative, which would indicate a survival date before the curve
        # anchor date
        if np.any(t < 0.0):
            raise FinError("Survival Date before curve anchor date")

        if isinstance(t, np.ndarray):
            n = len(t)
            qs = np.zeros(n)
            for i in range(n):
                # verifica se um data ou um prazo em anos
                if isinstance(dt, Date):
                    # old by HH:
                    t_i = float((dt - self.anchor_dt) / G_DAYS_IN_YEAR)
                    # t_i, _, _ = DayCount(self.dc_type).year_frac(self.anchor_dt, dt)
                elif check_positive_numbers(dt):
                    t_i = float(cast(float, dt))
                else:
                    raise FinError("Unknown time type (2)")
                # interpolates the survival probability for the given time t_i
                qs[i] = _uinterpolate(t_i, self._times, self._qs, self.interp_method.value)
            return qs
        elif check_positive_numbers(t):
            t_scalar = float(cast(float, t))
            q = _uinterpolate(t_scalar, self._times, self._qs, self.interp_method.value)
            return q

        raise FinError("Unknown time type (3)")

    ###########################################################################

    def df(self, dt):
        """Extract the discount factor from the underlying Ibor curve. This
        function supports vectorisation."""

        if isinstance(dt, Date):
            # old by HH: t = (dt - self.anchor_dt) / G_DAYS_IN_YEAR
            t, _, _ = DayCount(self.libor_curve.curve_dc_type).year_frac(self.anchor_dt, dt)
        elif isinstance(dt, list):
            t = np.array(dt)
        else:
            t = dt

        df = self.libor_curve.df_t(t)

        return df

    ###########################################################################

    def build_curve(self):
        """Construct the CDS survival curve from a set of CDS contracts"""

        self._validate(self.cds_contracts)
        num_times = len(self.cds_contracts)

        # we size the vectors to include time zero with probability 1.0 and
        # then we append the calibrated survival probabilities for each CDS contract
        self._times = np.array([0.0])
        self._qs = np.array([1.0])

        # for each CDS contract we calibrate the survival probability that makes the
        # clean PV of the CDS equal to zero and we append this to the survival
        for i in range(num_times):
            # para caluclar o survival probability de cadas CDS, vamos ajustar a frequencia dos
            # cupons qdo for bullet ou zero coupon para annual.
            freq_original = self.cds_contracts[i].freq_type
            if (
                freq_original == FrequencyTypes.BULLET
                or freq_original == FrequencyTypes.SIMPLE_INTEREST
            ):
                self.cds_contracts[i].freq_type = FrequencyTypes.ANNUAL
                # gera de novo os fluxos de cupons do CDS com a nova frequencia
                self.cds_contracts[i]._generate_adjusted_cds_payment_dts()
                self.cds_contracts[i]._calc_flows()

            # maturity of each CDS contract
            maturity_dt = self.cds_contracts[i].maturity_dt

            # arguments that hte function f will pass to the function cds.value to calibrate the
            # survival probability for this CDS
            argtuple = (
                self,
                self.anchor_dt,
                self.cds_contracts[i],
                self.recovery_rate,
            )

            # CDS pricing uses calendar-year times (actual days / 365) for
            # survival interpolation, so calibration nodes must use that basis too.
            t_mat = (maturity_dt - self.anchor_dt) / G_DAYS_IN_YEAR
            # previous survival probability is used as the initial guess for the next one
            q = self._qs[i]

            # add the time and initial guess for survival probability to the curve vectors
            self._times = np.append(self._times, t_mat)
            self._qs = np.append(self._qs, q)

            # bracket the root of the function f by evaluating it at the minimum survival
            # probability and the current guess for the survival probability
            q_lower = MIN_SURVIVAL_PROB
            q_upper = min(q, 1.0)
            pv_lower = f(q_lower, *argtuple)
            pv_upper = f(q_upper, *argtuple)

            if not np.isfinite(pv_lower) or not np.isfinite(pv_upper):
                self.set_last_q(q)
                raise FinError(
                    f"CDS calibration produced a non-finite PV at maturity {maturity_dt}."
                )
            # chceck that the minimmum and maximum CDS pv are not both zero and there signs are
            # not the same.
            # If they are then there is no root in the bracket and we cannot calibrate the survival
            # probability for this CDS
            no_bracket = (
                pv_lower != 0.0 and pv_upper != 0.0 and np.signbit(pv_lower) == np.signbit(pv_upper)
            )
            if no_bracket:
                self.set_last_q(q)
                raise FinError(
                    f"CDS calibration has no survival-probability root in [{q_lower}, {q_upper}] "
                    f"at maturity {maturity_dt}; clean PVs at the bounds are {pv_lower:.8g} and "
                    f"{pv_upper:.8g}."
                )
            # calibrate the survival probability for this CDS by finding the root of the function f
            q_star = optimize.brentq(
                f,
                q_lower,
                q_upper,
                args=argtuple,
                xtol=1e-12,
                maxiter=150,
            )
            # set the survival probability for this CDS to the calibrated value
            self.set_last_q(q_star)
            # volta a colocar a frequencia original do CDS
            self.cds_contracts[i].freq_type = freq_original
            # gera de novo os fluxos de cupons do CDS com a nova frequencia
            self.cds_contracts[i]._generate_adjusted_cds_payment_dts()
            self.cds_contracts[i]._calc_flows()

        # if we reach this point then the curve has been built successfully
        self.built_ok = True

    ###########################################################################

    def fwd(self, fwd_dt: Date):
        """Calculate the instantaneous forward rate at date fwd_dt
        using a numerical derivative."""

        t = input_time(fwd_dt, self)
        epsilon = 1e-4
        df1 = self.df(t) * self.survival_prob(t)
        df2 = self.df(t + epsilon) * self.survival_prob(t + epsilon)
        fwd = np.log(df1 / df2) / epsilon
        return fwd

    ###########################################################################

    def zero_rate(self, dt, freq_type=FrequencyTypes.CONTINUOUS):
        """Calculate the zero rate to date dt in the chosen compounding
        frequency where -1 is continuous is the default."""

        t = input_time(dt, self)
        f = annual_frequency(freq_type)
        df = self.df(t)
        q = self.survival_prob(t)
        dfq = df * q

        if f == 0:  # Simple interest
            zero_rate = (1.0 / dfq - 1.0) / t
        elif f == -1:  # Continuous
            zero_rate = -np.log(dfq) / t
        else:
            zero_rate = (dfq ** (-1.0 / (f * t)) - 1) * f

        return zero_rate

    ###########################################################################

    def __repr__(self):
        """Print out the details of the survival probability curve."""
        s = label_to_string("OBJECT_TYPE", type(self).__name__)
        # tabela do survival probability curve
        header = "TIME,SURVIVAL_PROBABILITY"
        value_table = [self._times, self._qs]
        precision = "10.7f"
        s += table_to_string(header, value_table, precision)
        s += label_to_string("\n--------", "--------")
        s += label_to_string("CDS_CONTRACTS", self.cds_contracts)
        return s

    ###########################################################################

    def _print(self):
        """Simple print function for backward compatibility."""
        print(self)


########################################################################################
