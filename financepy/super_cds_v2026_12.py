#!/usr/bin/env python .

#
# Funcoes que pega os dados do Excel e calcula o CDS
# Created on June/2025
# updated on set/2026
# @author: Hernan Lobert
#
# Nota: reinstlar o package a cada vez que altera o codigo fonte conforme abaixo.
#    instala o FinancePy instalado no C:\ com permissao para editar:
#       CD C:\Python\FinancePy
#       uv pip install --system-certs --system --upgrade --editable .
# ou
#       uv pip install --system-certs --system --upgrade --editable C:\Python\FinancePy
#
# Nota 2: para habilitar o XLWings
# Enable Trust access to the VBA project object model under File > Options > Trust Center >
# Trust Center
# Settings > Macro Settings. You only need to do this once. Also, this is only required for
# importing the
# functions, i.e. end users won’t need to bother about this.
#

"""import the packages that we'll use"""

# time
import datetime as dt
import sys
from typing import Any

# math libs
import numpy as np
import scipy.optimize as opt

# excel wrapper
# https://docs.xlwings.org/en/latest/api/
import xlwings as xw

# uteis
# from importlib import import_module
# ut = import_module(".utils_by_hh", package=__package__)
from . import utils_by_HH as ut

# financial functions
from .market.curves.interpolator import InterpTypes

# CDS functions
from .products.credit.cds import CDS
from .market.curves.cds_curve import CDSCurve

# dates functions
from .utils.date import Date
from .utils.day_count import DayCountTypes
from .utils.frequency import FrequencyTypes  # , annual_frequency
from .utils.date import from_datetime
from .utils.calendar import CalendarTypes  # , Calendar

# swap functions
from .products.rates.ibor_swap import SwapTypes
from .products.rates.ois import OIS
from .market.curves.ois_curve import OISCurve
from .products.rates.ibor_deposit import IborDeposit

# plot
# import matplotlib.pyplot as plt
# Data wrappers
# import pandas as pd
# regressao polinomial
# from numpy.polynomial import Polynomial
# calendario US
# from pandas.tseries.holiday import USFederalHolidayCalendar
# funcoes de DU do pandas
# from pandas.tseries.offsets import CustomBusinessDay
# statistica
# from scipy import stats
# BBG wrapper
# from xbbg import blp


# ==============================
# Carrega a curva de juros do mercado
# ==============================
def carrega_curva_mercado(linha_debug=1):
    """Carrega a curva de juros do mercado"""
    # nome da aba Debug e inicializa a linha de debug
    linha_debug = ut.print_debug(
        "debug", linha_debug, "### Carregando a curva de juros ###"
    )
    # cria a variavel da planilha
    rc_book = xw.Book.caller()  # xw.Book(planilha)
    # cria a variavel da tab da curva de juros OIS-ISDA
    aba_USD_ISDA_OIS = rc_book.sheets["USD_ISDA_OIS"]

    # checa se eh para mostrar todas as informacoes ou somente as de debug
    verbal_debug = rc_book.sheets["debug"].range("verbal_debug").value
    # se estiver vazio ou nao for um booleano, entao assume False
    if verbal_debug is None or not isinstance(verbal_debug, bool):
        verbal_debug = False
    # imprime que tipo de debug esta sendo usado
    linha_debug = ut.print_debug(
        "debug", linha_debug, f"   verbal_debug? {verbal_debug}"
    )

    # Carrega os dados que estao na planilha.
    linha_debug = ut.print_debug(
        "debug", linha_debug, "   carregando dados do arquivo..."
    )
    data_curva_juros = ut._ensure_utc_datetime(
        aba_USD_ISDA_OIS["data_curva_juros_ISDA"].options(dates=dt.datetime).value
    )
    curva_OIS = ut.cloudpickle_load_verif(aba_USD_ISDA_OIS["curva_juros_ISDA"].value)

    # verifica se uma das variaveis esta None. Se estiver coloca uma data antiga
    if curva_OIS is None or data_curva_juros is None:
        # neste caso, coloca hoje menos 30 dias
        data_curva_juros = dt.datetime.now(tz=dt.UTC) - dt.timedelta(days=30)
        linha_debug = ut.print_debug(
            "debug",
            linha_debug,
            "   dados carregado da curva estao vazios",
            verbal_debug,
        )

    # se a curva tem mais de 15 minutos atualiza toda a curva
    # senao usa a que acabou de ser carregada
    if data_curva_juros < dt.datetime.now(tz=dt.UTC) - dt.timedelta(minutes=15):
        linha_debug = ut.print_debug(
            "debug", linha_debug, "   dados carregados muito antigos. Atualizando..."
        )
        """pega as datass necessarias para a curva"""
        # data de inicio do swap
        trade_date = from_datetime(
            aba_USD_ISDA_OIS["trade_date"].options(dates=dt.date).value
        )
        # data de liquidacao inicial do swap e deposit
        settlementDate = from_datetime(
            aba_USD_ISDA_OIS["data_settlement_swap"].options(dates=dt.date).value
        )

        """Deposits"""
        linha_debug = ut.print_debug("debug", linha_debug, "   adicionando os deposits")
        OISdeposits = []  # lista de todos os vertices da curva de deposits
        depoDCCType = DayCountTypes.ACT_360
        calendario = CalendarTypes.UNITED_STATES
        # vertices da curva de swap
        range_data = aba_USD_ISDA_OIS["deposit_maturity"].options(dates=dt.date).value
        range_taxa = aba_USD_ISDA_OIS["deposit_taxa"].value
        # adiciona todos os dados dos deposits
        for i in range(len(range_data)):
            if range_data[i] is None or range_taxa[i] is None:
                # pula se nao tem data ou taxa
                linha_debug = ut.print_debug(
                    "debug",
                    linha_debug,
                    f"   pulando linha {i + 1} - data: {range_data[i]} taxa: {range_taxa[i]}",
                    verbal_debug,
                )
            else:
                # info do vertice
                linha_debug = ut.print_debug(
                    "debug",
                    linha_debug,
                    f"   adicionando linha {i + 1} - "
                    + f"data: {from_datetime(range_data[i])} taxa: {range_taxa[i]}",
                )
                # adiciona o vertice de deposit
                deposit = IborDeposit(
                    trade_date,
                    from_datetime(range_data[i]),
                    range_taxa[i],
                    depoDCCType,
                    cal_type=calendario,
                )
                # retorna a variavel do deposit
                linha_debug = ut.print_debug(
                    "debug", linha_debug, repr(deposit), verbal_debug
                )
                # adiciona o deposit a lista de deposits
                OISdeposits.append(deposit)

        """OIS Swaps"""
        linha_debug = ut.print_debug("debug", linha_debug, "   adicionanado os swaps")
        OIS_swaps = []  # lista de todos os vertices da curva de swaps
        swapType = SwapTypes.PAY
        dcType = DayCountTypes.ACT_360  # THIRTY_E_360_ISDA
        # dcType = DayCountTypes.THIRTY_E_360_ISDA
        fixedFreq = FrequencyTypes.ANNUAL  # SEMI_ANNUAL
        calendario = CalendarTypes.UNITED_STATES
        # vertices da curva de swap
        range_data = aba_USD_ISDA_OIS["swap_maturity"].options(dates=dt.date).value
        range_taxa = aba_USD_ISDA_OIS["swap_taxa"].value
        # verifica se tem dados
        linha_debug = ut.print_debug(
            "debug",
            linha_debug,
            "   Rno de datas: "
            + str(len(range_data))
            + " Rno de taxas: "
            + str(len(range_taxa)),
            verbal_debug,
        )
        # adiciona todos os dados dos swaps
        for i in range(len(range_taxa)):
            if range_data[i] is None or range_taxa[i] is None:
                # pula se nao tem data ou taxa
                linha_debug = ut.print_debug(
                    "debug",
                    linha_debug,
                    f"   pulando linha {i + 1} - data: {range_data[i]} taxa: {range_taxa[i]}",
                    verbal_debug,
                )
            else:
                # info do vertice
                linha_debug = ut.print_debug(
                    "debug",
                    linha_debug,
                    f"   adicionando linha {i + 1} - "
                    + f"data: {from_datetime(range_data[i])} taxa: {range_taxa[i]}",
                    verbal_debug,
                )
                # adiciona o vertice de swap
                swap = OIS(
                    settlementDate,
                    from_datetime(range_data[i]),
                    swapType,
                    range_taxa[i],
                    fixedFreq,
                    dcType,
                    1e6,
                    2,
                    0.0,
                    fixedFreq,
                    dcType,
                    calendario,
                )
                # retorna a variavel do swap
                linha_debug = ut.print_debug(
                    "debug", linha_debug, repr(swap), verbal_debug
                )
                # adiciona o swap a lista de swaps
                OIS_swaps.append(swap)

        """Monta a curva de juros"""
        linha_debug = ut.print_debug(
            "debug", linha_debug, "   montando a curva de juros"
        )
        # cria a curva de juros OIS so com a SOFR e os swaps
        Interest_types = InterpTypes.FLAT_FWD_RATES
        curva_OIS = OISCurve(trade_date, OISdeposits, [], OIS_swaps, Interest_types)

        # mostra no debug a variavel da curva de juros
        # for swap in curva_OIS:
        #    data = swap.maturity_dt  # data
        #    df = curva_OIS.df(data) / curva_OIS.df(settlementDate)  # discount factor
        #    ccZeroRate = curva_OIS.zero_rate(
        #        data, FrequencyTypes.CONTINUOUS, DayCountTypes.ACT_360
        #    )  # zero rate (bullet)
        #    linha_debug = ut.print_debug(
        #        "debug",
        #        linha_debug,
        #        f"{data:%d-%b-%Y}, {df:.8f}, {ccZeroRate*100:.6f}%"
        #    )

    # mostra a curva de juros no debug
    linha_debug = ut.print_debug("debug", linha_debug, repr(curva_OIS), verbal_debug)

    # fim
    linha_debug = (
        ut.print_debug("debug", linha_debug + 1, "### curva de juros montada !!! ###")
        + 1
    )

    # marca a data que a curva de juros foi gerada
    # global data_curva_juros
    # atualiza a data da curva de juros
    data_curva_juros = dt.datetime.now(tz=dt.UTC)

    # serializa e grava a curva de juros na planilha para ser usada em outros calculos
    aba_USD_ISDA_OIS["data_curva_juros_ISDA"].value = data_curva_juros
    aba_USD_ISDA_OIS["curva_juros_ISDA"].value = "c:\\python\\financepy\\curva_ois.bin"
    ut.cloudpickle_dump_verif(aba_USD_ISDA_OIS["curva_juros_ISDA"].value, curva_OIS)

    # retorna a curva de juros e a linha de debug
    return curva_OIS, data_curva_juros, linha_debug


# ==============================
# Calcula um CDS single name
# ==============================
def cds_single_name(linha_debug: int = 1, market_CDS: bool = True) -> None:
    """Cria o contrato de CDS e calcula o premio do CDS

    Args:
        linha_debug (int, optional): linha do debug. Defaults to 1.
        market_CDS (bool, optional): Calcula o CDS de mercado e informacoes extras. Caso seja false,
        so retorna algusn dados do CDS. Defaults to True.
    """

    """Cria o contrato de CDS e calcula o premio do CDS"""
    # coloca o titulo no debug e inicializa variabel linha_debug
    linha_debug = ut.print_debug("debug", 1, "### Calculando o CDS ###")
    # cria a variavel da planilha
    rc_book = xw.Book.caller()  # xw.Book(planilha)

    # checa se eh para mostrar todas as informacoes ou somente as de debug
    verbal_debug = rc_book.sheets["debug"].range("verbal_debug").value
    # se estiver vazio ou nao for um booleano, entao assume False
    if verbal_debug is None or not isinstance(verbal_debug, bool):
        verbal_debug = False
    # imprime que tipo de debug esta sendo usado
    linha_debug = ut.print_debug(
        "debug", linha_debug, f"   verbal_debug? {verbal_debug}"
    )

    """ Carrega a curva de juros da ISDA """
    # chama a funcao que carrega a curva de juros
    curva_OIS, _data_curva_juros, linha_debug = carrega_curva_mercado(linha_debug)

    """ Pega o nome da aba do CDS sendo calculado """
    aba_cds = rc_book.sheets["debug"].range("aba_cotacao").value
    if aba_cds is None:
        sys.exit(
            "A aba de cotacao nao foi definida. Favor definir a aba de cotacao na aba debug."
        )
    # cria a variavel da tab da curva de juros OIS-ISDA
    aba_cashflow_CDS = rc_book.sheets[aba_cds]
    linha_debug = ut.print_debug(
        "debug", linha_debug, f"aba_cashflow_CDS: {aba_cashflow_CDS}"
    )

    """ Calcula a curva de CDS para um unico nome """
    # Dados do CDS
    trade_date = from_datetime(
        aba_cashflow_CDS["trade_date_CLN"].options(dates=dt.date).value
    )
    # t+1 do trade date = step-in date
    # old by HH: setp_in_date = trade_date.add_days(1)
    setp_in_date = from_datetime(
        aba_cashflow_CDS["setp_in_date_CLN"].options(dates=dt.date).value
    )
    # data de liquidação do CDS, t+3 do trade date
    # settlement_date = trade_date.add_days(3)
    # old by HH: settlement_date = Calendar(CalendarTypes.UNITED_STATES).add_business_days(
    #    trade_date, 3
    # )
    settlement_date = from_datetime(
        aba_cashflow_CDS["cash_settlement_date_CLN"].options(dates=dt.date).value
    )
    # recovery rate
    recovery_rate = aba_cashflow_CDS["recovery_rate_CLN"].value
    # CDS Flat Spread negociado com o mercado - spread do CDS em percentual
    if market_CDS:
        cds_flat_spread = aba_cashflow_CDS["cds_flat_spread_CLN"].value / 10000
    else:
        cds_flat_spread = aba_cashflow_CDS["spread_embutido_CLN"].value / 10000

    # CDS' coupon frequency
    # take the integer part of the value in the cell and convert to FrequencyTypes
    # OLD: freq_type = FrequencyTypes(int(aba_cashflow_CDS["coupon_freq_type_CLN"].value))
    if market_CDS:
        # pega o tipo de frequencia do CDS de mercado
        freq_type = FrequencyTypes(int(aba_cashflow_CDS["coupon_freq_type_CLN"].value))
    else:
        # pega o tipo de frequencia do CDS embutido na CLN
        freq_type = FrequencyTypes(int(aba_cashflow_CDS["coupon_freq_CLN"].value))

    # data do inicio do accrual do cupom atual
    if aba_cashflow_CDS["accrual_start_date_CLN"].value is None:
        # se for o CDS de mercado, entao deixa funcao calcular automaticamente
        if market_CDS:
            accrual_start_date = None
        # se nao for o CDS de mercado e nao tiver data de inicio de accrual, entao pega a data
        # do step-in date
        else:
            accrual_start_date = from_datetime(
                aba_cashflow_CDS["setp_in_date_CLN"].options(dates=dt.date).value
            )
    else:
        accrual_start_date = from_datetime(
            aba_cashflow_CDS["accrual_start_date_CLN"].options(dates=dt.date).value
        )
    # cria os vertices de CDS

    # cds5y = CDS(
    #    setp_in_date,
    #    "5Y",
    #    cds_flat_spread,
    #    freq_type=freq_type,
    #    accrual_dc_type=DayCountTypes.ACT_360,
    #    prev_coupon_dt=accrual_start_date,
    # )
    cds_unique = CDS(
        step_in_dt=setp_in_date,
        maturity_dt_or_tenor=from_datetime(
            aba_cashflow_CDS["maturity_date_CDS_CLN"].options(dates=dt.date).value
        ),
        running_cpn=cds_flat_spread,
        long_protect=True,
        freq_type=freq_type,
        accrual_dc_type=DayCountTypes.ACT_360,
        prev_coupon_dt=accrual_start_date,
    )
    # Curva do CDS
    assert curva_OIS is not None
    issuer_curve = CDSCurve(
        trade_date,
        # [cds3y, cds5y, cds7y, cds10y],
        [cds_unique],
        curva_OIS,
        recovery_rate,
        DayCountTypes.ACT_360,
        InterpTypes.FLAT_FWD_RATES,
    )
    linha_debug = ut.print_debug("debug", linha_debug, repr(issuer_curve), verbal_debug)

    """Cria o contrato de CDS"""
    # maturity date do CDS. Sempre 20 de junho ou dezembro de cada ano
    maturity_date = from_datetime(
        aba_cashflow_CDS["maturity_date_CDS_CLN"].options(dates=dt.date).value
    )
    # spread do CDS em percentual
    running_coupon = aba_cashflow_CDS["running_coupon_CLN"].value / 10000
    # notional
    notional = aba_cashflow_CDS["notional_CLN"].value
    # long protection? sempre true e troca o sinal na planilha
    long_protection = True  # True = compra CDS, False = vende CDS
    # CDS coupon frequency
    if market_CDS:
        # pega o tipo de frequencia do CDS de mercado
        freq_type = FrequencyTypes(int(aba_cashflow_CDS["coupon_freq_type_CLN"].value))
    else:
        # pega o tipo de frequencia do CDS embutido na CLN
        freq_type = FrequencyTypes(int(aba_cashflow_CDS["coupon_freq_CLN"].value))

    # contrato de CDS
    cds_contract = CDS(
        step_in_dt=setp_in_date,
        maturity_dt_or_tenor=maturity_date,
        running_cpn=running_coupon,
        notional=notional,
        long_protect=long_protection,
        freq_type=freq_type,
        accrual_dc_type=DayCountTypes.ACT_360,
        prev_coupon_dt=accrual_start_date,
    )

    # mostra os dados do contrato de CDS criado acima
    linha_debug = ut.print_debug("debug", linha_debug, repr(cds_contract), verbal_debug)
    # mostra todos os dados da curva de CDS caso o debug seja verbal
    for dados in cds_contract.print_payments_by_HH(
        setp_in_date, issuer_curve, full_flow=True
    ):
        linha_debug = ut.print_debug("debug", linha_debug, dados, verbal_debug)

    """Calcula o premio do CDS e outros dados"""
    if market_CDS:
        # up-front cash settlement
        aba_cashflow_CDS["CDS_upfront_cash_CLN"].value = (
            cds_contract.cash_settlement_amount(
                trade_date, settlement_date, issuer_curve, recovery_rate
            )
        )
        # calcula os cash flows do CDS e coloca na planilha
        cash_flows = cds_contract.cash_flows_by_HH(setp_in_date, issuer_curve)
        aba_cashflow_CDS["dados_cds_inicio"].value = cash_flows.tolist()
        # clean and dirty values on t0
        # cds_value = cds_contract.value_by_HH(trade_date, issuer_curve, recovery_rate)
        cds_value = cds_contract.value(trade_date, issuer_curve, recovery_rate)
        # dirty value em t0
        aba_cashflow_CDS["dirty_value_CLN"].value = cds_value[0]  # "dirty_pv"]
        # clean value em t0
        aba_cashflow_CDS["clean_value_CLN"].value = cds_value[1]  # "clean_pv"]
        # accrual: dias e juros em cash
        aba_cashflow_CDS["days_accrual_CLN"].value = cds_contract.accrued_days(
            trade_date
        )
        aba_cashflow_CDS["accrued_interest_CLN"].value = cds_contract.accrued_interest(
            trade_date
        )
        # premium leg em t0
        # aba_cashflow_CDS.range((36, coluna)).value = cds_contract.premium_leg_pv_by_HH(
        #    trade_date, issuer_curve, recovery_rate
        # )
        aba_cashflow_CDS["premium_leg_pv_CLN"].value = cds_contract.premium_leg_pv(
            trade_date, issuer_curve, recovery_rate
        )
        # protection leg em t0
        # aba_cashflow_CDS.range((37, coluna)).value = cds_contract.prot_leg_pv_by_HH(
        #    trade_date, issuer_curve, recovery_rate
        # )
        aba_cashflow_CDS["protection_leg_pv_CLN"].value = cds_contract.prot_leg_pv(
            trade_date, issuer_curve, recovery_rate
        )
        # upfront percentage em t0 (?)
        aba_cashflow_CDS["upfront_perc_CLN"].value = cds_contract.upfront(
            trade_date, settlement_date, issuer_curve, recovery_rate
        )
        # Extras by HH
        aba_cashflow_CDS["B41"].value = cds_contract.premium_leg_pv_by_HH(
            trade_date, issuer_curve, recovery_rate
        )
        """ Tabela com os dados do CDS - para debug
        linha_debug = ut.print_debug("debug", linha_debug, repr(cds_contract), verbal_debug)
            for dados in cds_contract.print_payments_by_HH(setp_in_date, issuer_curve):
                linha_debug = ut.print_debug("debug", linha_debug, dados, verbal_debug)
        """
    # caso sejam os dados da CLN embutida, mostra estes dados na planilha
    else:
        # calcula os cash flows do CDS e coloca na planilha
        cash_flows = cds_contract.cash_flows_by_HH(setp_in_date, issuer_curve)
        aba_cashflow_CDS["dados_cds_embutido_inicio"].value = cash_flows.tolist()

    # end
    linha_debug = ut.print_debug(
        "debug",
        linha_debug + 1,
        "### cds_single_name - finalizado ###",
    )
    linha_debug += 1


# ==============================
# Funcao que calcula um dirty price de um CDS dado o spread
# ==============================
def f_premio_cds(
    cds_flat_spread: float,
    trade_date: Date,
    setp_in_date: Date,
    settlement_date: Date,
    maturity_date: Date,
    running_coupon: float,
    recovery_rate: float,
    notional: float,
    long_protection: bool,
    curva_OIS,
    freq_type: FrequencyTypes = FrequencyTypes.QUARTERLY,
    prev_coupon_dt: Date | None = None,
    accrual_dc_type: DayCountTypes = DayCountTypes.ACT_360,
) -> float:
    """Calcula o premio do CDS da CLN dado o spread
    Args:
        cds_flat_spread (float): spread o CDS
        trade_date (Date): data da negociacao
        setp_in_date (Date): data de inicio do CDS
        maturity_date (Date): data de vencimento do CDS
        running_coupon (float): coupon do CDS
        recovery_rate (float): taxa de recuperacao
        notional (float): valor nocional
        long_protection (bool): True = compra CDS, False = vende CDS
        curva_OIS (_type_): curva OIS
    Returns:
        float: premio do CDS
    """
    """calcula o premio do CDS embutido com o preco estimado"""
    # verifica se cds_flat_spread eh um array numpy e muda para float
    if isinstance(cds_flat_spread, np.ndarray):
        cds_flat_spread = cds_flat_spread[0].astype(float)
    # cria os vertices de CDS
    # Obs.: como nao temos o vencimento do CDS de mercado entao criamos uma curva com varios
    # vencimentos
    # e usamos o mesmo spread para todos os vencimentos.
    cds3y = CDS(
        setp_in_date,
        "3Y",
        cds_flat_spread,
        freq_type=freq_type,
        accrual_dc_type=DayCountTypes.ACT_360,
        prev_coupon_dt=prev_coupon_dt,
    )
    cds5y = CDS(
        setp_in_date,
        "5Y",
        cds_flat_spread,
        freq_type=freq_type,
        accrual_dc_type=DayCountTypes.ACT_360,
        prev_coupon_dt=prev_coupon_dt,
    )
    cds7y = CDS(
        setp_in_date,
        "7Y",
        cds_flat_spread,
        freq_type=freq_type,
        accrual_dc_type=DayCountTypes.ACT_360,
        prev_coupon_dt=prev_coupon_dt,
    )
    cds10y = CDS(
        setp_in_date,
        "10Y",
        cds_flat_spread,
        freq_type=freq_type,
        accrual_dc_type=DayCountTypes.ACT_360,
        prev_coupon_dt=prev_coupon_dt,
    )
    # Curva do CDS
    issuer_curve = CDSCurve(
        trade_date,
        [cds3y, cds5y, cds7y, cds10y],
        curva_OIS,
        recovery_rate,
        DayCountTypes.ACT_360,
        InterpTypes.FLAT_FWD_RATES,
    )
    # contrato de CDS
    cds_contract = CDS(
        setp_in_date,
        maturity_date,
        running_coupon,
        notional,
        long_protection,
        freq_type=freq_type,
        accrual_dc_type=DayCountTypes.ACT_360,
        prev_coupon_dt=prev_coupon_dt,
    )

    """Calcula o premio do CDS"""
    # cds_value = cds_contract.value_by_HH(trade_date, issuer_curve, recovery_rate)
    cds_value = cds_contract.cash_settlement_amount(
        trade_date, settlement_date, issuer_curve, recovery_rate
    )

    """retorna o premio o CDS - dirty value = cash amount na BBG"""
    return cds_value


# ==============================
# Funcao auxiliar que calcula o premio do CDS embutido na CLN, soma a receita desejada e desconta
# o premio do CDS de mercado
# ==============================
def f_auxiliar_cds_embutido(
    cds_flat_spread: float,
    trade_date: Date,
    setp_in_date: Date,
    settlement_date: Date,
    maturity_date: Date,
    running_coupon: float,
    recovery_rate: float,
    notional: float,
    long_protection: bool,
    curva_OIS: OISCurve,
    premio_CDS_mercado: float,
    receita_desejada: float,
    frequency_type: FrequencyTypes = FrequencyTypes.QUARTERLY,
    prev_coupon_dt: Date | None = None,
    accrual_dc_type: DayCountTypes = DayCountTypes.ACT_360,
) -> float:
    """Calcula o premio do CDS embutido na CLN, soma a receita deseja e desconta o premio
    do CDS de mercado
    obs.:
        - o premio do CDS de mercado ja vem com o sinal certo da planilha
        - a receita deseja vem positiva da planilha
        - o premio do CDS embutido na CLN eh calculado e retorna um valor positivo
    """
    # Calcula o dirty value = cash amount (BBG)
    cds_estimado = f_premio_cds(
        cds_flat_spread,
        trade_date,
        setp_in_date,
        settlement_date,
        maturity_date,
        running_coupon,
        recovery_rate,
        notional,
        long_protection,
        curva_OIS,
        frequency_type,
        prev_coupon_dt,
        accrual_dc_type,
    )
    """retorna o liquido da venda do CDS no mercado + compra do CDS embutido na CLN
    + Receita desejada"""
    return premio_CDS_mercado - receita_desejada - cds_estimado


# ==============================
# Calcula o Spread do CDS embutido na CLN
# ==============================
def procura_preco_cds() -> None:
    """Retorna o Spread do CDS de tal forma que a diferenca com o premio do CDS de mercado
    seja igual aa receita desejada"""
    linha_debug = 1
    # coloca o titulo no debug
    linha_debug = ut.print_debug(
        "debug", linha_debug, "### Calculando o CDS embutido ###"
    )
    linha_debug += 1  # pula uma linha

    """calcula o premio do CDS de mercado"""
    cds_single_name(linha_debug=linha_debug, market_CDS=True)

    # cria a variavel da planilha
    rc_book = xw.Book.caller()  # xw.Book(planilha)

    # checa se eh para mostrar todas as informacoes ou somente as de debug
    verbal_debug = rc_book.sheets["debug"].range("verbal_debug").value
    # se estiver vazio ou nao for um booleano, entao assume False
    if verbal_debug is None or not isinstance(verbal_debug, bool):
        verbal_debug = False
    # imprime que tipo de debug esta sendo usado
    linha_debug = ut.print_debug(
        "debug", linha_debug, f"   verbal_debug? {verbal_debug}"
    )

    """ Carrega a curva de juros da ISDA """
    # chama a funcao que carrega a curva de juros
    curva_OIS, _data_curva_juros, linha_debug = carrega_curva_mercado(linha_debug)

    # variaveis da funcao
    aba_cds = rc_book.sheets["debug"].range("aba_cotacao").value
    if aba_cds is None:
        sys.exit(
            "A aba de cotacao nao foi definida. Favor definir a aba de cotacao na aba debug."
        )
    # cria a variavel da tab da curva de juros OIS-ISDA
    aba_cashflow_CDS = rc_book.sheets[aba_cds]
    linha_debug = ut.print_debug(
        "debug", linha_debug, f"aba_cashflow_CDS: {aba_cashflow_CDS}"
    )

    """Calcula a curva do CDS embutido"""
    # Dados do CDS
    trade_date = from_datetime(
        aba_cashflow_CDS.range("trade_date_CLN").options(dates=dt.date).value
    )
    # t+1 do trade date
    setp_in_date = from_datetime(
        aba_cashflow_CDS.range("setp_in_date_CLN").options(dates=dt.date).value
    )
    # settlement_date
    settlement_date = from_datetime(
        aba_cashflow_CDS.range("cash_settlement_date_CLN").options(dates=dt.date).value
    )
    # data de vencimento
    maturity_date = from_datetime(
        aba_cashflow_CDS.range("maturity_date_CDS_CLN").options(dates=dt.date).value
    )
    # coupon do CDS - spread do CDS em percentual
    running_coupon = aba_cashflow_CDS.range("running_coupon_CLN").value / 10000
    # notional do CDS
    notional = aba_cashflow_CDS.range("notional_CLN").value
    # Definie sempre como Long o CDS embutido que o Banco compra do cliente via a CLN
    long_protection = True  # True = compra CDS, False = vende CDS
    # recovery rate
    recovery_rate = aba_cashflow_CDS.range("recovery_rate_CLN").value
    # Embeded CDS' coupon frequency
    # take the integer part of the value in the cell and convert to FrequencyTypes
    freq_type_CLN = FrequencyTypes(int(aba_cashflow_CDS.range("coupon_freq_CLN").value))
    # data do inicio do accrual do cupom atual
    if aba_cashflow_CDS.range("accrual_start_date_CLN").value is None:
        # nao tiver data de inicio de accrual, entao pega a data do step-in date
        accrual_start_date = from_datetime(
            aba_cashflow_CDS["setp_in_date_CLN"].options(dates=dt.date).value
        )
    else:
        accrual_start_date = from_datetime(
            aba_cashflow_CDS.range("accrual_start_date_CLN")
            .options(dates=dt.date)
            .value
        )

    # premio do CDS de mercado - valor em moeda do up-front-cash
    premio_CDS_mercado = aba_cashflow_CDS.range("CDS_upfront_cash_CLN").value
    # mostra no debug o premio do CDS de mercado
    linha_debug = ut.print_debug(
        "debug", linha_debug, f"premio mercado: {premio_CDS_mercado}", verbal_debug
    )
    # receita desejada em moeda
    receita_desejada = aba_cashflow_CDS.range("receita_desejada_CLN").value
    # mostra no debug a receita desejada
    linha_debug = ut.print_debug(
        "debug", linha_debug, f"receita desejada: {receita_desejada}", verbal_debug
    )

    """faz o goal-seek para achar o valor do CDS que chegue no spread desejado"""
    # procura o CDS Flat Spread embutido na CLN
    try:
        # lista do outros parametros que serao passados para a funcao f_root
        argumentos = (
            trade_date,
            setp_in_date,
            settlement_date,
            maturity_date,
            running_coupon,
            recovery_rate,
            notional,
            long_protection,
            curva_OIS,
            premio_CDS_mercado,
            receita_desejada,
            freq_type_CLN,
            accrual_start_date,
        )

        # definindo a funcao que sera usada para achar a raiz do CDS embutido na CLN
        def f_root(cds_flat_spread: np.ndarray, *args: Any) -> float:
            return f_auxiliar_cds_embutido(float(cds_flat_spread[0]), *args)

        # Pick a small, meaningful positive minimum for your spread units.
        min_spread = 1e-5

        # procura a raiz
        resultado_root = opt.least_squares(
            f_root,
            x0=np.array([0.0123]),
            args=argumentos,
            bounds=([min_spread], [np.inf]),
            xtol=1e-6,
            max_nfev=100,
        )
        # coloca o resultado do opt.root
        linha_debug = ut.print_debug(
            "debug", linha_debug, f"resultado_root: {resultado_root}", verbal_debug
        )

        # verifica se o resultado foi encontrado
        if resultado_root.success:
            # retorna o spread do CDS em bps = % * 10000
            aba_cashflow_CDS.range("spread_embutido_CLN").value = (
                resultado_root.x[0] * 10000
            )
            # retorna o premio do CDS em moeda
            aba_cashflow_CDS.range("premio_CDS_embutido_CLN").value = f_premio_cds(
                resultado_root.x[0],
                trade_date,
                setp_in_date,
                settlement_date,
                maturity_date,
                running_coupon,
                recovery_rate,
                notional,
                long_protection,
                curva_OIS,
                freq_type_CLN,
                accrual_start_date,
            )
            # retorna o cashflow do CDS embutido na CLN
            cds_single_name(linha_debug=linha_debug, market_CDS=False)

        # nao achou nenhuma raiz
        else:
            # coloca a mensagem de erro
            aba_cashflow_CDS.range("spread_embutido_CLN").value = (
                f"Error: no solution found. {resultado_root.message}"
            )
            # apaga o premio do CDS
            aba_cashflow_CDS.range("premio_CDS_embutido_CLN").clear_contents()

    # deu algum erro esperado na busca da raiz / nos calculos numericos
    except (TypeError, ValueError, RuntimeError, ZeroDivisionError, OverflowError) as e:
        linha_debug = ut.print_debug("debug", linha_debug, f"error: {e}", verbal_debug)
        aba_cashflow_CDS.range("spread_embutido_CLN").value = (
            "Error: no solution found. See debug."
        )
        # apaga o premio do CDS
        aba_cashflow_CDS.range("premio_CDS_embutido_CLN").clear_contents()

    # end
    linha_debug = ut.print_debug(
        "debug",
        linha_debug + 1,
        "### procura_preco_cds - finalizado ###",
    )
    linha_debug += 1


#############
# Funcoes de teste ou opcionais
##############


#############
# Main
#############
if __name__ == "__main__":
    # Used for debug
    # xw.Book('RC generic quote Python v0.1.xlsm').set_mock_caller()
    # Used for frozen executable
    carrega_curva_mercado()
