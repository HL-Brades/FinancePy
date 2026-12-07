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


""" global variables """
# define o modo de debug
# True = mostra todas as informacoes, False = mostra poucas/menos informacoes
verbal_debug = None
# cria a variavel global da linha de debug e define o valor inicial
linha_debug = 1


def carrega_curva_mercado(linha_debug=1):
    """Carrega a curva de juros do mercado"""
    # dados de verbal
    global verbal_debug
    # nome da aba Debug e inicializa a linha de debug
    linha_debug = ut.print_debug(
        "debug", linha_debug, "### Carregando a curva de juros ###"
    )
    # cria a variavel da planilha
    rc_book = xw.Book.caller()  # xw.Book(planilha)
    # cria a variavel da tab da curva de juros OIS-ISDA
    aba_USD_ISDA_OIS = rc_book.sheets["USD_ISDA_OIS"]
    # checa se eh para mostrar todas as informacoes ou somente as minimas
    if verbal_debug is None:
        verbal_debug = rc_book.sheets["debug"].range("verbal_debug").value
        """if verbal_debug is None:
            verbal_debug = False
        elif not isinstance(
            verbal_debug, bool
        ):  # se nao for um booleano, entao assume False
            verbal_debug = False"""
        # se nao tiver valor ou nao for booleano, entao assume false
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
def cds_single_name():
    """Cria o contrato de CDS e calcula o premio do CDS"""
    # nome da aba Debug e inicializa a linha de debug
    global linha_debug, verbal_debug
    linha_debug = ut.print_debug("debug", linha_debug, "### Calculando o CDS ###")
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

    """ Pega a coluna e nome da aba do CDS sendo calculado """
    coluna = int(rc_book.sheets["debug"].range("coluna_uma_CLN").value)
    if coluna == 0:
        coluna = 2  # se nao tiver definido, assume a coluna 2
    aba_cds = rc_book.sheets["debug"].range("aba_cotacao").value
    if aba_cds is None:
        sys.exit(
            "A aba de cotacao nao foi definida. Favor definir a aba de cotacao na aba debug."
        )
    # cria a variavel da tab da curva de juros OIS-ISDA
    aba_cashflow_CDS = rc_book.sheets[aba_cds]
    linha_debug = ut.print_debug(
        "debug", linha_debug, f"aba_cashflow_CDS: {aba_cashflow_CDS} e coluna: {coluna}"
    )

    """ Calcula a curva de CDS para um unico nome """
    # Dados do CDS
    trade_date = from_datetime(
        aba_cashflow_CDS.range((11, coluna)).options(dates=dt.date).value
    )
    # t+1 do trade date = step-in date
    # old by HH: setp_in_date = trade_date.add_days(1)
    setp_in_date = from_datetime(
        aba_cashflow_CDS.range((22, coluna)).options(dates=dt.date).value
    )
    # data de liquidação do CDS, t+3 do trade date
    # settlement_date = trade_date.add_days(3)
    # old by HH: settlement_date = Calendar(CalendarTypes.UNITED_STATES).add_business_days(
    #    trade_date, 3
    # )
    settlement_date = from_datetime(
        aba_cashflow_CDS.range((23, coluna)).options(dates=dt.date).value
    )
    # recovery rate
    recovery_rate = aba_cashflow_CDS.range((25, coluna)).value
    # CDS Flat Spread negociado com o mercado - spread do CDS em percentual
    cds_flat_spread = aba_cashflow_CDS.range((17, coluna)).value / 10000
    # coupons' frequency - take the integer part of the value in the cell and convert to
    # FrequencyTypes
    freq_type = FrequencyTypes(int(aba_cashflow_CDS.range((27, coluna)).value))
    # data do inicio do accrual do cupom atual
    if aba_cashflow_CDS.range((21, coluna)).value is None:
        accrual_start_date = None
    else:
        accrual_start_date = from_datetime(
            aba_cashflow_CDS.range((21, coluna)).options(dates=dt.date).value
        )
    # cria os vertices de CDS

    # freq_type = FrequencyTypes(4)

    # cds6m = CDS(setp_in_date, "6M", cds_flat_spread)  # setp_in_date
    # cds1y = CDS(setp_in_date, "1Y", cds_flat_spread)
    # cds2y = CDS(setp_in_date, "2Y", cds_flat_spread)
    # cds3y = CDS(
    #    setp_in_date,
    #    "3Y",
    #    cds_flat_spread,
    #    freq_type=freq_type,
    #    accrual_dc_type=DayCountTypes.ACT_360,
    #    prev_coupon_dt=accrual_start_date,
    # )
    # cds4y = CDS(setp_in_date, "4Y", cds_flat_spread)
    # cds5y = CDS(
    #    setp_in_date,
    #    "5Y",
    #    cds_flat_spread,
    #    freq_type=freq_type,
    #    accrual_dc_type=DayCountTypes.ACT_360,
    #    prev_coupon_dt=accrual_start_date,
    # )
    # cds7y = CDS(
    #    setp_in_date,
    #    "7Y",
    #    cds_flat_spread,
    #    freq_type=freq_type,
    #    accrual_dc_type=DayCountTypes.ACT_360,
    #    prev_coupon_dt=accrual_start_date,
    # )
    # cds10y = CDS(
    #    setp_in_date,
    #    "10Y",
    #    cds_flat_spread,
    #    freq_type=freq_type,
    #    accrual_dc_type=DayCountTypes.ACT_360,
    #    prev_coupon_dt=accrual_start_date,
    # )
    cds_unique = CDS(
        setp_in_date,
        from_datetime(
            aba_cashflow_CDS.range((20, coluna)).options(dates=dt.date).value
        ),
        cds_flat_spread,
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

    # freq_type = FrequencyTypes(int(aba_cashflow_CDS.range((27, coluna)).value))

    """Cria o contrato de CDS"""
    # maturity date do CDS. Sempre 20 de junho ou dezembro de cada ano
    maturity_date = from_datetime(
        aba_cashflow_CDS.range((20, coluna)).options(dates=dt.date).value
    )
    # spread do CDS em percentual
    running_coupon = aba_cashflow_CDS.range((24, coluna)).value / 10000
    # notional
    notional = aba_cashflow_CDS.range((6, coluna)).value
    # long protection? sempre true e troca o sinal na planilha
    long_protection = True  # True = compra CDS, False = vende CDS
    # contrato de CDS
    cds_contract = CDS(
        step_in_dt=setp_in_date,
        maturity_dt_or_tenor=maturity_date,
        running_cpn=running_coupon,
        notional=notional,
        long_protect=long_protection,
        freq_type=freq_type,
        # freq_type=FrequencyTypes(int(aba_cashflow_CDS.range((7, coluna)).value)),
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

    # coloca na planilha o flxuo de caixa do CDS
    for i, payment in enumerate(
        cds_contract.cash_flows_by_HH(setp_in_date, issuer_curve)
    ):
        aba_cashflow_CDS.range((220 + i, coluna)).value = payment.payment_dt
        aba_cashflow_CDS.range((220 + i, coluna + 1)).value = payment.flow
        aba_cashflow_CDS.range((220 + i, coluna + 2)).value = payment.df
        aba_cashflow_CDS.range((220 + i, coluna + 3)).value = payment.survival_prob

    """Calcula o premio do CDS e outros dados"""
    # up-front cash settlement
    aba_cashflow_CDS.range((28, coluna)).value = cds_contract.cash_settlement_amount(
        trade_date, settlement_date, issuer_curve, recovery_rate
    )
    # cds_value = cds_contract.value_by_HH(trade_date, issuer_curve, recovery_rate)
    cds_value = cds_contract.value(trade_date, issuer_curve, recovery_rate)
    # dirty value
    aba_cashflow_CDS.range((35, coluna)).value = cds_value[0]  # "dirty_pv"]
    # clean value
    aba_cashflow_CDS.range((33, coluna)).value = cds_value[1]  # "clean_pv"]
    # accrual: dias e juros $
    aba_cashflow_CDS.range((34, coluna + 1)).value = cds_contract.accrued_days(
        trade_date
    )
    aba_cashflow_CDS.range((34, coluna)).value = cds_contract.accrued_interest(
        trade_date
    )
    # premium leg
    # aba_cashflow_CDS.range((36, coluna)).value = cds_contract.premium_leg_pv_by_HH(
    #    trade_date, issuer_curve, recovery_rate
    # )
    aba_cashflow_CDS.range((36, coluna)).value = cds_contract.premium_leg_pv(
        trade_date, issuer_curve, recovery_rate
    )
    # protection leg
    # aba_cashflow_CDS.range((37, coluna)).value = cds_contract.prot_leg_pv_by_HH(
    #    trade_date, issuer_curve, recovery_rate
    # )
    aba_cashflow_CDS.range((37, coluna)).value = cds_contract.prot_leg_pv(
        trade_date, issuer_curve, recovery_rate
    )

    # Extras by HH
    aba_cashflow_CDS.range((38, coluna)).value = cds_contract.cash_settlement_amount(
        trade_date, settlement_date, issuer_curve, recovery_rate
    )
    aba_cashflow_CDS.range((39, coluna)).value = cds_contract.upfront(
        trade_date, settlement_date, issuer_curve, recovery_rate
    )
    aba_cashflow_CDS.range((41, coluna)).value = cds_contract.premium_leg_pv_by_HH(
        trade_date, issuer_curve, recovery_rate
    )

    # end
    linha_debug = ut.print_debug(
        "debug",
        linha_debug + 1,
        "### cds_single_name - finalizado ###",
    )
    linha_debug += 1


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

    """Calcula o premio do CDS e outros dados"""
    # cds_value = cds_contract.value_by_HH(trade_date, issuer_curve, recovery_rate)
    cds_value = cds_contract.cash_settlement_amount(
        trade_date, settlement_date, issuer_curve, recovery_rate
    )

    """retorna o premio o CDS - clean value = cash amount (BBG)"""
    return cds_value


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
    """Calcula o premio do CDS embutido na CLN, soma a receita deseja e desconta o premio do
    CDS de mercado
    obs.:
        - o premio do CDS de mercado ja vem com o sinal certo da planilha
        - a receita deseja vem positiva da planilha
        - o premio do CDS embutido na CLN eh calculado e retorna um valor positivo
    """
    # Calcula o clean value = cash amount (BBG)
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


def procura_preco_cds() -> None:
    """Retorna o Spread do CDS de tal forma que a diferenca com o premio do CDS de mercado
    seja igual aa receita desejada"""
    # nome da aba Debug e inicializa a linha de debug
    global linha_debug, verbal_debug
    linha_debug = ut.print_debug(
        "debug", linha_debug, "### Calculando o CDS embutido ###"
    )
    linha_debug += 1  # pula uma linha

    """calcula o premio do CDS de mercado"""
    cds_single_name()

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
    coluna = 0
    aba_cds = None

    """Pega a coluna e nome da aba do CDS sendo calculado"""
    coluna = int(rc_book.sheets["debug"].range("coluna_uma_CLN").value)
    if coluna == 0:
        coluna = 2  # se nao tiver definido, assume a coluna 2
    aba_cds = rc_book.sheets["debug"].range("aba_cotacao").value
    if aba_cds is None:
        sys.exit(
            "A aba de cotacao nao foi definida. Favor definir a aba de cotacao na aba debug."
        )
    # cria a variavel da tab da curva de juros OIS-ISDA
    aba_cashflow_CDS = rc_book.sheets[aba_cds]
    linha_debug = ut.print_debug(
        "debug", linha_debug, f"aba_cashflow_CDS: {aba_cashflow_CDS} e coluna: {coluna}"
    )

    """Calcula a curva do CDS embutido"""
    # Dados do CDS
    trade_date = from_datetime(
        aba_cashflow_CDS.range((11, coluna)).options(dates=dt.date).value
    )
    # t+1 do trade date
    setp_in_date = from_datetime(
        aba_cashflow_CDS.range((22, coluna)).options(dates=dt.date).value
    )
    # settlement_date
    settlement_date = from_datetime(
        aba_cashflow_CDS.range((23, coluna)).options(dates=dt.date).value
    )
    # data de vencimento
    maturity_date = from_datetime(
        aba_cashflow_CDS.range((20, coluna)).options(dates=dt.date).value
    )
    # coupon do CDS - spread do CDS em percentual
    running_coupon = aba_cashflow_CDS.range((24, coluna)).value / 10000
    # notional do CDS
    notional = aba_cashflow_CDS.range((6, coluna)).value
    # Definie sempre como Long o CDS embutido que o Banco compra do cliente via a CLN
    long_protection = True  # True = compra CDS, False = vende CDS
    # recovery rate
    recovery_rate = aba_cashflow_CDS.range((25, coluna)).value
    # coupons' frequency - take the integer part of the value in the cell and convert
    # to FrequencyTypes
    freq_type = FrequencyTypes(int(aba_cashflow_CDS.range((27, coluna)).value))
    # data do inicio do accrual do cupom atual
    if aba_cashflow_CDS.range((21, coluna)).value is None:
        accrual_start_date = None
    else:
        accrual_start_date = from_datetime(
            aba_cashflow_CDS.range((21, coluna)).options(dates=dt.date).value
        )

    # premio do CDS de mercado - valor em moeda do up-front-cash
    premio_CDS_mercado = aba_cashflow_CDS.range((28, coluna)).value
    # mostra no debug o premio do CDS de mercado
    linha_debug = ut.print_debug(
        "debug", linha_debug, f"premio mercado: {premio_CDS_mercado}", verbal_debug
    )
    # receita desejada em moeda
    receita_desejada = aba_cashflow_CDS.range((55, coluna)).value
    # mostra no debug a receita desejada
    linha_debug = ut.print_debug(
        "debug", linha_debug, f"receita desejada: {receita_desejada}", verbal_debug
    )

    """faz o goal-seek para achar o valor do CDS que chegue no spread desejado"""
    # procura o CDS Flat Spread embutido na CLN

    try:
        # define os parametros de tolerancia e maximo de iteracoes para a funcao opt.root
        options: Any = {"disp": False, "xtol": 0.000001, "maxfev": 100}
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
            freq_type,
            accrual_start_date,
        )

        # definindo a funcao que sera usada para achar a raiz do CDS embutido na CLN
        def f_root(cds_flat_spread: np.ndarray, *args: Any) -> float:
            return f_auxiliar_cds_embutido(float(cds_flat_spread[0]), *args)

        # procura a raiz
        resultado_root = opt.root(
            f_root,
            x0=0.0123,
            args=argumentos,
            method="hybr",
            tol=0.000001,  # tolerance of 1 cent
            options=options,
        )
        # coloca o resultado do opt.root
        linha_debug = ut.print_debug(
            "debug", linha_debug, f"resultado_root: {resultado_root}", verbal_debug
        )
        # verifica se o resultado foi encontrado
        if resultado_root.success:
            # retorna o spread do CDS em bps = % * 10000
            aba_cashflow_CDS.range((61, coluna)).value = resultado_root.x[0] * 10000
            # retorna o premio do CDS em moeda
            aba_cashflow_CDS.range((60, coluna + 2)).value = f_premio_cds(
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
                freq_type,
                accrual_start_date,
            )
        # nao achou nenhuma raiz
        else:
            # coloca a mensagem de erro
            aba_cashflow_CDS.range((61, coluna)).value = (
                f"Error: no solution found. {resultado_root.message}"
            )
            # apaga o premio do CDS
            aba_cashflow_CDS.range((60, coluna + 2)).clear_contents()

    # deu algum erro esperado na busca da raiz / nos calculos numericos
    except (TypeError, ValueError, RuntimeError, ZeroDivisionError, OverflowError) as e:
        linha_debug = ut.print_debug("debug", linha_debug, f"error: {e}", verbal_debug)
        aba_cashflow_CDS.range((61, coluna)).value = (
            "Error: no solution found. See debug."
        )
        # apaga o premio do CDS
        aba_cashflow_CDS.range((60, coluna + 2)).clear_contents()

    # end
    linha_debug = ut.print_debug(
        "debug",
        linha_debug + 1,
        "### procura_preco_cds - finalizado ###",
    )
    linha_debug += 1


#############
# Funcoes de teste ou opcionais
#
##############
def retorna_survival_probability():
    """Cria o contrato de CDS e retorna a probabilidade de sobrevivencia do CDS"""
    # nome da aba Debug e inicializa a linha de debug
    linha_debug = ut.print_debug("debug", 1, "### Calculando o CDS ###")
    # cria a variavel da planilha
    rc_book = xw.Book.caller()  # xw.Book(planilha)
    # cria a variavel da tab da curva de juros OIS-ISDA
    aba_cashflow_CDS = rc_book.sheets["Cashflow CDS"]
    # checa se eh para mostrar todas as informacoes ou somente as de debug
    verbal_debug = rc_book.sheets["debug"].range("verbal_debug").value
    # se estiver vazio ou nao for um booleano, entao assume False
    if verbal_debug is None or not isinstance(verbal_debug, bool):
        verbal_debug = False
    # imprime que tipo de debug esta sendo usado
    linha_debug = ut.print_debug(
        "debug", linha_debug, f"   verbal_debug? {verbal_debug}"
    )

    """Carrega a curva de juros da ISDA"""
    curva_OIS, _data_curva_juros, linha_debug = carrega_curva_mercado(linha_debug)

    """Calcula a curva de CDS para um unico nome"""
    trade_date = from_datetime(
        aba_cashflow_CDS["trade_date_CDS"].options(dates=dt.date).value
    )
    setp_in_date = from_datetime(
        aba_cashflow_CDS["CDS_setp_in_date"].options(dates=dt.date).value
    )
    cds_flat_spread = (
        aba_cashflow_CDS["CDS_spread"].value / 10000
    )  # spread do CDS em percentual
    # cria os vertices de CDS
    cds6m = CDS(setp_in_date, "6M", cds_flat_spread)
    cds1y = CDS(setp_in_date, "1Y", cds_flat_spread)
    cds2y = CDS(setp_in_date, "2Y", cds_flat_spread)
    cds3y = CDS(setp_in_date, "3Y", cds_flat_spread)
    cds4y = CDS(setp_in_date, "4Y", cds_flat_spread)
    cds5y = CDS(setp_in_date, "5Y", cds_flat_spread)
    cds7y = CDS(setp_in_date, "7Y", cds_flat_spread)
    cds10y = CDS(setp_in_date, "10Y", cds_flat_spread)
    # lista dos vertices de CDS
    cds_list = [cds6m, cds1y, cds2y, cds3y, cds4y, cds5y, cds7y, cds10y]
    # recovery rate
    recovery_rate = aba_cashflow_CDS["CDS_recovery_rate"].value
    # Curva do CDS
    assert curva_OIS is not None
    issuer_curve = CDSCurve(trade_date, cds_list, curva_OIS, recovery_rate)
    linha_debug = ut.print_debug("debug", linha_debug, repr(issuer_curve), verbal_debug)

    """Cria o contrato de CDS"""
    maturity_date = from_datetime(
        aba_cashflow_CDS["CDS_maturity"].options(dates=dt.date).value
    )
    running_coupon = (
        aba_cashflow_CDS["CDS_coupon"].value / 10000
    )  # spread do CDS em percentual
    notional = aba_cashflow_CDS["notional"].value
    long_protection = False  # True = compra CDS, False = vende CDS
    # contrato de CDS
    cds_contract = CDS(
        setp_in_date, maturity_date, running_coupon, notional, long_protection
    )
    linha_debug = ut.print_debug("debug", linha_debug, repr(cds_contract), verbal_debug)
    for dados in cds_contract.print_payments_by_HH(setp_in_date, issuer_curve):
        linha_debug = ut.print_debug("debug", linha_debug, dados, verbal_debug)

    # end
    linha_debug = (
        ut.print_debug(
            "debug",
            linha_debug + 1,
            "### retorna_survival_probability - finalizado ###",
        )
        + 1
    )


#############
# Main
#############
if __name__ == "__main__":
    # Used for debug
    # xw.Book('RC generic quote Python v0.1.xlsm').set_mock_caller()
    # Used for frozen executable
    carrega_curva_mercado()
