# -*- coding: utf-8 -*-
"""Painel gerencial TransfereGov - CEHAB.

Exibe o quadro geral com uma linha por convênio, sem somar valores de
instrumentos diferentes, e uma área de análise individual por TC.
Execute com: python -m streamlit run painel_transferegov.py
"""

from pathlib import Path
from datetime import timezone, timedelta
from zoneinfo import ZoneInfo
import io
import unicodedata

import pandas as pd
import streamlit as st


# =============================================================================
# CONFIGURAÇÃO
# =============================================================================
PASTA_APP = Path(__file__).resolve().parent
PASTA_PROJETO = PASTA_APP.parent
COLUNA_TC = "Nº DO INSTRUMENTO"
COLUNA_TIPO = "TIPO DE REGISTRO"

# Percentuais de contrapartida confirmados para o rateio estimado dos pagamentos.
# Não inferir percentual pela divisão entre contrapartida e valor global:
# a existência de contrapartida pactuada não comprova uma taxa fixa de pagamento.
PERCENTUAIS_CONTRAPARTIDA_POR_TC = {
    # Regra geral: 1,01% para os instrumentos com contrapartida financeira.
    # Exceções confirmadas por instrumento:
    "969543": 0.15,  # Recife — Casa da Mulher Brasileira
    "974759": None,  # Fernando de Noronha — sem percentual fixo definido
}

# Percentual da contrapartida usado exclusivamente para estimar a parcela
# das medições pendentes que deve ser coberta pelo repasse. A regra informada
# para esta apuração é 1,00% de contrapartida (99,00% de repasse), com exceção
# de 0,15% (99,85% de repasse). Não altera o rateio dos pagamentos já realizados.
PERCENTUAIS_CONTRAPARTIDA_PARA_COBERTURA_POR_TC = {
    "969543": 0.15,  # Recife — Casa da Mulher Brasileira
    "974759": None,  # Fernando de Noronha — percentual não definido
}
PERCENTUAL_CONTRAPARTIDA_PADRAO_PARA_COBERTURA = 1.0

# Valor mínimo para exibir uma obra na ferramenta de gestão de pagamentos.
# Oportunidades abaixo de R$ 1.000,00 são consideradas irrelevantes para
# acompanhamento gerencial e não entram na lista.
LIMITE_MINIMO_OPORTUNIDADE_PAGAMENTO = 1000.00
try:
    FUSO_HORARIO_PAINEL = ZoneInfo("America/Recife")
except Exception:
    # Fallback compatível com Windows sem a base IANA tzdata instalada.
    FUSO_HORARIO_PAINEL = timezone(timedelta(hours=-3), name="America/Recife")

CAMINHOS_PADRAO = [
    # O robô atualiza primeiro o arquivo de teste; ele deve ter prioridade
    # para que o painel online leia a extração mais recente durante a validação.
    PASTA_APP / "03_RESULTADOS" / "consolidado_instrumentos_teste.xlsx",
    PASTA_PROJETO / "03_RESULTADOS" / "consolidado_instrumentos_teste.xlsx",
    PASTA_APP / "03_RESULTADOS" / "consolidado_instrumentos.xlsx",
    PASTA_PROJETO / "03_RESULTADOS" / "consolidado_instrumentos.xlsx",
    PASTA_APP / "consolidado_instrumentos_teste.xlsx",
    PASTA_APP / "consolidado_instrumentos.xlsx",
]

CAMINHOS_MEDICOES_EXTERNAS = [
    PASTA_PROJETO / "03_RESULTADOS" / "medicoes_externas.xlsx",
    PASTA_APP / "03_RESULTADOS" / "medicoes_externas.xlsx",
    PASTA_APP / "medicoes_externas.xlsx",
    PASTA_PROJETO / "03_RESULTADOS" / "medicoes_externas.csv",
    PASTA_APP / "03_RESULTADOS" / "medicoes_externas.csv",
    PASTA_APP / "medicoes_externas.csv",
]

st.set_page_config(
    page_title="Painel TransfereGov | CEHAB",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)


# =============================================================================
# ESTILO
# =============================================================================
st.markdown(
    """
    <style>
        .block-container {padding-top: 1.1rem; padding-bottom: 2rem; max-width: 100%;}
        [data-testid="stMetric"] {
            background: #202833 !important;
            border: 1px solid #3b4655 !important;
            padding: 13px 16px !important;
            border-radius: 9px !important;
        }
        [data-testid="stMetricLabel"] {color: #cbd5e1 !important; font-size: .82rem !important;}
        [data-testid="stMetricValue"] {color: #f8fafc !important; font-weight: 650 !important;}
        [data-testid="stMetricDelta"] {color: #cbd5e1 !important;}
        .subtitulo {color: #aab4c2; font-size: .92rem; margin-top: -8px;}
        .secao-info {
            padding: 12px 15px; border: 1px solid #3b4655; border-radius: 8px;
            background: #202833; margin: 5px 0 12px 0;
        }
        div[data-testid="stDataFrame"] {border: 1px solid #3b4655; border-radius: 8px;}
        div[data-testid="stDataFrame"] {
            border: 1px solid #3b4655;
            border-radius: 8px;
        }
        div[data-testid="stTabs"] button {font-weight: 600;}
    </style>
    """,
    unsafe_allow_html=True,
)


# =============================================================================
# FUNÇÕES DE APOIO
# =============================================================================
def texto(valor):
    if valor is None:
        return ""
    try:
        if pd.isna(valor):
            return ""
    except (TypeError, ValueError):
        pass
    return " ".join(str(valor).replace("\xa0", " ").split())


def chave(valor):
    bruto = texto(valor).casefold()
    bruto = unicodedata.normalize("NFKD", bruto)
    return "".join(c for c in bruto if not unicodedata.combining(c))


def numero(valor):
    """Converte número/moeda brasileira; valores ausentes permanecem NaN."""
    if valor is None:
        return float("nan")
    try:
        if pd.isna(valor):
            return float("nan")
    except (TypeError, ValueError):
        pass
    if isinstance(valor, (int, float)) and not isinstance(valor, bool):
        return float(valor)

    bruto = texto(valor).replace("R$", "").replace(" ", "")
    if not bruto or bruto in {"-", "--", "—"}:
        return float("nan")
    if "," in bruto and "." in bruto:
        if bruto.rfind(",") > bruto.rfind("."):
            bruto = bruto.replace(".", "").replace(",", ".")
        else:
            bruto = bruto.replace(",", "")
    elif "," in bruto:
        bruto = bruto.replace(".", "").replace(",", ".")
    try:
        return float(bruto)
    except (TypeError, ValueError):
        return float("nan")


def moeda(valor):
    # Preserva ausência explícita de apuração em campos de rateio por fonte.
    if isinstance(valor, str) and chave(valor) in {"nao apurado", "não apurado"}:
        return "Não apurado"
    # Nos demais indicadores financeiros, ausência de apuração segue o critério
    # gerencial anterior de exibição como zero.
    n = numero(valor)
    if pd.isna(n):
        n = 0.0
    return f"R$ {n:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def moeda_apuracao(valor):
    """Formata moeda preservando ausência de apuração como 'Não apurado'."""
    n = numero(valor)
    return "Não apurado" if pd.isna(n) else moeda(n)


def percentual_preciso(valor):
    """Formata percentual com duas casas; NaN indica percentual não definido."""
    n = numero(valor)
    if pd.isna(n):
        return "Não definido"
    return f"{n:.2f}%".replace(".", ",")


def percentual_contrapartida_para_cobertura(tc, contrapartida_financeira):
    """Retorna a taxa da contrapartida usada na projeção da cobertura futura.

    A regra padrão é 1,00%; o TC 969543 usa 0,15%. Um TC explicitamente
    configurado como None permanece sem estimativa para evitar suposição.
    """
    contra = numero(contrapartida_financeira)
    if pd.isna(contra):
        return float("nan")
    if contra <= 0.005:
        return 0.0
    percentual_configurado = PERCENTUAIS_CONTRAPARTIDA_PARA_COBERTURA_POR_TC.get(
        str(tc), PERCENTUAL_CONTRAPARTIDA_PADRAO_PARA_COBERTURA
    )
    return float("nan") if percentual_configurado is None else float(percentual_configurado)


def calcular_rateio_por_fonte(tc, contrapartida_financeira, total_repassado_obs, total_pago):
    """Calcula rateio estimado somente quando o percentual foi confirmado."""
    contra = numero(contrapartida_financeira)
    repassado = numero(total_repassado_obs)
    pago = numero(total_pago)

    if pd.isna(contra):
        percentual_taxa = float("nan")
        status = "Contrapartida financeira não apurada"
    elif contra <= 0.005:
        # Sem contrapartida financeira, todo pagamento é atribuído ao repasse.
        percentual_taxa = 0.0
        status = "Sem contrapartida financeira"
    elif str(tc) in PERCENTUAIS_CONTRAPARTIDA_POR_TC and PERCENTUAIS_CONTRAPARTIDA_POR_TC[str(tc)] is None:
        percentual_taxa = float("nan")
        status = "Percentual não definido — rateio não calculado"
    else:
        # 1,01% é a regra geral; percentuais específicos ficam no mapa acima.
        percentual_taxa = float(PERCENTUAIS_CONTRAPARTIDA_POR_TC.get(str(tc), 1.01))
        status = "Percentual confirmado para rateio estimado"

    if pd.notna(percentual_taxa) and pd.notna(pago):
        pagamento_contra = round(float(pago) * percentual_taxa / 100.0, 2)
        pagamento_repasse = round(float(pago) - pagamento_contra, 2)
    else:
        pagamento_contra = float("nan")
        pagamento_repasse = float("nan")

    saldo_repasse = (
        round(float(repassado) - pagamento_repasse, 2)
        if pd.notna(repassado) and pd.notna(pagamento_repasse) else float("nan")
    )
    saldo_contra = (
        round(float(contra) - pagamento_contra, 2)
        if pd.notna(contra) and pd.notna(pagamento_contra) else float("nan")
    )

    return {
        "PERCENTUAL CONTRAPARTIDA FINANCEIRA (%)": percentual_taxa,
        "STATUS DO RATEIO POR FONTE": status,
        "TOTAL PAGO ESTIMADO COM REPASSE": pagamento_repasse,
        "TOTAL PAGO ESTIMADO COM CONTRAPARTIDA": pagamento_contra,
        "SALDO ESTIMADO DE REPASSE": saldo_repasse,
        "SALDO ESTIMADO DE CONTRAPARTIDA": saldo_contra,
    }


def percentual(valor):
    if valor is None or pd.isna(valor):
        valor = 0.0
    return f"{valor:.1f}%".replace(".", ",")


def formatar_tabela(df, colunas_moeda=None):
    saida = df.copy()
    for coluna in colunas_moeda or []:
        if coluna in saida.columns:
            saida[coluna] = saida[coluna].apply(moeda)
    return saida


def mostrar_tabela(df, colunas_moeda=None, altura=420):
    if df is None or df.empty:
        st.info("Não há registros para exibir.")
        return
    st.dataframe(
        formatar_tabela(df, colunas_moeda),
        use_container_width=True,
        hide_index=True,
        height=altura,
    )


def mostrar_quadro_geral(df, colunas_moeda=None, colunas_nao_apuradas=None, altura=680):
    """Exibe o quadro em grade interativa, preservando dados numéricos para ordenação."""
    if df is None or df.empty:
        st.info("Não há registros para exibir.")
        return

    colunas_moeda = colunas_moeda or []
    colunas_nao_apuradas = set(colunas_nao_apuradas or [])
    formatadores = {}
    for coluna in colunas_moeda:
        if coluna in df.columns:
            formatadores[coluna] = (
                moeda_apuracao if coluna in colunas_nao_apuradas else moeda
            )

    # Styler altera somente a apresentação. Os valores subjacentes continuam
    # numéricos, permitindo ordenar corretamente valores monetários na grade.
    quadro_estilizado = df.style.format(formatadores, na_rep="Não apurado")
    st.dataframe(
        quadro_estilizado,
        use_container_width=True,
        hide_index=True,
        height=altura,
        key="quadro_geral_interativo",
    )


@st.cache_data(show_spinner=False)
def carregar_planilhas(conteudo):
    arquivo = pd.ExcelFile(io.BytesIO(conteudo), engine="openpyxl")
    return {
        nome: pd.read_excel(
            arquivo,
            sheet_name=nome,
            dtype={COLUNA_TC: "string"},
        )
        for nome in arquivo.sheet_names
    }



@st.cache_data(show_spinner=False)
def carregar_planilhas_externas(conteudo, nome_arquivo=""):
    """
    Carrega medições externas em dois formatos:
    - XLSX: abas MEDICOES_EXTERNAS e, opcionalmente, CADASTRO_CONVENIOS;
    - CSV: exportação direta do quadro de medições do TransfereGov, com cabeçalho
      na primeira linha. O CSV é convertido para a mesma estrutura lógica da aba
      MEDICOES_EXTERNAS, sem alterar os valores originais.
    """
    nome = str(nome_arquivo or "").lower().strip()

    if nome.endswith(".csv"):
        erros = []
        medicoes_csv = None
        for encoding in ("utf-8-sig", "cp1252", "latin1"):
            try:
                candidato = pd.read_csv(
                    io.BytesIO(conteudo),
                    sep=None,
                    engine="python",
                    dtype=object,
                    encoding=encoding,
                )
                candidato.columns = [str(c).replace("\ufeff", "").strip() for c in candidato.columns]
                if len(candidato.columns) < 2:
                    raise ValueError("O CSV foi lido com menos de duas colunas.")
                medicoes_csv = candidato.dropna(how="all").reset_index(drop=True)
                break
            except Exception as erro:
                erros.append(f"{encoding}: {erro}")

        if medicoes_csv is None:
            raise ValueError(
                "Não foi possível interpretar o CSV de medições. " + " | ".join(erros)
            )

        aliases_tc = {
            chave(COLUNA_TC), chave("TC_REF"), chave("Nº TC"), chave("INSTRUMENTO")
        }
        if not any(chave(c) in aliases_tc for c in medicoes_csv.columns):
            raise ValueError(
                "O CSV não contém a coluna do número do instrumento (Nº DO INSTRUMENTO/TC_REF)."
            )
        medicoes_csv = padronizar_colunas_medicao_externa(medicoes_csv)
        return {
            "MEDICOES_EXTERNAS": medicoes_csv,
            "CADASTRO_CONVENIOS": pd.DataFrame(),
        }

    arquivo = pd.ExcelFile(io.BytesIO(conteudo), engine="openpyxl")
    resultado = {}

    aliases_tc = {
        chave(COLUNA_TC), chave("TC_REF"), chave("Nº TC"), chave("INSTRUMENTO")
    }
    for nome_aba in ("MEDICOES_EXTERNAS", "CADASTRO_CONVENIOS"):
        if nome_aba not in arquivo.sheet_names:
            continue

        bruto = pd.read_excel(
            arquivo, sheet_name=nome_aba, header=None, dtype=object
        )
        linha_cabecalho = None
        limite = min(len(bruto), 15)
        for indice in range(limite):
            valores = {
                chave(v) for v in bruto.iloc[indice].tolist()
                if texto(v)
            }
            if valores.intersection(aliases_tc):
                linha_cabecalho = indice
                break

        if linha_cabecalho is None:
            resultado[nome_aba] = pd.DataFrame()
            continue

        cabecalhos = [
            texto(v) if texto(v) else f"COLUNA_{i+1}"
            for i, v in enumerate(bruto.iloc[linha_cabecalho].tolist())
        ]
        df = bruto.iloc[linha_cabecalho + 1:].copy()
        df.columns = cabecalhos
        df = df.dropna(how="all").reset_index(drop=True)
        if nome_aba == "MEDICOES_EXTERNAS":
            df = padronizar_colunas_medicao_externa(df)
        resultado[nome_aba] = df

    return resultado

def normalizar_df(df):
    resultado = df.copy()
    resultado.columns = [str(coluna).strip() for coluna in resultado.columns]
    if COLUNA_TC not in resultado.columns:
        raise ValueError(f"A coluna obrigatória '{COLUNA_TC}' não foi encontrada.")
    resultado[COLUNA_TC] = (
        resultado[COLUNA_TC].astype("string")
        .str.replace(r"\.0$", "", regex=True).str.strip()
    )
    resultado = resultado[
        resultado[COLUNA_TC].notna() & (resultado[COLUNA_TC] != "")
    ].copy()
    if COLUNA_TIPO not in resultado.columns:
        resultado[COLUNA_TIPO] = "INSTRUMENTO"
    resultado[COLUNA_TIPO] = (
        resultado[COLUNA_TIPO].fillna("").astype(str).str.strip().str.upper()
    )
    return resultado


def preparar_fontes(planilhas):
    """Lê o formato atual de duas abas e mantém compatibilidade com o antigo."""
    if "DADOS OPERACIONAIS" in planilhas:
        operacionais = normalizar_df(planilhas["DADOS OPERACIONAIS"])
        controle = planilhas.get("CONTROLE DE EXTRAÇÃO", pd.DataFrame()).copy()
        if not controle.empty:
            controle.columns = [str(c).strip() for c in controle.columns]
            if COLUNA_TC in controle.columns:
                controle[COLUNA_TC] = (
                    controle[COLUNA_TC].astype("string")
                    .str.replace(r"\.0$", "", regex=True).str.strip()
                )
                controle = controle.drop_duplicates(COLUNA_TC, keep="last")

        instrumentos = (
            operacionais.drop_duplicates(COLUNA_TC, keep="first")
            .drop(columns=[COLUNA_TIPO], errors="ignore")
            .copy()
        )
        if not controle.empty and COLUNA_TC in controle.columns:
            instrumentos = instrumentos.merge(
                controle, how="left", on=COLUNA_TC,
                suffixes=("", "_CONTROLE"),
            )
            duplicadas = [c for c in instrumentos.columns if c.endswith("_CONTROLE")]
            instrumentos.drop(columns=duplicadas, inplace=True)
        return operacionais, instrumentos, controle, "DUAS ABAS"

    nome_aba = "CONSOLIDADO" if "CONSOLIDADO" in planilhas else next(iter(planilhas))
    operacionais = normalizar_df(planilhas[nome_aba])
    instrumentos = operacionais.drop_duplicates(COLUNA_TC, keep="first").copy()
    return operacionais, instrumentos, instrumentos.copy(), "FORMATO ANTIGO"


def filtrar_tc(df, tc):
    if df is None or df.empty or COLUNA_TC not in df.columns:
        return pd.DataFrame() if df is None else df.iloc[0:0].copy()
    return df[df[COLUNA_TC].astype(str) == str(tc)].copy()


def linhas_tipo(dados, tc, tipo):
    if dados.empty:
        return dados.iloc[0:0].copy()
    tipos = dados[COLUNA_TIPO].map(chave)
    return dados[(dados[COLUNA_TC].astype(str) == str(tc)) & (tipos == chave(tipo))].copy()


def somar_coluna(df, coluna):
    if df.empty or coluna not in df.columns:
        return 0.0
    return float(df[coluna].apply(numero).fillna(0).sum())


def status_permite_soma(status, aprovados, df):
    situacao = chave(status)
    if situacao:
        return situacao in aprovados
    # Compatibilidade com versões antigas que não tinham status por etapa.
    return not df.empty


def construir_indicadores(instrumentos, operacionais, resumo_externo=None, cadastro_externo=None, resumo_triagem_contrapartida=None):
    """Calcula cada indicador por TC, sem somar convênios entre si."""
    linhas = []
    for _, instrumento in instrumentos.iterrows():
        tc = str(instrumento.get(COLUNA_TC, ""))
        empenhos = linhas_tipo(operacionais, tc, "EMPENHO")
        obs = linhas_tipo(operacionais, tc, "OB")
        documentos = linhas_tipo(operacionais, tc, "DOCUMENTO DE LIQUIDAÇÃO")

        repasse_pactuado = numero(instrumento.get("VALOR DE REPASSE"))
        # Lê a contrapartida financeira do próprio registro do instrumento.
        # Esta variável é usada no rateio por fonte e deve existir em cada TC,
        # inclusive quando o campo estiver ausente (caso em que será NaN).
        contrapartida_financeira = numero(
            instrumento.get("CONTRAPARTIDA FINANCEIRA")
        )
        valor_contrapartida = numero(
            instrumento.get("VALOR DA CONTRAPARTIDA")
        )
        contrapartida_bens_servicos = numero(
            instrumento.get("CONTRAPARTIDA BENS E SERVIÇOS")
        )
        total_obra = numero(instrumento.get("VALOR TOTAL DO ACOMPANHAMENTO"))
        cadastro_ext_tc = (cadastro_externo or {}).get(tc, {})
        total_obra_externa = numero(cadastro_ext_tc.get("VALOR TOTAL DA OBRA EXTERNA"))
        if pd.notna(total_obra_externa) and total_obra_externa > 0:
            total_obra = total_obra_externa
        municipio = extrair_municipio(instrumento, cadastro_externo, tc)

        # Empenhos: soma das notas extraídas, somente quando a etapa foi concluída.
        status_ne = instrumento.get("STATUS EMPENHOS", "")
        if status_permite_soma(status_ne, {"sucesso", "sem empenhos"}, empenhos):
            total_empenhado = somar_coluna(empenhos, "VALOR DO EMPENHO")
        else:
            total_empenhado = float("nan")
        saldo_empenhar = (
            repasse_pactuado - total_empenhado
            if pd.notna(repasse_pactuado) and pd.notna(total_empenhado)
            else float("nan")
        )

        # OBs: exclui as linhas "Aguardando OB" da soma repassada/emitida.
        situacoes_ob = obs.get(
            "SITUAÇÃO DA OB", pd.Series(index=obs.index, dtype=object)
        ).fillna("").map(chave)
        pendente = situacoes_ob.map(
            lambda s: any(t in s for t in (
                "aguardando", "processamento", "tramitacao", "emissao pendente"
            ))
        )
        total_obs_todas = somar_coluna(obs, "VALOR DA OB")
        total_obs_pendentes = somar_coluna(obs[pendente], "VALOR DA OB") if not obs.empty else 0.0
        total_obs_emitidas = total_obs_todas - total_obs_pendentes
        status_ob = instrumento.get("STATUS OBS", "")
        if status_permite_soma(status_ob, {"sucesso", "sem obs"}, obs):
            total_repassado_obs = total_obs_emitidas
        else:
            total_repassado_obs = float("nan")

        # Valor informado no GERCOMP serve para conferência, não substitui a soma das OBs.
        valor_gercomp = numero(instrumento.get("VALOR DESEMBOLSADO (TRANSFEREGOV)"))
        diferenca_gercomp = (
            total_repassado_obs - valor_gercomp
            if pd.notna(total_repassado_obs) and pd.notna(valor_gercomp)
            else float("nan")
        )

        # Medição-base é sempre independente de reajuste.
        # Para controle externo, o painel lê o acumulado-base manual; reajustes
        # são consolidados em indicadores próprios e em uma aba separada.
        status_med = chave(instrumento.get("STATUS MEDIÇÕES", ""))
        acumulado_ctefs = numero(instrumento.get("SOMA DOS ACUMULADOS FINAIS DOS CTEFs"))
        origem_medicao = "TransfereGov"
        quantidade_submetas_externas = 0
        total_medido_base = float("nan")
        total_reajuste_medid = float("nan")
        total_pago_base_externo = float("nan")
        total_pago_reajuste_externo = float("nan")
        reajuste_pendente_externo = float("nan")
        total_glosado_externo = 0.0
        total_devido_apos_glosas_externo = float("nan")
        pagamento_base_incompleto = False
        pagamento_reajuste_incompleto = False
        detalhe_pagamento_base = ""
        detalhe_pagamento_reajuste = ""
        medicoes_externas_tc = pd.DataFrame()

        if status_med == "controle externo":
            externo_tc = (resumo_externo or {}).get(tc)
            if externo_tc and pd.notna(externo_tc.get("TOTAL MEDIDO BASE EXTERNO")):
                total_medido_base = externo_tc["TOTAL MEDIDO BASE EXTERNO"]
                total_medido = total_medido_base
                total_reajuste_medid = externo_tc.get("TOTAL REAJUSTES EXTERNO", 0.0)
                total_pago_base_externo = externo_tc.get("TOTAL PAGO BASE EXTERNO", float("nan"))
                total_pago_reajuste_externo = externo_tc.get("TOTAL REAJUSTES PAGOS EXTERNO", float("nan"))
                reajuste_pendente_externo = externo_tc.get("TOTAL REAJUSTES PENDENTES EXTERNO", float("nan"))
                total_glosado_externo = externo_tc.get("TOTAL GLOSADO EXTERNO", 0.0)
                total_devido_apos_glosas_externo = externo_tc.get("TOTAL DEVIDO APOS GLOSAS EXTERNO", float("nan"))
                pagamento_base_incompleto = externo_tc.get("PAGAMENTO BASE INCOMPLETO", False)
                pagamento_reajuste_incompleto = externo_tc.get("PAGAMENTO REAJUSTE INCOMPLETO", False)
                detalhe_pagamento_base = externo_tc.get("DETALHE PAGAMENTO BASE", "")
                detalhe_pagamento_reajuste = externo_tc.get("DETALHE PAGAMENTO REAJUSTE", "")
                quantidade_submetas_externas = externo_tc.get("QUANTIDADE SUBMETAS VIGENTES", 0)
                origem_medicao = "Planilha externa — medição-base manual"
            else:
                total_medido = float("nan")
                origem_medicao = "Controle externo — sem lançamento válido"
        elif pd.notna(acumulado_ctefs):
            # Mesmo quando o acompanhamento está PARCIAL (por exemplo, uma
            # submeta ainda sem detalhamento), considera o acumulado efetivamente
            # medido nas submetas que já possuem medições.
            total_medido_base = acumulado_ctefs
            total_medido = acumulado_ctefs
            origem_medicao = "TransfereGov — acumulado das medições disponíveis"
        elif status_med == "sem medicoes":
            total_medido_base = 0.0
            total_medido = 0.0
            origem_medicao = "TransfereGov — sem medições"
        else:
            # Na ausência de acumulado por CTEF, aproveita o valor realizado
            # do resumo físico-financeiro, inclusive em extrações parciais.
            valor_realizado = numero(instrumento.get("VALOR REALIZADO DO ACOMPANHAMENTO"))
            if pd.notna(valor_realizado):
                total_medido_base = valor_realizado
                total_medido = valor_realizado
                origem_medicao = "TransfereGov — valor realizado do acompanhamento"
            else:
                total_medido_base = 0.0
                total_medido = 0.0
                origem_medicao = "TransfereGov — nenhum valor medido apurado"

        # Nas medições sob controle externo, o total de OBs pode incluir valores
        # destinados a reajustes já pagos. Esses valores não pertencem à medição-base.
        # Para comparar OBs com o acumulado-base, retiramos das OBs somente o
        # reajuste efetivamente pago (não o reajuste apenas pendente).
        total_repassado_para_medicao_base = total_repassado_obs
        if status_med == "controle externo":
            if (
                pd.notna(total_repassado_obs)
                and pd.notna(total_pago_reajuste_externo)
            ):
                total_repassado_para_medicao_base = max(
                    0.0,
                    float(total_repassado_obs) - float(total_pago_reajuste_externo),
                )
            else:
                # Sem conferência completa dos pagamentos de reajuste, não é
                # seguro afirmar quanto das OBs corresponde à medição-base.
                total_repassado_para_medicao_base = float("nan")

        # O saldo sem cobertura considera o valor medido líquido das glosas.
        # Assim, uma glosa reduz o montante que ainda precisa ser coberto por OBs.
        glosa_para_pendencia = numero(total_glosado_externo)
        if pd.isna(glosa_para_pendencia):
            glosa_para_pendencia = 0.0
        pendente_repassar = (
            max(
                0.0,
                float(total_medido)
                - float(total_repassado_para_medicao_base)
                - float(glosa_para_pendencia),
            )
            if pd.notna(total_medido) and pd.notna(total_repassado_para_medicao_base)
            else float("nan")
        )

        # Os documentos continuam sendo apurados como referência documental.
        # Para controle externo, o pago é calculado pelas situações de pagamento
        # da medição e do reajuste, utilizando o campo de pagamento parcial.
        status_docs = instrumento.get("STATUS DOCUMENTOS DE LIQUIDAÇÃO", "")
        if status_permite_soma(status_docs, {"sucesso", "sem documentos"}, documentos):
            # O robô novo já entrega o valor elegível por documento.
            # Compatibilidade: em planilhas antigas, aplica a mesma regra
            # diretamente usando status ATIVO e valor bruto positivo.
            if "VALOR CONSIDERADO NO TOTAL PAGO (R$)" in documentos.columns:
                total_pago_documental = somar_coluna(
                    documentos, "VALOR CONSIDERADO NO TOTAL PAGO (R$)"
                )
            elif {"STATUS DO DOCUMENTO", "VALOR BRUTO DO DOCUMENTO (R$)"}.issubset(documentos.columns):
                status_ativo = documentos["STATUS DO DOCUMENTO"].fillna("").map(chave).eq("ativo")
                bruto_positivo = documentos["VALOR BRUTO DO DOCUMENTO (R$)"].apply(numero).fillna(0).gt(0)
                elegiveis = documentos[status_ativo & bruto_positivo]
                total_pago_documental = somar_coluna(
                    elegiveis, "VALOR ORIGINAL DO DOCUMENTO (R$)"
                )
            else:
                total_pago_documental = somar_coluna(
                    documentos, "VALOR ORIGINAL DO DOCUMENTO (R$)"
                )
        else:
            total_pago_documental = float("nan")

        eh_controle_externo = status_med == "controle externo"
        # A aba principal de execução considera apenas pagamento da medição-base.
        # Pagamentos de reajuste aparecem exclusivamente na aba Reajustes.
        total_pago_considerado = (
            total_pago_base_externo if eh_controle_externo else total_pago_documental
        )

        # O pagamento principal continua sendo somente o da medição-base.
        # Porém, para conciliar o total das OBs com o dinheiro efetivamente pago,
        # o rateio também precisa considerar os reajustes já pagos em trilha separada.
        total_pago_para_rateio = total_pago_considerado
        if eh_controle_externo:
            total_pago_para_rateio = (
                float(total_pago_considerado) + float(total_pago_reajuste_externo)
                if (
                    pd.notna(total_pago_considerado)
                    and pd.notna(total_pago_reajuste_externo)
                )
                else float("nan")
            )

        # Quando a triagem documental identifica pagamentos potenciais de
        # contrapartida, esse valor passa a ser a referência de pagamento da fonte.
        # Para contratos comuns, o valor potencial já integra o total documental:
        # subtrai-se da parcela atribuída ao repasse para evitar dupla contagem.
        # Para controle externo, os documentos de liquidação são uma trilha
        # complementar à medição-base; por isso o potencial é somado à parcela
        # documentalmente identificada, sem reduzir o pagamento-base externo.
        triagem_tc = (resumo_triagem_contrapartida or {}).get(str(tc), {})
        pagamento_contrapartida_documental = numero(
            triagem_tc.get("TOTAL POTENCIAL", 0.0)
        )
        if pd.isna(pagamento_contrapartida_documental) or pagamento_contrapartida_documental < 0:
            pagamento_contrapartida_documental = 0.0

        if pagamento_contrapartida_documental > 0:
            if eh_controle_externo:
                pagamento_repasse_apurado = (
                    float(total_pago_para_rateio)
                    if pd.notna(total_pago_para_rateio) else float("nan")
                )
            else:
                pagamento_repasse_apurado = (
                    max(0.0, float(total_pago_para_rateio) - float(pagamento_contrapartida_documental))
                    if pd.notna(total_pago_para_rateio) else float("nan")
                )

            saldo_repasse_apurado = (
                round(float(total_repassado_obs) - pagamento_repasse_apurado, 2)
                if pd.notna(total_repassado_obs) and pd.notna(pagamento_repasse_apurado)
                else float("nan")
            )
            saldo_contrapartida_apurado = (
                round(float(contrapartida_financeira) - float(pagamento_contrapartida_documental), 2)
                if pd.notna(contrapartida_financeira) else float("nan")
            )
            rateio_fontes = {
                "PERCENTUAL CONTRAPARTIDA FINANCEIRA (%)": float("nan"),
                "STATUS DO RATEIO POR FONTE": "Contrapartida identificada em documentos de liquidação — classificação potencial",
                "TOTAL PAGO ESTIMADO COM REPASSE": pagamento_repasse_apurado,
                "TOTAL PAGO ESTIMADO COM CONTRAPARTIDA": float(pagamento_contrapartida_documental),
                "SALDO ESTIMADO DE REPASSE": saldo_repasse_apurado,
                "SALDO ESTIMADO DE CONTRAPARTIDA": saldo_contrapartida_apurado,
            }
        else:
            # Sem documentos potenciais identificados, preserva o rateio
            # percentual anterior, quando houver percentual confirmado.
            rateio_fontes = calcular_rateio_por_fonte(
                tc, contrapartida_financeira, total_repassado_obs, total_pago_para_rateio
            )

        # O pagamento atribuído ao repasse nunca pode superar o total
        # efetivamente depositado pelas OBs. Se o rateio produzir excedente,
        # a diferença é atribuída à contrapartida como fonte complementar
        # utilizada, ainda que não tenha sido identificada individualmente
        # nos documentos de liquidação.
        saldo_repasse_atual = numero(rateio_fontes.get("SALDO ESTIMADO DE REPASSE"))
        pago_repasse_atual = numero(rateio_fontes.get("TOTAL PAGO ESTIMADO COM REPASSE"))
        pago_contra_atual = numero(rateio_fontes.get("TOTAL PAGO ESTIMADO COM CONTRAPARTIDA"))
        contra_pactuada_atual = numero(contrapartida_financeira)

        if (
            pd.notna(saldo_repasse_atual) and saldo_repasse_atual < 0
            and pd.notna(pago_repasse_atual)
            and pd.notna(pago_contra_atual)
            and pd.notna(total_repassado_obs)
        ):
            excedente_repasse = round(abs(float(saldo_repasse_atual)), 2)
            pago_repasse_ajustado = max(
                0.0, min(float(pago_repasse_atual), float(total_repassado_obs))
            )
            diferenca_transferida = round(
                float(pago_repasse_atual) - pago_repasse_ajustado, 2
            )
            pago_contra_ajustado = round(
                float(pago_contra_atual) + diferenca_transferida, 2
            )
            rateio_fontes["TOTAL PAGO ESTIMADO COM REPASSE"] = pago_repasse_ajustado
            rateio_fontes["TOTAL PAGO ESTIMADO COM CONTRAPARTIDA"] = pago_contra_ajustado
            rateio_fontes["SALDO ESTIMADO DE REPASSE"] = 0.0
            rateio_fontes["SALDO ESTIMADO DE CONTRAPARTIDA"] = (
                round(float(contra_pactuada_atual) - pago_contra_ajustado, 2)
                if pd.notna(contra_pactuada_atual) else float("nan")
            )
            rateio_fontes["STATUS DO RATEIO POR FONTE"] = (
                str(rateio_fontes.get("STATUS DO RATEIO POR FONTE", ""))
                + " | Excedente do repasse realocado para contrapartida não individualizada"
            )

        if eh_controle_externo:
            pendente_pagamento = (
                externo_tc.get("PENDENTE PAGAMENTO BASE APOS GLOSAS EXTERNO", float("nan"))
                if externo_tc else float("nan")
            )
        else:
            pendente_pagamento = (
                total_medido - total_pago_considerado
                if pd.notna(total_medido) and pd.notna(total_pago_considerado)
                else float("nan")
            )
        # Saldos de pendência não podem ser negativos. Eventual excedente
        # de repasse ou pagamento não é apresentado como pendência.
        if pd.notna(pendente_pagamento):
            pendente_pagamento = max(0.0, float(pendente_pagamento))

        # Para contratos comuns, a necessidade de novo repasse parte do valor
        # efetivamente pendente de pagamento. Aplica-se a participação do repasse
        # (99% para contrapartida de 1%; 99,85% para contrapartida de 0,15%) e
        # desconta-se eventual saldo de repasse ainda disponível.
        # Em controle externo, preserva-se a apuração específica da medição-base:
        # as OBs destinadas a reajustes não podem ser confundidas com cobertura
        # das medições-base, e as glosas já são abatidas no cálculo original.
        if not eh_controle_externo:
            percentual_contra_cobertura = percentual_contrapartida_para_cobertura(
                tc, contrapartida_financeira
            )
            saldo_repasse_disponivel = numero(
                rateio_fontes.get("SALDO ESTIMADO DE REPASSE")
            )
            if (
                pd.notna(pendente_pagamento)
                and pd.notna(percentual_contra_cobertura)
                and pd.notna(saldo_repasse_disponivel)
            ):
                percentual_repasse_cobertura = max(
                    0.0, 100.0 - float(percentual_contra_cobertura)
                )
                necessidade_repasse_bruta = (
                    float(pendente_pagamento) * percentual_repasse_cobertura / 100.0
                )
                pendente_repassar = round(
                    max(
                        0.0,
                        necessidade_repasse_bruta - max(0.0, float(saldo_repasse_disponivel)),
                    ),
                    2,
                )
            else:
                pendente_repassar = float("nan")

        # Reajuste é uma parcela financeira e não representa avanço físico.
        # Por isso, a execução física usa somente o acumulado base da obra.
        base_para_execucao_fisica = (
            total_medido_base if pd.notna(total_medido_base) else total_medido
        )
        execucao_fisica = (
            base_para_execucao_fisica / total_obra * 100
            if pd.notna(base_para_execucao_fisica) and pd.notna(total_obra) and total_obra > 0
            else float("nan")
        )
        execucao_documental = (
            total_pago_considerado / total_obra * 100
            if pd.notna(total_pago_considerado) and pd.notna(total_obra) and total_obra > 0
            else float("nan")
        )

        linhas.append({
            COLUNA_TC: tc,
            "MUNICÍPIO": municipio,
            "NOME": texto(instrumento.get("NOME")),
            "OBJETO": (
                texto(instrumento.get("OBJETO DO INSTRUMENTO"))
                or texto(instrumento.get("OBJETO CONVÊNIO"))
            ),
            "VALOR GLOBAL": numero(instrumento.get("VALOR GLOBAL")),
            "VALOR DE REPASSE": repasse_pactuado,
            "VALOR DA CONTRAPARTIDA": valor_contrapartida,
            "CONTRAPARTIDA FINANCEIRA PACTUADA": contrapartida_financeira,
            "CONTRAPARTIDA BENS E SERVIÇOS": contrapartida_bens_servicos,
            "TOTAL EMPENHADO": total_empenhado,
            "SALDO A EMPENHAR": saldo_empenhar,
            "TOTAL REPASSADO (SOMA DAS OBs)": total_repassado_obs,
            "TOTAL REPASSADO PARA MEDIÇÃO-BASE": total_repassado_para_medicao_base,
            "TOTAL OBs EXTRAÍDAS": total_obs_todas,
            "OBs AGUARDANDO EMISSÃO": total_obs_pendentes,
            "VALOR DESEMBOLSADO GERCOMP": valor_gercomp,
            "DIFERENÇA OBs X GERCOMP": diferenca_gercomp,
            "TOTAL MEDIDO BASE": total_medido_base,
            "TOTAL MEDIDO": total_medido,
            "TOTAL GLOSADO": total_glosado_externo,
            "VALOR DEVIDO APÓS GLOSAS": total_devido_apos_glosas_externo,
            "ORIGEM DAS MEDIÇÕES": origem_medicao,
            "SUBMETAS EXTERNAS CONSIDERADAS": quantidade_submetas_externas,
            "PENDENTE DE REPASSE (MEDIDO - OBs)": pendente_repassar,
            "TOTAL PAGO (BASE DOCUMENTAL)": total_pago_documental,
            "TOTAL PAGO BASE EXTERNO": total_pago_base_externo,
            "TOTAL PAGO (CONSIDERADO)": total_pago_considerado,
            "TOTAL CONTRAPARTIDA POTENCIAL EM DOCUMENTOS": float(pagamento_contrapartida_documental),
            **rateio_fontes,
            "TOTAL REAJUSTES EXTERNO": total_reajuste_medid,
            "TOTAL REAJUSTES PAGOS EXTERNO": total_pago_reajuste_externo,
            "TOTAL REAJUSTES PENDENTES EXTERNO": reajuste_pendente_externo,
            "PAGAMENTO BASE INCOMPLETO": pagamento_base_incompleto,
            "PAGAMENTO REAJUSTE INCOMPLETO": pagamento_reajuste_incompleto,
            "DETALHE PAGAMENTO BASE": detalhe_pagamento_base,
            "DETALHE PAGAMENTO REAJUSTE": detalhe_pagamento_reajuste,
            "PENDENTE DE PAGAMENTO (MEDIDO - DOCUMENTOS)": pendente_pagamento,
            "VALOR TOTAL DA OBRA": total_obra,
            "EXECUÇÃO FÍSICA (%)": execucao_fisica,
            "EXECUÇÃO FINANCEIRA (PAGO/DOCUMENTADO) (%)": execucao_documental,
            "FORMA DE APURAÇÃO DO PAGO": (
                "Status da medição + pagamento parcial — reajustes não incluídos"
                if eh_controle_externo else "Valor original dos documentos de liquidação"
            ),
            "STATUS DA EXTRAÇÃO": texto(instrumento.get("STATUS DA EXTRAÇÃO")),
            "STATUS EMPENHOS": texto(instrumento.get("STATUS EMPENHOS")),
            "STATUS OBS": texto(instrumento.get("STATUS OBS")),
            "STATUS MEDIÇÕES": texto(instrumento.get("STATUS MEDIÇÕES")),
            "STATUS DOCUMENTOS DE LIQUIDAÇÃO": texto(
                instrumento.get("STATUS DOCUMENTOS DE LIQUIDAÇÃO")
            ),
        })
    return pd.DataFrame(linhas)


def construir_oportunidades_pagamento(indicadores):
    """Identifica TCs com medição pendente e saldo estimado de repasse disponível.

    A classificação compara o saldo atual de repasse com a parcela de repasse
    necessária para pagar as medições pendentes. A capacidade estimada converte
    o saldo de repasse em valor total de medição, respeitando a participação do
    repasse (100%, 99% ou 99,85%). Não confirma disponibilidade de contrapartida.
    """
    if indicadores is None or indicadores.empty:
        return pd.DataFrame()

    linhas = []
    for _, linha in indicadores.iterrows():
        tc = texto(linha.get(COLUNA_TC, ""))
        pendente = numero(linha.get("PENDENTE DE PAGAMENTO (MEDIDO - DOCUMENTOS)"))
        saldo_repasse = numero(linha.get("SALDO ESTIMADO DE REPASSE"))
        contrapartida = numero(linha.get("CONTRAPARTIDA FINANCEIRA PACTUADA"))

        # Arredonda para centavos e ignora oportunidades inferiores ao limite
        # mínimo gerencial de R$ 1.000,00, tanto para a medição pendente quanto
        # para o saldo estimado de repasse disponível.
        if not pd.isna(pendente):
            pendente = round(float(pendente), 2)
        if not pd.isna(saldo_repasse):
            saldo_repasse = round(float(saldo_repasse), 2)

        # Só classifica oportunidades materialmente relevantes, com pelo menos
        # R$ 1.000,00 de medição pendente e R$ 1.000,00 de saldo estimado de repasse.
        if (
            pd.isna(pendente)
            or pd.isna(saldo_repasse)
            or pendente < LIMITE_MINIMO_OPORTUNIDADE_PAGAMENTO
            or saldo_repasse < LIMITE_MINIMO_OPORTUNIDADE_PAGAMENTO
        ):
            continue

        percentual_contra = percentual_contrapartida_para_cobertura(tc, contrapartida)
        if pd.isna(percentual_contra):
            continue
        percentual_repasse = max(0.0, 100.0 - float(percentual_contra)) / 100.0
        if percentual_repasse <= 0:
            continue

        repasse_necessario = round(float(pendente) * percentual_repasse, 2)
        if repasse_necessario <= 0:
            continue

        saldo_disponivel = max(0.0, float(saldo_repasse))
        capacidade_pagamento = min(float(pendente), saldo_disponivel / percentual_repasse)
        capacidade_pagamento = round(max(0.0, capacidade_pagamento), 2)
        cobertura = min(100.0, saldo_disponivel / repasse_necessario * 100.0)
        situacao = "INTEGRAL" if saldo_disponivel + 0.01 >= repasse_necessario else "PARCIAL"

        linhas.append({
            "SITUAÇÃO": situacao,
            "ORDEM SITUAÇÃO": 0 if situacao == "INTEGRAL" else 1,
            "MUNICÍPIO": texto(linha.get("MUNICÍPIO", "")),
            COLUNA_TC: tc,
            "NOME": texto(linha.get("NOME", "")),
            "MEDIÇÃO A PAGAR": round(float(pendente), 2),
            "REPASSE NECESSÁRIO PARA QUITAR PENDÊNCIAS": repasse_necessario,
            "SALDO DE REPASSE DISPONÍVEL": round(saldo_disponivel, 2),
            "CAPACIDADE ESTIMADA DE PAGAMENTO": capacidade_pagamento,
            "COBERTURA DO REPASSE (%)": round(cobertura, 2),
            "SALDO DE REPASSE A COMPLEMENTAR": round(max(0.0, repasse_necessario - saldo_disponivel), 2),
        })

    if not linhas:
        return pd.DataFrame()
    resultado = pd.DataFrame(linhas)
    return resultado.sort_values(
        ["ORDEM SITUAÇÃO", "CAPACIDADE ESTIMADA DE PAGAMENTO"],
        ascending=[True, False],
    ).drop(columns=["ORDEM SITUAÇÃO"]).reset_index(drop=True)


def estilizar_oportunidades_pagamento(df):
    """Aplica destaque verde para quitação integral e amarelo para parcial."""
    if df is None or df.empty:
        return df

    def cor_linha(linha):
        if linha.get("SITUAÇÃO") == "INTEGRAL":
            estilo = "background-color: #dcfce7; color: #14532d;"
        else:
            estilo = "background-color: #fef3c7; color: #78350f;"
        return [estilo] * len(linha)

    colunas_moeda = [
        "MEDIÇÃO A PAGAR",
        "SALDO DE REPASSE DISPONÍVEL",
        "REPASSE NECESSÁRIO PARA QUITAR PENDÊNCIAS",
        "CAPACIDADE ESTIMADA DE PAGAMENTO",
        "SALDO DE REPASSE A COMPLEMENTAR",
    ]
    formatos = {c: moeda for c in colunas_moeda if c in df.columns}
    if "COBERTURA DO REPASSE (%)" in df.columns:
        formatos["COBERTURA DO REPASSE (%)"] = lambda v: f"{numero(v):.1f}%".replace(".", ",")
    return df.style.apply(cor_linha, axis=1).format(formatos, na_rep="Não apurado")


def data_mais_recente(df, coluna):
    if df.empty or coluna not in df.columns:
        return ""
    datas = pd.to_datetime(df[coluna], dayfirst=True, errors="coerce").dropna()
    return datas.max().strftime("%d/%m/%Y às %H:%M") if not datas.empty else ""



def coluna_existente(df, opcoes):
    """Retorna o nome da primeira coluna disponível entre aliases conhecidos."""
    por_chave = {chave(c): c for c in df.columns}
    for opcao in opcoes:
        nome = por_chave.get(chave(opcao))
        if nome:
            return nome
    return None


def padronizar_colunas_medicao_externa(df):
    """Unifica cabeçalhos equivalentes de XLSX de controle e CSV do TransfereGov."""
    if df is None or df.empty:
        return pd.DataFrame() if df is None else df.copy()

    resultado = df.copy()
    resultado.columns = [str(c).replace("\ufeff", "").strip() for c in resultado.columns]

    aliases = {
        COLUNA_TC: [COLUNA_TC, "TC_REF", "Nº TC", "INSTRUMENTO"],
        "VALOR MEDIDO NO PERÍODO (R$)": [
            "VALOR MEDIDO NO PERÍODO (R$)",
            "EMPRESA - PERÍODO (R$)",
            "VALOR DA MEDIÇÃO (R$)",
        ],
        "VALOR MEDIDO ACUMULADO VALIDADO (R$)": [
            "VALOR MEDIDO ACUMULADO VALIDADO (R$)",
            "EMPRESA - ACUMULADO (R$)",
            "VALOR ACUMULADO MEDIDO (R$)",
            "VALOR MEDIDO ACUMULADO (R$)",
            "ACUMULADO MEDIDO (R$)",
        ],
    }

    for canonica, opcoes in aliases.items():
        colunas = []
        for opcao in opcoes:
            encontrada = coluna_existente(resultado, [opcao])
            if encontrada and encontrada not in colunas:
                colunas.append(encontrada)
        if not colunas:
            continue

        combinado = resultado[colunas[0]].copy()
        for coluna in colunas[1:]:
            vazio = combinado.isna() | combinado.astype(str).str.strip().eq("")
            combinado = combinado.where(~vazio, resultado[coluna])
        resultado[canonica] = combinado

    return resultado



def preparar_medicoes_para_triagem(dados, instrumentos, medicoes_externas):
    """
    Monta uma base única para a triagem de contrapartida:
    - instrumentos com STATUS MEDIÇÕES = controle externo: MEDICOES_EXTERNAS;
    - demais instrumentos: registros MEDIÇÃO extraídos do TransfereGov.

    A seleção é feita por TC, sem misturar fontes para o mesmo instrumento.
    """
    partes = []

    # Medições nativas extraídas pelo robô.
    if dados is not None and not dados.empty and COLUNA_TIPO in dados.columns:
        internas = dados[dados[COLUNA_TIPO].map(chave).eq(chave("MEDIÇÃO"))].copy()
        if not internas.empty:
            internas = padronizar_colunas_medicao_externa(internas)
            if COLUNA_TC in internas.columns:
                partes.append(internas)

    # Medições externas já tratadas pelo painel.
    externas = (
        padronizar_colunas_medicao_externa(medicoes_externas)
        if medicoes_externas is not None and not medicoes_externas.empty
        else pd.DataFrame()
    )

    if COLUNA_TC not in instrumentos.columns:
        return pd.DataFrame()

    status_por_tc = {}
    for _, linha in instrumentos.iterrows():
        tc = texto(linha.get(COLUNA_TC))
        status_por_tc[tc] = chave(linha.get("STATUS MEDIÇÕES", ""))

    tcs_externos = {
        tc for tc, status in status_por_tc.items()
        if status == "controle externo"
    }

    selecionadas = []

    # Registros internos somente para TCs que NÃO usam controle externo.
    if partes:
        internas = pd.concat(partes, ignore_index=True, sort=False)
        internas[COLUNA_TC] = (
            internas[COLUNA_TC].astype("string")
            .str.replace(r"\.0$", "", regex=True).str.strip()
        )
        internas = internas[~internas[COLUNA_TC].isin(tcs_externos)].copy()
        if not internas.empty:
            selecionadas.append(internas)

    # Registros externos somente para TCs explicitamente marcados como controle externo.
    if not externas.empty and COLUNA_TC in externas.columns and tcs_externos:
        externas[COLUNA_TC] = (
            externas[COLUNA_TC].astype("string")
            .str.replace(r"\.0$", "", regex=True).str.strip()
        )
        externas = externas[externas[COLUNA_TC].isin(tcs_externos)].copy()
        if not externas.empty:
            selecionadas.append(externas)

    if not selecionadas:
        return pd.DataFrame()

    combinado = pd.concat(selecionadas, ignore_index=True, sort=False)
    combinado[COLUNA_TC] = (
        combinado[COLUNA_TC].astype("string")
        .str.replace(r"\.0$", "", regex=True).str.strip()
    )
    return combinado


def classificar_documentos_contrapartida(dados, instrumentos, medicoes_externas, limite=10000.0):
    """Identifica documentos que podem representar pagamento de contrapartida.

    A triagem só é executada para instrumentos com contrapartida financeira
    pactuada positiva e com medições externas válidas. Para evitar falso
    positivo, a presença de qualquer medição-base individual abaixo do limite
    bloqueia a classificação automática de documentos pequenos no TC inteiro.

    Os documentos classificados permanecem como POTENCIAIS: a regra é um
    indício gerencial, não uma confirmação contábil da fonte do pagamento.
    """
    resultado = dados.copy()
    col_classificacao = "CLASSIFICAÇÃO PAGAMENTO CONTRAPARTIDA"
    col_motivo = "MOTIVO DA CLASSIFICAÇÃO DA CONTRAPARTIDA"
    col_medicao_ref = "MEDIÇÃO DE REFERÊNCIA DA CONTRAPARTIDA"
    col_percentual = "PERCENTUAL IMPLÍCITO DOCUMENTO/MEDIÇÃO (%)"
    col_valor_potencial = "VALOR POTENCIAL DE CONTRAPARTIDA (R$)"

    # As colunas ficam disponíveis na aba documental, mas a triagem pesada só
    # é executada para instrumentos elegíveis.
    resultado[col_classificacao] = ""
    resultado[col_motivo] = ""
    resultado[col_medicao_ref] = ""
    resultado[col_percentual] = float("nan")
    resultado[col_valor_potencial] = float("nan")

    resumo = {}
    if resultado.empty or instrumentos.empty:
        return resultado, resumo

    if COLUNA_TC not in instrumentos.columns or COLUNA_TC not in resultado.columns:
        return resultado, resumo

    tipo_documento = resultado.get(
        COLUNA_TIPO, pd.Series(index=resultado.index, dtype=object)
    ).map(chave).eq(chave("DOCUMENTO DE LIQUIDAÇÃO"))

    # Localiza as colunas uma única vez, sem percorrer registros de instrumentos
    # que não tenham contrapartida financeira pactuada.
    col_valor_medicao = coluna_existente(medicoes_externas, [
        "VALOR MEDIDO NO PERÍODO (R$)",
        "EMPRESA - PERÍODO (R$)",
        "VALOR DA MEDIÇÃO (R$)",
    ])
    col_num_medicao = coluna_existente(medicoes_externas, [
        "NÚMERO DA MEDIÇÃO", "Nº DA MEDIÇÃO", "NUMERO DA MEDICAO", "MEDIÇÃO"
    ])
    col_periodo = coluna_existente(medicoes_externas, [
        "PERÍODO DA MEDIÇÃO", "PERÍODO", "DATA DA MEDIÇÃO"
    ])

    # Sem o valor individual da medição, não há base para concluir que não
    # existem medições pequenas. A triagem fica suspensa por segurança.
    if not col_valor_medicao:
        return resultado, resumo

    # Converte os números de TC uma única vez em cada base.
    instrumentos_trabalho = instrumentos.copy()
    instrumentos_trabalho["_TC_TRIAGEM"] = (
        instrumentos_trabalho[COLUNA_TC].astype("string")
        .str.replace(r"\.0$", "", regex=True).str.strip()
    )
    resultado_tc = (
        resultado[COLUNA_TC].astype("string")
        .str.replace(r"\.0$", "", regex=True).str.strip()
    )

    # Só processa documentos com indicação confiável de que entram no universo
    # de pagamentos. Mantém compatibilidade com consolidados mais antigos.
    coluna_considerar = coluna_existente(resultado, ["CONSIDERAR NO TOTAL PAGO"])
    coluna_status = coluna_existente(resultado, ["STATUS DO DOCUMENTO"])
    coluna_bruto = coluna_existente(resultado, ["VALOR BRUTO DO DOCUMENTO (R$)"])
    coluna_valor_considerado = coluna_existente(resultado, [
        "VALOR CONSIDERADO NO TOTAL PAGO (R$)"
    ])
    coluna_valor_original = coluna_existente(resultado, [
        "VALOR ORIGINAL DO DOCUMENTO (R$)"
    ])

    for _, instrumento in instrumentos_trabalho.iterrows():
        tc = texto(instrumento.get("_TC_TRIAGEM"))
        if not tc:
            continue

        contrapartida = numero(instrumento.get("CONTRAPARTIDA FINANCEIRA"))
        if pd.isna(contrapartida) or contrapartida <= 0:
            # Não processa instrumentos sem contrapartida financeira registrada.
            continue

        documentos_idx = resultado.index[resultado_tc.eq(tc) & tipo_documento]
        if len(documentos_idx) == 0:
            resumo[tc] = {
                "STATUS": "SEM DOCUMENTOS",
                "MOTIVO": "Instrumento possui contrapartida financeira, mas não há documentos de liquidação extraídos.",
                "TOTAL POTENCIAL": 0.0,
                "QUANTIDADE POTENCIAL": 0,
            }
            continue

        medicoes_tc = filtrar_tc(medicoes_externas, tc)
        if medicoes_tc.empty:
            tcs_disponiveis = sorted(
                medicoes_externas[COLUNA_TC].dropna().astype(str).str.strip().unique().tolist()
            ) if COLUNA_TC in medicoes_externas.columns else []
            detalhe_fontes = (
                " Instrumentos encontrados nos arquivos carregados: "
                + ", ".join(tcs_disponiveis[:12])
                + ("…" if len(tcs_disponiveis) > 12 else ".")
                if tcs_disponiveis else
                " Nenhum número de instrumento foi identificado na fonte carregada."
            )
            resumo[tc] = {
                "STATUS": "NÃO PROCESSADA",
                "MOTIVO": (
                    "Não foram localizadas medições válidas na fonte correspondente ao instrumento."
                    + detalhe_fontes
                ),
                "TOTAL POTENCIAL": 0.0,
                "QUANTIDADE POTENCIAL": 0,
            }
            continue

        # Considera somente linhas que efetivamente identificam uma medição.
        if col_num_medicao:
            numeros = medicoes_tc[col_num_medicao].map(texto)
            medicoes_validas = medicoes_tc[numeros.ne("")].copy()
        else:
            medicoes_validas = medicoes_tc.copy()

        if medicoes_validas.empty:
            resumo[tc] = {
                "STATUS": "NÃO PROCESSADA",
                "MOTIVO": "A planilha externa não contém números de medição suficientes para validar o quadro.",
                "TOTAL POTENCIAL": 0.0,
                "QUANTIDADE POTENCIAL": 0,
            }
            continue

        valores_medicoes = medicoes_validas[col_valor_medicao].apply(numero)
        # Qualquer medição sem valor impede afirmar que não existe medição abaixo
        # de R$ 10 mil. Valores iguais a zero também são tratados como não válidos.
        medicao_sem_valor = valores_medicoes.isna().any()
        valores_positivos = valores_medicoes[valores_medicoes.gt(0)]
        if valores_positivos.empty or medicao_sem_valor:
            motivo_bloqueio = (
                "Há medições sem valor individual preenchido; não é possível excluir a existência de medição abaixo de R$ 10 mil."
                if medicao_sem_valor else
                "Não há valores individuais positivos de medição para realizar a comparação."
            )
            status_triagem = "NÃO PROCESSADA"
            tem_medicao_pequena = False
        else:
            pequenas = valores_positivos[ valores_positivos.lt(limite) ]
            tem_medicao_pequena = not pequenas.empty
            motivo_bloqueio = (
                f"Há {len(pequenas)} medição(ões) com valor inferior a R$ {limite:,.2f}; os documentos pequenos não serão classificados automaticamente."
                if tem_medicao_pequena else ""
            )
            status_triagem = "CONCLUÍDA"

        # Percentual configurado é usado apenas como verificação complementar.
        # A ausência de taxa específica não impede marcar o documento como potencial.
        percentual_configurado = PERCENTUAIS_CONTRAPARTIDA_POR_TC.get(tc, 1.01)
        total_potencial = 0.0
        quantidade_potencial = 0

        for idx in documentos_idx:
            linha_doc = resultado.loc[idx]

            if coluna_considerar:
                elegivel = chave(linha_doc.get(coluna_considerar)) in {"sim", "s", "true", "1"}
                # Reconfere os critérios objetivos usados pelo painel para o total
                # pago: documento ATIVO e valor bruto positivo, quando disponíveis.
                if coluna_status:
                    elegivel = elegivel and chave(linha_doc.get(coluna_status)) == "ativo"
                if coluna_bruto:
                    bruto = numero(linha_doc.get(coluna_bruto))
                    elegivel = elegivel and pd.notna(bruto) and bruto > 0
            else:
                status_ativo = chave(linha_doc.get(coluna_status)) == "ativo" if coluna_status else False
                bruto = numero(linha_doc.get(coluna_bruto)) if coluna_bruto else float("nan")
                elegivel = status_ativo and pd.notna(bruto) and bruto > 0

            if not elegivel:
                resultado.at[idx, col_classificacao] = "FORA DO TOTAL PAGO"
                resultado.at[idx, col_motivo] = "Documento não está marcado como elegível para o total pago."
                continue

            valor_doc = (
                numero(linha_doc.get(coluna_valor_considerado))
                if coluna_valor_considerado else float("nan")
            )
            if pd.isna(valor_doc) and coluna_valor_original:
                valor_doc = numero(linha_doc.get(coluna_valor_original))

            if pd.isna(valor_doc) or valor_doc <= 0:
                resultado.at[idx, col_classificacao] = "NÃO CLASSIFICADO"
                resultado.at[idx, col_motivo] = "Documento elegível sem valor de pagamento válido."
                continue

            if valor_doc >= limite:
                resultado.at[idx, col_classificacao] = "NÃO CLASSIFICADO"
                resultado.at[idx, col_motivo] = f"Valor igual ou superior a R$ {limite:,.2f}."
                continue

            if status_triagem == "NÃO PROCESSADA":
                resultado.at[idx, col_classificacao] = "NÃO CLASSIFICADO"
                resultado.at[idx, col_motivo] = motivo_bloqueio
                continue

            if tem_medicao_pequena:
                resultado.at[idx, col_classificacao] = "NÃO CLASSIFICADO"
                resultado.at[idx, col_motivo] = motivo_bloqueio
                continue

            # Não há medição-base inferior a R$ 10 mil: o documento é potencial.
            total_potencial += float(valor_doc)
            quantidade_potencial += 1
            resultado.at[idx, col_valor_potencial] = float(valor_doc)

            medicao_referencia = ""
            percentual_implicito = float("nan")
            motivo = (
                "Documento inferior a R$ 10 mil e nenhuma medição-base individual do TC abaixo desse limite. "
                "Classificação potencial; exige validação documental."
            )
            classificacao = "POTENCIAL CONTRAPARTIDA — SEM CORRESPONDÊNCIA PERCENTUAL"

            if percentual_configurado is not None and pd.notna(percentual_configurado):
                correspondencias = []
                for med_idx, valor_medicao in valores_medicoes.items():
                    if pd.isna(valor_medicao) or valor_medicao <= 0:
                        continue
                    esperado = float(valor_medicao) * float(percentual_configurado) / 100.0
                    diferenca = abs(float(valor_doc) - esperado)
                    # 0,02 ponto percentual acomoda pequenas diferenças de
                    # arredondamento e variações entre 1,00% e 1,01% observadas.
                    tolerancia = max(0.50, float(valor_medicao) * 0.0002)
                    if diferenca <= tolerancia:
                        numero_medicao = texto(medicoes_validas.loc[med_idx].get(col_num_medicao)) if col_num_medicao else ""
                        periodo = texto(medicoes_validas.loc[med_idx].get(col_periodo)) if col_periodo else ""
                        correspondencias.append((diferenca, valor_medicao, numero_medicao, periodo))

                if correspondencias:
                    classificacao = "POTENCIAL CONTRAPARTIDA — CORRESPONDÊNCIA PERCENTUAL"
                    if len(correspondencias) == 1:
                        _, valor_medicao_ref, numero_ref, periodo_ref = correspondencias[0]
                        percentual_implicito = float(valor_doc) / float(valor_medicao_ref) * 100.0
                        identificacao = f"Medição {numero_ref}" if numero_ref else "Medição correspondente"
                        if periodo_ref:
                            identificacao += f" — {periodo_ref}"
                        medicao_referencia = identificacao
                        detalhe_correspondencia = (
                            f"Correspondência única com {identificacao.lower()}; percentual implícito: "
                            f"{percentual_implicito:.4f}%."
                        )
                    else:
                        medicao_referencia = f"{len(correspondencias)} medições compatíveis; vínculo individual não determinado"
                        detalhe_correspondencia = (
                            f"Foram encontradas {len(correspondencias)} medições compatíveis com "
                            f"{percentual_configurado:.2f}%; não foi atribuído um número de medição específico."
                        )
                    motivo = (
                        f"Documento inferior a R$ {limite:,.2f}; não há medições-base abaixo desse limite. "
                        f"{detalhe_correspondencia} Classificação potencial, não confirmação contábil."
                    )
            else:
                motivo = (
                    "Documento inferior a R$ 10 mil e nenhuma medição-base individual do TC abaixo desse limite. "
                    "Não há percentual configurado para confirmação complementar; classificação potencial."
                )

            resultado.at[idx, col_classificacao] = classificacao
            resultado.at[idx, col_motivo] = motivo
            resultado.at[idx, col_medicao_ref] = medicao_referencia
            resultado.at[idx, col_percentual] = percentual_implicito

        resumo[tc] = {
            "STATUS": (
                "BLOQUEADA — MEDIÇÃO ABAIXO DE R$ 10 MIL"
                if status_triagem == "CONCLUÍDA" and tem_medicao_pequena
                else status_triagem
            ),
            "MOTIVO": motivo_bloqueio or (
                "Nenhuma medição-base individual abaixo de R$ 10 mil. Documentos elegíveis inferiores a esse valor foram marcados como potenciais."
            ),
            "TOTAL POTENCIAL": round(total_potencial, 2),
            "QUANTIDADE POTENCIAL": quantidade_potencial,
        }

    return resultado, resumo

def preparar_medicoes_externas(planilhas):
    """
    Lê os dados manuais dos convênios com controle externo.
    A medição-base e os reajustes são apurados separadamente:
    reajustes nunca compõem TOTAL MEDIDO nem o pagamento da medição-base.
    """
    if not planilhas or "MEDICOES_EXTERNAS" not in planilhas:
        raise ValueError("A aba 'MEDICOES_EXTERNAS' não foi encontrada.")

    medicoes = planilhas["MEDICOES_EXTERNAS"].copy()
    cadastro = planilhas.get("CADASTRO_CONVENIOS", pd.DataFrame()).copy()
    medicoes.columns = [str(c).strip() for c in medicoes.columns]
    cadastro.columns = [str(c).strip() for c in cadastro.columns]

    tc_col = coluna_existente(medicoes, [COLUNA_TC, "TC_REF", "Nº TC", "INSTRUMENTO"])
    if not tc_col:
        raise ValueError("A aba MEDICOES_EXTERNAS não contém a coluna do número do instrumento.")

    medicoes[COLUNA_TC] = (
        medicoes[tc_col].astype("string")
        .str.replace(r"\.0$", "", regex=True).str.strip()
    )
    medicoes = medicoes[
        medicoes[COLUNA_TC].notna() & (medicoes[COLUNA_TC] != "")
    ].copy()
    if medicoes.empty:
        return medicoes, cadastro, {}, {}

    acumulado_col = coluna_existente(medicoes, [
        "VALOR MEDIDO ACUMULADO VALIDADO (R$)",
        "EMPRESA - ACUMULADO (R$)",
        "VALOR ACUMULADO MEDIDO (R$)",
        "VALOR MEDIDO ACUMULADO (R$)",
        "ACUMULADO MEDIDO (R$)",
    ])
    if not acumulado_col:
        raise ValueError("Não encontrei a coluna de valor medido acumulado na aba MEDICOES_EXTERNAS.")

    med_num_col = coluna_existente(medicoes, [
        "NÚMERO DA MEDIÇÃO", "Nº DA MEDIÇÃO", "NUMERO DA MEDICAO", "MEDIÇÃO"
    ])
    med_data_col = coluna_existente(medicoes, [
        "DATA DA MEDIÇÃO", "DATA DE REFERÊNCIA", "DATA"
    ])
    vigente_col = coluna_existente(medicoes, [
        "MEDIÇÃO VIGENTE? (SIM/NÃO)", "MEDIÇÃO VIGENTE? (AUTOMÁTICO)",
        "MEDIÇÃO VIGENTE", "VIGENTE?", "É A ÚLTIMA MEDIÇÃO?"
    ])

    grupos = [COLUNA_TC]
    for opcoes in [
        ["CTEF / CONTRATO", "CTEF", "CONTRATO"],
        ["LOTE"],
        ["SUBMETA / OBJETO", "SUBMETA", "OBJETO DA SUBMETA"],
    ]:
        coluna = coluna_existente(medicoes, opcoes)
        if coluna and coluna not in grupos:
            grupos.append(coluna)

    medicoes["_ORDEM_LINHA_PAINEL"] = range(len(medicoes))
    medicoes["_ACUMULADO_NUM_PAINEL"] = medicoes[acumulado_col].apply(numero)

    if vigente_col:
        flag = medicoes[vigente_col].map(chave)
        consideradas = medicoes[
            flag.isin({"sim", "s", "true", "1", "vigente", "atual"})
        ].copy()
        if not consideradas.empty:
            if med_num_col:
                consideradas["_ORDEM_MEDICAO_PAINEL"] = pd.to_numeric(
                    consideradas[med_num_col].astype(str).str.extract(r"(\d+)")[0],
                    errors="coerce",
                )
                consideradas.sort_values(
                    ["_ORDEM_MEDICAO_PAINEL", "_ORDEM_LINHA_PAINEL"],
                    inplace=True,
                )
            else:
                consideradas.sort_values("_ORDEM_LINHA_PAINEL", inplace=True)
            consideradas = consideradas.drop_duplicates(subset=grupos, keep="last")
    else:
        consideradas = medicoes.copy()
        if med_num_col:
            consideradas["_ORDEM_MEDICAO_PAINEL"] = pd.to_numeric(
                consideradas[med_num_col].astype(str).str.extract(r"(\d+)")[0],
                errors="coerce",
            )
        else:
            consideradas["_ORDEM_MEDICAO_PAINEL"] = float("nan")
        if med_data_col:
            consideradas["_DATA_MEDICAO_PAINEL"] = pd.to_datetime(
                consideradas[med_data_col], dayfirst=True, errors="coerce"
            )
        else:
            consideradas["_DATA_MEDICAO_PAINEL"] = pd.NaT
        consideradas.sort_values(
            ["_ORDEM_MEDICAO_PAINEL", "_DATA_MEDICAO_PAINEL", "_ORDEM_LINHA_PAINEL"],
            inplace=True, na_position="first",
        )
        consideradas = consideradas.drop_duplicates(subset=grupos, keep="last")

    valor_periodo_col = coluna_existente(medicoes, [
        "VALOR MEDIDO NO PERÍODO (R$)", "EMPRESA - PERÍODO (R$)", "VALOR DA MEDIÇÃO (R$)"
    ])
    pagamento_parcial_col = coluna_existente(medicoes, [
        "PAGAMENTO PARCIAL (R$)", "PAGAMENTO PARCIAL",
        "VALOR PAGO PARCIALMENTE (R$)"
    ])
    glosa_col = coluna_existente(medicoes, [
        "GLOSAS (R$)", "GLOSA (R$)", "VALOR GLOSADO (R$)",
        "VALOR DAS GLOSAS (R$)", "GLOSAS"
    ])
    status_medicao_col = coluna_existente(medicoes, [
        "SITUAÇÃO DA MEDIÇÃO", "STATUS DA MEDIÇÃO", "SITUACAO MEDICAO"
    ])
    reajuste_col = coluna_existente(medicoes, [
        "MEDIÇÃO REAJUSTE", "MEDIÇÃO DE REAJUSTE (R$)", "VALOR DO REAJUSTE (R$)"
    ])
    status_reajuste_col = coluna_existente(medicoes, [
        "SITUAÇÃO REAJUSTE", "SITUAÇÃO DA MEDIÇÃO DE REAJUSTE",
        "STATUS REAJUSTE", "STATUS DA MEDIÇÃO DE REAJUSTE"
    ])
    pagamento_parcial_reajuste_col = coluna_existente(medicoes, [
        "PAGAMENTO PARCIAL DO REAJUSTE (R$)",
        "PAGAMENTO PARCIAL REAJUSTE (R$)",
        "VALOR PAGO PARCIAL DO REAJUSTE (R$)",
    ])

    indices_considerados = set(consideradas["_ORDEM_LINHA_PAINEL"].tolist())
    medicoes["CONSIDERADA NO TOTAL ACUMULADO"] = [
        "SIM" if i in indices_considerados else "NÃO"
        for i in medicoes["_ORDEM_LINHA_PAINEL"].tolist()
    ]

    totais = {}
    medicoes["PAGO DA MEDIÇÃO CALCULADO (R$)"] = float("nan")
    medicoes["PAGO DO REAJUSTE CALCULADO (R$)"] = float("nan")
    medicoes["REAJUSTE PENDENTE CALCULADO (R$)"] = float("nan")
    medicoes["CONFERÊNCIA DO PAGAMENTO BASE"] = "NÃO APURADO"
    medicoes["CONFERÊNCIA DO PAGAMENTO DO REAJUSTE"] = "NÃO APURADO"

    for tc, grupo_considerado in consideradas.groupby(COLUNA_TC, dropna=False):
        tc = str(tc)
        grupo = medicoes[medicoes[COLUNA_TC].astype(str) == tc].copy()
        valores_base = grupo_considerado["_ACUMULADO_NUM_PAINEL"].dropna()
        total_medido_base = (
            float(valores_base.sum()) if not valores_base.empty else float("nan")
        )

        total_reajustes = 0.0
        total_reajustes_pago = 0.0
        total_reajustes_pendente = 0.0
        reajuste_incompleto = []
        pagamento_base_incompleto = []
        pago_base = 0.0
        total_glosado = (
            float(grupo[glosa_col].apply(numero).fillna(0).sum())
            if glosa_col else 0.0
        )
        detalhes_pagos_base = []
        detalhes_pagos_reajuste = []
        detalhes_pendentes_reajuste = []

        for indice, linha in grupo.iterrows():
            # Pagamento da medição-base, mantido independente do reajuste.
            status_base = chave(linha.get(status_medicao_col)) if status_medicao_col else ""
            valor_periodo = numero(linha.get(valor_periodo_col)) if valor_periodo_col else float("nan")
            parcial_base = (
                numero(linha.get(pagamento_parcial_col))
                if pagamento_parcial_col else float("nan")
            )
            glosa_linha = (
                numero(linha.get(glosa_col)) if glosa_col else 0.0
            )
            if pd.isna(glosa_linha):
                glosa_linha = 0.0
            devido_linha = (
                max(float(valor_periodo) - float(glosa_linha), 0.0)
                if pd.notna(valor_periodo) else float("nan")
            )
            pago_base_linha = float("nan")
            conf_base = "OK"

            if pd.isna(valor_periodo) or valor_periodo == 0:
                pago_base_linha = 0.0
            elif status_base == "pago":
                # A glosa é descontada do valor da medição e não é considerada paga.
                pago_base_linha = devido_linha
            elif "parcial" in status_base:
                if pd.notna(parcial_base) and 0 <= parcial_base <= devido_linha:
                    pago_base_linha = float(parcial_base)
                else:
                    pagamento_base_incompleto.append(indice)
                    conf_base = "INFORMAR/CONFERIR PAGAMENTO PARCIAL"
            elif status_base in {"pendente", "nao pago", "nao paga"}:
                pago_base_linha = 0.0
            else:
                pagamento_base_incompleto.append(indice)
                conf_base = "STATUS DA MEDIÇÃO NÃO IDENTIFICADO"

            if pd.notna(pago_base_linha):
                pago_base += float(pago_base_linha)
                detalhes_pagos_base.append(pago_base_linha)

            # Reajuste é apurado em trilha separada e nunca entra no acumulado-base.
            valor_reajuste = numero(linha.get(reajuste_col)) if reajuste_col else float("nan")
            status_reajuste = chave(linha.get(status_reajuste_col)) if status_reajuste_col else ""
            parcial_reajuste = (
                numero(linha.get(pagamento_parcial_reajuste_col))
                if pagamento_parcial_reajuste_col else float("nan")
            )
            pago_reajuste_linha = float("nan")
            pendente_reajuste_linha = float("nan")
            conf_reajuste = "SEM REAJUSTE"

            if pd.isna(valor_reajuste) or valor_reajuste == 0:
                valor_reajuste = 0.0
                pago_reajuste_linha = 0.0
                pendente_reajuste_linha = 0.0
            else:
                total_reajustes += float(valor_reajuste)
                if status_reajuste == "pago":
                    pago_reajuste_linha = float(valor_reajuste)
                    pendente_reajuste_linha = 0.0
                    conf_reajuste = "PAGO"
                elif "parcial" in status_reajuste:
                    if pd.notna(parcial_reajuste) and 0 <= parcial_reajuste <= valor_reajuste:
                        pago_reajuste_linha = float(parcial_reajuste)
                        pendente_reajuste_linha = float(valor_reajuste) - float(parcial_reajuste)
                        conf_reajuste = "PAGAMENTO PARCIAL"
                    else:
                        reajuste_incompleto.append(indice)
                        conf_reajuste = "INFORMAR/CONFERIR PAGAMENTO PARCIAL"
                elif status_reajuste in {"pendente", "nao pago", "nao paga"}:
                    pago_reajuste_linha = 0.0
                    pendente_reajuste_linha = float(valor_reajuste)
                    conf_reajuste = "PENDENTE"
                else:
                    reajuste_incompleto.append(indice)
                    conf_reajuste = "STATUS DO REAJUSTE NÃO IDENTIFICADO"

            if pd.notna(pago_reajuste_linha):
                total_reajustes_pago += float(pago_reajuste_linha)
                detalhes_pagos_reajuste.append(pago_reajuste_linha)
            if pd.notna(pendente_reajuste_linha):
                total_reajustes_pendente += float(pendente_reajuste_linha)
                detalhes_pendentes_reajuste.append(pendente_reajuste_linha)

            medicoes.at[indice, "GLOSA CONSIDERADA (R$)"] = glosa_linha
            medicoes.at[indice, "VALOR DEVIDO APÓS GLOSA (R$)"] = devido_linha
            medicoes.at[indice, "PAGO DA MEDIÇÃO CALCULADO (R$)"] = pago_base_linha
            medicoes.at[indice, "PAGO DO REAJUSTE CALCULADO (R$)"] = pago_reajuste_linha
            medicoes.at[indice, "REAJUSTE PENDENTE CALCULADO (R$)"] = pendente_reajuste_linha
            medicoes.at[indice, "CONFERÊNCIA DO PAGAMENTO BASE"] = conf_base
            medicoes.at[indice, "CONFERÊNCIA DO PAGAMENTO DO REAJUSTE"] = conf_reajuste

        pagamento_base_incompleto_bool = bool(pagamento_base_incompleto)
        pagamento_reajuste_incompleto_bool = bool(reajuste_incompleto)
        total_devido_apos_glosas = max(total_medido_base - total_glosado, 0.0) if pd.notna(total_medido_base) else float("nan")
        pendente_pagamento_base = (
            float("nan") if pagamento_base_incompleto_bool
            else max(total_devido_apos_glosas - pago_base, 0.0)
            if pd.notna(total_devido_apos_glosas) else float("nan")
        )

        totais[tc] = {
            "TOTAL MEDIDO BASE EXTERNO": total_medido_base,
            "TOTAL MEDIDO EXTERNO": total_medido_base,
            "TOTAL GLOSADO EXTERNO": total_glosado,
            "TOTAL DEVIDO APOS GLOSAS EXTERNO": total_devido_apos_glosas,
            "PENDENTE PAGAMENTO BASE APOS GLOSAS EXTERNO": pendente_pagamento_base,
            "TOTAL REAJUSTES EXTERNO": total_reajustes,
            "TOTAL REAJUSTES PAGOS EXTERNO": (
                float("nan") if pagamento_reajuste_incompleto_bool else total_reajustes_pago
            ),
            "TOTAL REAJUSTES PENDENTES EXTERNO": (
                float("nan") if pagamento_reajuste_incompleto_bool else total_reajustes_pendente
            ),
            "TOTAL PAGO BASE EXTERNO": (
                float("nan") if pagamento_base_incompleto_bool else pago_base
            ),
            "PAGAMENTO BASE INCOMPLETO": pagamento_base_incompleto_bool,
            "PAGAMENTO REAJUSTE INCOMPLETO": pagamento_reajuste_incompleto_bool,
            "DETALHE PAGAMENTO BASE": (
                f"{len(pagamento_base_incompleto)} medição(ões) base sem status/valor parcial válido."
                if pagamento_base_incompleto_bool else "Pagamentos da medição-base apurados."
            ),
            "DETALHE PAGAMENTO REAJUSTE": (
                f"{len(reajuste_incompleto)} reajuste(s) sem status/valor parcial válido."
                if pagamento_reajuste_incompleto_bool else "Pagamentos dos reajustes apurados."
            ),
            "QUANTIDADE SUBMETAS VIGENTES": int(valores_base.shape[0]),
            "MEDICOES CONSIDERADAS": grupo_considerado.copy(),
            "MEDICOES DETALHADAS": grupo.copy(),
        }

    # Cadastro externo: município, nome e referência contratual.
    municipios = {}
    if not cadastro.empty:
        tc_cad = coluna_existente(cadastro, [COLUNA_TC, "TC_REF", "Nº TC", "INSTRUMENTO"])
        mun_col = coluna_existente(cadastro, ["MUNICÍPIO", "MUNICIPIO"])
        nome_col = coluna_existente(cadastro, [
            "NOME DO EMPREENDIMENTO", "NOME DO CONVÊNIO", "NOME"
        ])
        referencia_col = coluna_existente(cadastro, [
            "TOTAL CONTRATADO (R$)", "TOTAL CONTRATADO",
            "VALOR TOTAL REFERÊNCIA (R$)", "VALOR TOTAL DA OBRA (R$)"
        ])
        if tc_cad:
            cadastro[COLUNA_TC] = (
                cadastro[tc_cad].astype("string")
                .str.replace(r"\.0$", "", regex=True).str.strip()
            )
            for _, linha in cadastro.iterrows():
                tc = texto(linha.get(COLUNA_TC))
                if not tc:
                    continue
                municipios[tc] = {
                    "MUNICÍPIO": texto(linha.get(mun_col)) if mun_col else "",
                    "NOME DO EMPREENDIMENTO": texto(linha.get(nome_col)) if nome_col else "",
                    "VALOR TOTAL DA OBRA EXTERNA": (
                        numero(linha.get(referencia_col)) if referencia_col else float("nan")
                    ),
                }

    mun_med = coluna_existente(medicoes, [
        "MUNICÍPIO", "MUNICIPIO", "MUNICÍPIO (AUTOMÁTICO)"
    ])
    nome_med = coluna_existente(medicoes, [
        "EMPREENDIMENTO", "EMPREENDIMENTO (AUTOMÁTICO)", "NOME DO EMPREENDIMENTO"
    ])
    for tc, grupo in medicoes.groupby(COLUNA_TC, dropna=False):
        tc = str(tc)
        atual = municipios.setdefault(tc, {})
        if not atual.get("MUNICÍPIO") and mun_med:
            atual["MUNICÍPIO"] = texto(grupo.iloc[-1].get(mun_med))
        if not atual.get("NOME DO EMPREENDIMENTO") and nome_med:
            atual["NOME DO EMPREENDIMENTO"] = texto(grupo.iloc[-1].get(nome_med))

    medicoes.drop(
        columns=["_ORDEM_LINHA_PAINEL", "_ACUMULADO_NUM_PAINEL"],
        errors="ignore", inplace=True,
    )
    return medicoes, cadastro, totais, municipios


def extrair_municipio(instrumento, cadastro_externo=None, tc=""):
    """
    Identifica o município pelo cadastro externo ou pelo texto do instrumento.
    Aceita, entre outros, os formatos:
      - "... no município de Jaboatão dos Guararapes ..."
      - "... Petrolina/PE ..."
      - "... Petrolina/ Pernambuco ..."
      - "... bairro Centro, Bom Conselho/ Pernambuco ..."
    """
    if cadastro_externo and str(tc) in cadastro_externo:
        municipio = texto(cadastro_externo[str(tc)].get("MUNICÍPIO"))
        if municipio:
            return municipio

    campos = [
        texto(instrumento.get("OBJETO DO INSTRUMENTO")),
        texto(instrumento.get("OBJETO CONVÊNIO")),
        texto(instrumento.get("NOME")),
    ]

    padroes = [
        # Formato explícito "município de X" / "município X".
        r"munic[ií]pio\s+(?:de|do|da)?\s*([^,/().]+)",
        # Formatos "Petrolina/PE" e "Petrolina/Pernambuco",
        # inclusive quando o município aparece após uma vírgula.
        r"(?:^|[,;])\s*([A-Za-zÀ-ÿ][A-Za-zÀ-ÿ\s'-]*?)\s*/\s*(?:PE|PERNAMBUCO)\b",
        r"\bem\s+([A-Za-zÀ-ÿ][A-Za-zÀ-ÿ\s'-]*?)\s*/\s*(?:PE|PERNAMBUCO)\b",
        r"\bem\s+([A-Za-zÀ-ÿ][A-Za-zÀ-ÿ\s'-]*?)\s+em\s+PERNAMBUCO\b",
        r"\b([A-Za-zÀ-ÿ][A-Za-zÀ-ÿ\s'-]*?)\s*/\s*(?:PE|PERNAMBUCO)\b",
    ]

    import re
    for campo in campos:
        if not campo:
            continue

        for padrao in padroes:
            achado = re.search(padrao, campo, flags=re.IGNORECASE)
            if not achado:
                continue

            municipio = achado.group(1).strip(" ,;.-")
            municipio = re.sub(r"\s+", " ", municipio)
            if municipio and chave(municipio) not in {"pernambuco", "pe"}:
                return municipio

    return "Município não identificado"

def data_modificacao_excel(conteudo):
    """Lê a data de modificação gravada dentro do XLSX (metadado UTC).

    O mtime do sistema de arquivos não é confiável em hospedagem online: em
    deploys via Git, ele pode refletir o checkout do servidor, não o salvamento
    original do Excel pelo robô.
    """
    if not conteudo:
        return "Não disponível"
    try:
        from openpyxl import load_workbook
        wb = load_workbook(io.BytesIO(conteudo), read_only=True, data_only=True)
        modificacao = wb.properties.modified
        wb.close()
        if modificacao is None:
            return "Não disponível no metadado do Excel"
        # O openpyxl grava automaticamente o metadado "modified" em UTC,
        # mas remove a informação explícita de fuso (datetime naive).
        # Portanto, quando não houver tzinfo, interpretar como UTC antes de
        # converter para o horário de Recife. Interpretar como horário local
        # acrescentaria indevidamente três horas.
        if modificacao.tzinfo is None:
            modificacao = modificacao.replace(tzinfo=timezone.utc)
        local = modificacao.astimezone(FUSO_HORARIO_PAINEL)
        return local.strftime("%d/%m/%Y às %H:%M")
    except Exception:
        return "Não disponível no metadado do Excel"

def obter_primeiro_registro(df, tc):
    linhas = filtrar_tc(df, tc)
    return linhas.iloc[0] if not linhas.empty else pd.Series(dtype=object)


# =============================================================================
# CARREGAMENTO DO EXCEL
# =============================================================================
with st.sidebar:
    st.header("Fonte de dados")
    arquivo_upload = st.file_uploader(
        "Consolidado do robô (.xlsx)", type=["xlsx"], key="upload_consolidado"
    )
    arquivos_upload_medicoes = st.file_uploader(
        "Medições externas (.xlsx ou .csv)",
        type=["xlsx", "csv"],
        accept_multiple_files=True,
        key="upload_medicoes_externas",
        help=(
            "Aceita a planilha de controle externo (.xlsx) e exportações do quadro "
            "de medições do TransfereGov (.csv). Você pode carregar vários arquivos "
            "para cobrir instrumentos diferentes."
        ),
    )
    st.caption(
        "O painel lê o consolidado automático e, separadamente, os arquivos de "
        "medições externas. Para a triagem de contrapartida, carregue também o CSV "
        "de medições de cada instrumento que deseja analisar. Os arquivos originais "
        "não são modificados."
    )

    caminho_encontrado = next((p for p in CAMINHOS_PADRAO if p.exists()), None)
    caminho_medicoes_externas = next(
        (p for p in CAMINHOS_MEDICOES_EXTERNAS if p.exists()), None
    )

    if arquivo_upload is not None:
        bytes_excel = arquivo_upload.getvalue()
        nome_fonte = arquivo_upload.name
    elif caminho_encontrado:
        bytes_excel = caminho_encontrado.read_bytes()
        nome_fonte = str(caminho_encontrado)
    else:
        bytes_excel = None
        nome_fonte = ""

    fontes_medicoes_externas = []
    if arquivos_upload_medicoes:
        fontes_medicoes_externas = [
            (arquivo.getvalue(), arquivo.name) for arquivo in arquivos_upload_medicoes
        ]
    elif caminho_medicoes_externas:
        fontes_medicoes_externas = [
            (caminho_medicoes_externas.read_bytes(), caminho_medicoes_externas.name)
        ]
    nome_fonte_medicoes = ", ".join(nome for _, nome in fontes_medicoes_externas)

    if st.button("Atualizar leitura das planilhas", use_container_width=True):
        st.cache_data.clear()
        st.rerun()

if bytes_excel is None:
    st.warning(
        "Nenhuma planilha foi localizada automaticamente. Carregue o consolidado no menu lateral."
    )
    st.info(
        "Caminho esperado: pasta principal do projeto/03_RESULTADOS/"
        "consolidado_instrumentos_teste.xlsx"
    )
    st.stop()

try:
    planilhas = carregar_planilhas(bytes_excel)
    dados, instrumentos, controle, formato = preparar_fontes(planilhas)
except Exception as erro:
    st.error(f"Não foi possível ler a planilha: {erro}")
    st.stop()

if instrumentos.empty:
    st.warning("A planilha não contém instrumentos para exibição.")
    st.stop()

medicoes_externas = pd.DataFrame()
cadastro_medicoes_externas = pd.DataFrame()
resumo_medicoes_externas = {}
cadastro_externo = {}
erro_medicoes_externas = ""

fontes_medicoes_carregadas = []
if fontes_medicoes_externas:
    quadros_medicoes = []
    quadros_cadastro = []
    erros_fontes_medicoes = []

    for conteudo_fonte, nome_fonte in fontes_medicoes_externas:
        try:
            planilhas_fonte = carregar_planilhas_externas(conteudo_fonte, nome_fonte)
            quadro_fonte = planilhas_fonte.get("MEDICOES_EXTERNAS", pd.DataFrame())
            cadastro_fonte = planilhas_fonte.get("CADASTRO_CONVENIOS", pd.DataFrame())
            if not quadro_fonte.empty:
                quadros_medicoes.append(quadro_fonte)
                fontes_medicoes_carregadas.append(nome_fonte)
            if not cadastro_fonte.empty:
                quadros_cadastro.append(cadastro_fonte)
            if quadro_fonte.empty:
                erros_fontes_medicoes.append(
                    f"{nome_fonte}: não contém registros na aba/quadro de medições."
                )
        except Exception as erro:
            erros_fontes_medicoes.append(f"{nome_fonte}: {erro}")

    if quadros_medicoes:
        # Junta instrumentos de arquivos diferentes. Duplicatas exatamente iguais
        # são removidas; registros diferentes permanecem para auditoria.
        medicoes_agregadas = pd.concat(
            quadros_medicoes, ignore_index=True, sort=False
        )
        medicoes_agregadas = padronizar_colunas_medicao_externa(medicoes_agregadas)
        planilhas_externas_agregadas = {
            "MEDICOES_EXTERNAS": medicoes_agregadas.drop_duplicates().reset_index(drop=True),
            "CADASTRO_CONVENIOS": (
                pd.concat(quadros_cadastro, ignore_index=True, sort=False)
                .drop_duplicates()
                .reset_index(drop=True)
                if quadros_cadastro else pd.DataFrame()
            ),
        }
        try:
            (
                medicoes_externas,
                cadastro_medicoes_externas,
                resumo_medicoes_externas,
                cadastro_externo,
            ) = preparar_medicoes_externas(planilhas_externas_agregadas)
        except Exception as erro:
            erros_fontes_medicoes.append(f"Falha na consolidação das medições: {erro}")
            medicoes_externas = pd.DataFrame()
            resumo_medicoes_externas = {}
            cadastro_externo = {}

    if erros_fontes_medicoes:
        erro_medicoes_externas = " | ".join(erros_fontes_medicoes)
    if not quadros_medicoes and not erro_medicoes_externas:
        erro_medicoes_externas = (
            "Nenhum dos arquivos carregados apresentou linhas válidas de medições externas."
        )

# Triagem de possíveis pagamentos de contrapartida: somente instrumentos com
# contrapartida financeira pactuada positiva. A fonte de medição é selecionada
# por TC: TransfereGov para contratos comuns e planilha externa para controle externo.
medicoes_para_triagem = preparar_medicoes_para_triagem(
    dados, instrumentos, medicoes_externas
)
dados, resumo_triagem_contrapartida = classificar_documentos_contrapartida(
    dados, instrumentos, medicoes_para_triagem
)

indicadores = construir_indicadores(
    instrumentos,
    dados,
    resumo_externo=resumo_medicoes_externas,
    cadastro_externo=cadastro_externo,
    resumo_triagem_contrapartida=resumo_triagem_contrapartida,
)

if erro_medicoes_externas:
    if fontes_medicoes_carregadas:
        st.warning(
            "Alguns arquivos de medições externas não puderam ser carregados. "
            "As demais fontes válidas foram mantidas. "
            f"Fontes carregadas: {', '.join(fontes_medicoes_carregadas)}. "
            f"Detalhes: {erro_medicoes_externas}"
        )
    else:
        st.warning(
            "Não foi possível carregar os arquivos de medições externas. "
            f"Detalhes: {erro_medicoes_externas}"
        )
elif not fontes_medicoes_externas and (
    instrumentos.get("STATUS MEDIÇÕES", pd.Series(dtype=object))
    .fillna("").astype(str).map(chave).eq("controle externo").any()
):
    st.warning(
        "Há convênios com acompanhamento externo, mas o arquivo "
        "'medicoes_externas.xlsx' não foi localizado. Coloque-o em 03_RESULTADOS "
        "ou carregue-o no menu lateral."
    )

# =============================================================================
# CABEÇALHO
# =============================================================================
referencia_arquivo = data_modificacao_excel(bytes_excel)
data_extracao = data_mais_recente(controle, "DATA DA EXTRAÇÃO")

cab_esq, cab_dir = st.columns([3.3, 1.5], vertical_alignment="center")
with cab_esq:
    st.title("Painel Gerencial | TransfereGov")
    st.markdown(
        '<div class="subtitulo">Acompanhamento individual dos convênios, execução financeira, '
        'obras, medições e documentos de liquidação</div>',
        unsafe_allow_html=True,
    )
with cab_dir:
    linha_data = f"<strong>Última modificação registrada no Excel (horário de Recife)</strong><br>{referencia_arquivo}"
    if data_extracao:
        linha_data += (
            f"<br><span style='color:#aab4c2;font-size:.82rem'>"
            f"Última extração registrada pelo robô: {data_extracao}</span>"
        )
    st.markdown(
        f"""<div style="background:#202833;border:1px solid #64748b;
        border-left:5px solid #38bdf8;border-radius:9px;padding:12px 15px;
        text-align:right;color:#f8fafc;font-size:.92rem;line-height:1.55;">
        {linha_data}</div>""",
        unsafe_allow_html=True,
    )

with st.sidebar:
    st.caption(f"Fonte principal: {Path(nome_fonte).name}")
    st.caption(f"Formato identificado: {formato}")
    st.caption(f"Convênios carregados: {instrumentos[COLUNA_TC].nunique()}")
    if nome_fonte_medicoes:
        st.caption(f"Fontes de medições externas: {nome_fonte_medicoes}")
        if not medicoes_externas.empty and COLUNA_TC in medicoes_externas.columns:
            tcs_medicoes = sorted(
                medicoes_externas[COLUNA_TC].dropna().astype(str).str.strip().unique().tolist()
            )
            st.caption(
                f"Instrumentos com medições carregadas: {len(tcs_medicoes)} "
                f"({', '.join(tcs_medicoes[:12])}{'…' if len(tcs_medicoes) > 12 else ''})"
            )
    else:
        st.caption("Fonte de medições externas: não localizada")
    quantidade_externa = sum(
        1 for item in indicadores.get("ORIGEM DAS MEDIÇÕES", [])
        if str(item).startswith("Planilha externa")
    )
    st.caption(f"Convênios com medição externa carregada: {quantidade_externa}")

# =============================================================================
# VISUALIZAÇÃO: QUADRO GERAL POR CONVÊNIO E ANÁLISE INDIVIDUAL
# =============================================================================
tab_geral, tab_individual = st.tabs([
    "Quadro geral por convênio",
    "Análise individual",
])

with tab_geral:
    st.subheader("Resumo financeiro — um convênio por linha")
    st.caption(
        "Cada linha representa um instrumento. Os valores não são somados entre convênios. "
        "Use a aba Análise individual para abrir os detalhes de um TC."
    )

    colunas_quadro = [
        "MUNICÍPIO",
        COLUNA_TC,
        "NOME",
        "VALOR DE REPASSE",
        "CONTRAPARTIDA FINANCEIRA PACTUADA",
        "TOTAL EMPENHADO",
        "TOTAL REPASSADO (SOMA DAS OBs)",
        "TOTAL MEDIDO",
        "TOTAL GLOSADO",
        "TOTAL PAGO (CONSIDERADO)",
        "TOTAL PAGO ESTIMADO COM REPASSE",
        "TOTAL PAGO ESTIMADO COM CONTRAPARTIDA",
        "SALDO ESTIMADO DE REPASSE",
        "SALDO ESTIMADO DE CONTRAPARTIDA",
        "PENDENTE DE PAGAMENTO (MEDIDO - DOCUMENTOS)",
        "PENDENTE DE REPASSE (MEDIDO - OBs)",
    ]
    colunas_quadro = [c for c in colunas_quadro if c in indicadores.columns]
    quadro = indicadores[colunas_quadro].copy()
    mapa_nomes = {
        "MUNICÍPIO": "Município",
        "Nº DO INSTRUMENTO": "Convênio / TC",
        "NOME": "Nome",
        "VALOR DE REPASSE": "Repasse pactuado",
        "CONTRAPARTIDA FINANCEIRA PACTUADA": "Contrapartida financeira",
        "TOTAL EMPENHADO": "Empenhado",
        "TOTAL REPASSADO (SOMA DAS OBs)": "Repassado (OBs)",
        "TOTAL MEDIDO": "Medido",
        "TOTAL GLOSADO": "Glosas",
        "TOTAL PAGO (CONSIDERADO)": "Pago apurado",
        "TOTAL PAGO ESTIMADO COM REPASSE": "Pago com repasse",
        "TOTAL PAGO ESTIMADO COM CONTRAPARTIDA": "Pago com contrapartida",
        "SALDO ESTIMADO DE REPASSE": "Saldo de repasse",
        "SALDO ESTIMADO DE CONTRAPARTIDA": "Saldo de contrapartida",
        "PENDENTE DE PAGAMENTO (MEDIDO - DOCUMENTOS)": "Medição a pagar",
        "PENDENTE DE REPASSE (MEDIDO - OBs)": "Repasse necessário",
    }
    quadro.rename(columns=mapa_nomes, inplace=True)
    # Os nomes abaixo são os rótulos efetivamente aplicados ao quadro após
    # o rename. Manter os nomes alinhados é essencial: caso contrário,
    # formatar_tabela não reconhece as colunas e os valores ficam sem R$.
    colunas_valores = [
        "Repasse pactuado",
        "Contrapartida financeira",
        "Empenhado",
        "Repassado (OBs)",
        "Medido",
        "Glosas",
        "Pago apurado",
        "Pago com repasse",
        "Pago com contrapartida",
        "Saldo de repasse",
        "Saldo de contrapartida",
        "Medição a pagar",
        "Repasse necessário",
    ]

    # Filtros operacionais do quadro geral. As colunas monetárias permanecem
    # numéricas até a renderização para que a ordenação seja quantitativa.
    st.markdown("**Filtros do quadro**")
    filtro_col1, filtro_col2, filtro_col3 = st.columns([1.25, 1, 1.35])
    municipios_disponiveis = sorted(
        quadro["Município"].dropna().astype(str).str.strip().loc[lambda x: x != ""].unique().tolist()
    ) if "Município" in quadro.columns else []

    with filtro_col1:
        municipios_selecionados = st.multiselect(
            "Município",
            options=municipios_disponiveis,
            default=[],
            key="filtro_quadro_municipio",
            placeholder="Todos os municípios",
        )
    with filtro_col2:
        busca_tc = st.text_input(
            "Convênio / TC",
            placeholder="Digite o número do TC",
            key="filtro_quadro_tc",
        )
    with filtro_col3:
        busca_nome = st.text_input(
            "Nome",
            placeholder="Pesquisar nome do convenente",
            key="filtro_quadro_nome",
        )

    quadro_filtrado = quadro.copy()
    if municipios_selecionados and "Município" in quadro_filtrado.columns:
        quadro_filtrado = quadro_filtrado[
            quadro_filtrado["Município"].astype(str).isin(municipios_selecionados)
        ]
    if busca_tc and "Convênio / TC" in quadro_filtrado.columns:
        quadro_filtrado = quadro_filtrado[
            quadro_filtrado["Convênio / TC"].fillna("").astype(str).str.contains(
                busca_tc.strip(), case=False, regex=False, na=False
            )
        ]
    if busca_nome and "Nome" in quadro_filtrado.columns:
        quadro_filtrado = quadro_filtrado[
            quadro_filtrado["Nome"].fillna("").astype(str).str.contains(
                busca_nome.strip(), case=False, regex=False, na=False
            )
        ]

    st.caption(
        f"Exibindo {len(quadro_filtrado)} de {len(quadro)} instrumentos. "
        "Para classificar, clique no cabeçalho da coluna e escolha a ordem crescente ou decrescente. "
        "A lupa da tabela permite pesquisar em todas as colunas."
    )
    colunas_sem_apuracao = [
        "Pago com repasse",
        "Pago com contrapartida",
        "Saldo de repasse",
        "Saldo de contrapartida",
    ]
    mostrar_quadro_geral(
        quadro_filtrado,
        colunas_valores,
        colunas_nao_apuradas=colunas_sem_apuracao,
        altura=680,
    )

    st.caption(
        "Os indicadores do quadro geral apresentam os valores consolidados individualmente por instrumento. "
        "Os detalhes de rateio por fonte permanecem disponíveis na análise individual. "
        "Os saldos são estimativas gerenciais e não substituem a conferência do extrato bancário."
    )

    with st.expander("Gestão de disponibilidade para pagamento", expanded=False):
        st.caption(
            "Identifica obras com medições pendentes e saldo estimado de repasse disponível. "
            "A análise é feita individualmente para cada Termo de Compromisso (TC)."
        )

        oportunidades_pagamento = construir_oportunidades_pagamento(indicadores)
        if oportunidades_pagamento.empty:
            st.info(
                "Não há, nos dados apurados, obras com medição pendente e saldo positivo "
                "de repasse que possam ser classificadas para pagamento."
            )
        else:
            quantidade_integral = int(oportunidades_pagamento["SITUAÇÃO"].eq("INTEGRAL").sum())
            quantidade_parcial = int(oportunidades_pagamento["SITUAÇÃO"].eq("PARCIAL").sum())

            metrica1, metrica2 = st.columns(2)
            metrica1.metric("Obras com cobertura integral", quantidade_integral)
            metrica2.metric("Obras com cobertura parcial", quantidade_parcial)

            st.markdown(
                """
                <div style="display:flex; flex-wrap:wrap; gap:12px; margin:8px 0 12px 0;">
                    <div style="display:flex; align-items:center; gap:8px; padding:8px 12px; border:1px solid #86c99a; border-radius:6px; background:#dcfce7; color:#14532d;">
                        <span style="display:inline-block; width:13px; height:13px; border-radius:3px; background:#22c55e;"></span>
                        <strong>VERDE — O saldo de repasse cobre integralmente a parcela necessária para quitar as medições pendentes.</strong>
                    </div>
                    <div style="display:flex; align-items:center; gap:8px; padding:8px 12px; border:1px solid #e6c65c; border-radius:6px; background:#fef3c7; color:#78350f;">
                        <span style="display:inline-block; width:13px; height:13px; border-radius:3px; background:#eab308;"></span>
                        <strong>AMARELO — O saldo de repasse cobre apenas parcialmente a parcela necessária para quitar as medições pendentes.</strong>
                    </div>
                </div>
                """,
                unsafe_allow_html=True,
            )

            st.dataframe(
                estilizar_oportunidades_pagamento(oportunidades_pagamento),
                use_container_width=True,
                hide_index=True,
                height=min(620, 120 + 42 * len(oportunidades_pagamento)),
                key="quadro_oportunidades_pagamento",
            )
            st.caption(
                "O saldo de repasse é exclusivo de cada TC e não pode ser utilizado para pagar medições de outro instrumento. "
                "A coluna 'Saldo de repasse disponível' apresenta o saldo individual de cada convênio. "
                "A classificação considera 100% de repasse quando não há contrapartida financeira, "
                "99% para contrapartida de 1% e 99,85% para contrapartida de 0,15%. "
                "Nos convênios com contrapartida, a cor representa a cobertura da parcela de repasse; "
                "não confirma a disponibilidade da contrapartida. A avaliação não substitui a conferência "
                "do saldo bancário e dos documentos de cada medição."
            )

    with st.expander("Conferências e qualidade da extração"):
        colunas_status = [
            "MUNICÍPIO", COLUNA_TC, "NOME", "STATUS DA EXTRAÇÃO", "STATUS EMPENHOS",
            "STATUS OBS", "STATUS MEDIÇÕES", "ORIGEM DAS MEDIÇÕES",
            "STATUS DOCUMENTOS DE LIQUIDAÇÃO", "DIFERENÇA OBs X GERCOMP",
        ]
        status_view = indicadores[[c for c in colunas_status if c in indicadores.columns]].copy()
        status_view.rename(columns={"DIFERENÇA OBs X GERCOMP": "Diferença OBs x GERCOMP"}, inplace=True)
        mostrar_tabela(status_view, ["Diferença OBs x GERCOMP"], 360)

with tab_individual:
    st.subheader("Selecione um único convênio")
    lista_tcs = sorted(instrumentos[COLUNA_TC].astype(str).unique().tolist())
    nomes_por_tc = {}
    for _, linha in instrumentos.iterrows():
        tc = str(linha.get(COLUNA_TC, ""))
        municipio = extrair_municipio(linha, cadastro_externo, tc)
        nome = texto(linha.get("NOME", ""))
        objeto = texto(linha.get("OBJETO DO INSTRUMENTO", "")) or texto(linha.get("OBJETO CONVÊNIO", ""))
        identificacao = nome or objeto or "Convênio"
        nomes_por_tc[tc] = f"{municipio} — TC {tc} — {identificacao}"

    tc_selecionado = st.selectbox(
        "Município / convênio",
        lista_tcs,
        format_func=lambda tc: nomes_por_tc.get(str(tc), str(tc)),
        key="tc_individual_unico",
    )

    ficha = obter_primeiro_registro(instrumentos, tc_selecionado)
    dados_tc = filtrar_tc(dados, tc_selecionado)
    controle_tc = filtrar_tc(controle, tc_selecionado)
    indicador_linhas = indicadores[indicadores[COLUNA_TC].astype(str) == str(tc_selecionado)]
    indicador = indicador_linhas.iloc[0] if not indicador_linhas.empty else pd.Series(dtype=object)

    nome_tc = texto(ficha.get("NOME", ""))
    objeto_tc = texto(ficha.get("OBJETO DO INSTRUMENTO", "")) or texto(ficha.get("OBJETO CONVÊNIO", ""))
    municipio_tc = extrair_municipio(ficha, cadastro_externo, str(tc_selecionado))
    st.markdown(
        f'<div class="secao-info"><strong>{municipio_tc} — Convênio {tc_selecionado}</strong><br>'
        f'{nome_tc}<br>{objeto_tc}</div>',
        unsafe_allow_html=True,
    )

    st.markdown("**Indicadores financeiros do convênio**")
    cards = [
        ("TOTAL EMPENHADO", "Valor empenhado"),
        ("TOTAL REPASSADO (SOMA DAS OBs)", "Total desembolsado"),
        ("TOTAL MEDIDO", "Total medido"),
        ("TOTAL GLOSADO", "Total glosado"),
        ("TOTAL PAGO (CONSIDERADO)", "Total pago apurado"),
        ("TOTAL PAGO ESTIMADO COM REPASSE", "Pago estimado com repasse"),
        ("TOTAL PAGO ESTIMADO COM CONTRAPARTIDA", "Pago estimado com contrapartida"),
        ("SALDO ESTIMADO DE REPASSE", "Saldo estimado de repasse"),
        ("SALDO ESTIMADO DE CONTRAPARTIDA", "Saldo estimado de contrapartida"),
        ("PENDENTE DE PAGAMENTO (MEDIDO - DOCUMENTOS)", "Medição a pagar"),
        ("PENDENTE DE REPASSE (MEDIDO - OBs)", "Repasse necessário"),
    ]
    for inicio in range(0, len(cards), 3):
        colunas_cards = st.columns(3)
        for coluna, (campo, rotulo) in zip(colunas_cards, cards[inicio:inicio + 3]):
            valor_card = (
                moeda_apuracao(indicador.get(campo))
                if campo in {
                    "TOTAL PAGO ESTIMADO COM REPASSE",
                    "TOTAL PAGO ESTIMADO COM CONTRAPARTIDA",
                    "SALDO ESTIMADO DE REPASSE",
                    "SALDO ESTIMADO DE CONTRAPARTIDA",
                }
                else moeda(indicador.get(campo))
            )
            coluna.metric(rotulo, valor_card)

    st.caption(
        f"Origem das medições: {texto(indicador.get('ORIGEM DAS MEDIÇÕES')) or 'Não identificada'}. "
        f"Apuração do pago principal: {texto(indicador.get('FORMA DE APURAÇÃO DO PAGO'))}. "
        "Os reajustes não estão incluídos nos indicadores principais; são apurados em aba própria. "
        f"Rateio por fonte: {texto(indicador.get('STATUS DO RATEIO POR FONTE')) or 'Não informado'}. "
        f"Percentual de contrapartida aplicado: {percentual_preciso(indicador.get('PERCENTUAL CONTRAPARTIDA FINANCEIRA (%)'))}."
    )
    if chave(ficha.get("STATUS MEDIÇÕES", "")) == "controle externo":
        if indicador.get("PAGAMENTO BASE INCOMPLETO"):
            st.warning(
                "Há medição-base com status ou valor de pagamento parcial insuficiente. "
                + texto(indicador.get("DETALHE PAGAMENTO BASE"))
            )
        if indicador.get("PAGAMENTO REAJUSTE INCOMPLETO"):
            st.warning(
                "Há reajuste com status ou valor de pagamento parcial insuficiente. "
                "Consulte a aba Reajustes. "
                + texto(indicador.get("DETALHE PAGAMENTO REAJUSTE"))
            )

    if pd.notna(numero(indicador.get("VALOR TOTAL DA OBRA"))):
        st.write(
            f"**Execução física:** {percentual(indicador.get('EXECUÇÃO FÍSICA (%)'))}  |  "
            f"**Execução financeira (base de pagamento):** "
            f"{percentual(indicador.get('EXECUÇÃO FINANCEIRA DOCUMENTAL (%)'))}"
        )

    tab_ficha, tab_financeiro, tab_obras, tab_reajustes, tab_documentos, tab_controle, tab_base = st.tabs([
        "Ficha e situação",
        "Empenhos e OBs",
        "Obras e medições",
        "Reajustes — controle externo",
        "Documentos de liquidação",
        "Controle de extração",
        "Dados operacionais",
    ])

    with tab_ficha:
        st.markdown("**Dados do instrumento**")
        campos_ficha = [
            ("MODALIDADE DO INSTRUMENTO", "Modalidade"),
            ("INÍCIO VIGÊNCIA", "Início da vigência"),
            ("FIM VIGÊNCIA", "Fim da vigência"),
            ("PAC (NÃO/SIM)", "PAC"),
            ("VALOR GLOBAL", "Valor global"),
            ("VALOR DE REPASSE", "Valor de repasse pactuado"),
            ("VALOR DA CONTRAPARTIDA", "Contrapartida total pactuada"),
            ("CONTRAPARTIDA FINANCEIRA", "Contrapartida financeira pactuada"),
            ("CONTRAPARTIDA BENS E SERVIÇOS", "Contrapartida em bens e serviços"),
            ("VALOR TOTAL DO ACOMPANHAMENTO", "Valor total da obra"),
        ]
        linhas_ficha = [
            {"Campo": rotulo, "Informação": moeda(ficha.get(campo)) if ("VALOR" in campo or "CONTRAPARTIDA" in campo) else texto(ficha.get(campo)) or "Não informado"}
            for campo, rotulo in campos_ficha if campo in ficha.index
        ]
        if linhas_ficha:
            st.dataframe(pd.DataFrame(linhas_ficha), use_container_width=True, hide_index=True)

        st.markdown("**Status das etapas**")
        status_campos = [
            ("STATUS DA EXTRAÇÃO", "Dados gerais"),
            ("STATUS EMPENHOS", "Empenhos"),
            ("STATUS OBS", "Ordens bancárias"),
            ("STATUS MEDIÇÕES", "Medições"),
            ("STATUS DOCUMENTOS DE LIQUIDAÇÃO", "Documentos de liquidação"),
        ]
        status_presentes = [(campo, rotulo) for campo, rotulo in status_campos if campo in ficha.index]
        if status_presentes:
            colunas_status = st.columns(len(status_presentes))
            for coluna, (campo, rotulo) in zip(colunas_status, status_presentes):
                coluna.markdown(f"**{rotulo}**")
                coluna.write(texto(ficha.get(campo)) or "Não informado")

        for campo, titulo in [
            ("DETALHES DA EXTRAÇÃO", "Detalhes dos dados gerais"),
            ("DETALHES EMPENHOS", "Detalhes dos empenhos"),
            ("DETALHES OBS", "Detalhes das ordens bancárias"),
            ("DETALHES MEDIÇÕES", "Detalhes das medições"),
            ("DETALHES DOCUMENTOS DE LIQUIDAÇÃO", "Detalhes dos documentos"),
        ]:
            detalhe = texto(ficha.get(campo, ""))
            if detalhe:
                with st.expander(titulo):
                    st.write(detalhe)

    with tab_financeiro:
        empenhos = linhas_tipo(dados_tc, tc_selecionado, "EMPENHO")
        obs = linhas_tipo(dados_tc, tc_selecionado, "OB")
        esquerda, direita = st.columns(2)
        with esquerda:
            st.markdown(f"**Notas de empenho — {len(empenhos)} registro(s)**")
            cols = [c for c in [COLUNA_TC, "NÚMERO DA NOTA DE EMPENHO", "DATA DO EMPENHO", "VALOR DO EMPENHO"] if c in empenhos.columns]
            mostrar_tabela(empenhos[cols], ["VALOR DO EMPENHO"], 400)
        with direita:
            st.markdown(f"**Ordens bancárias — {len(obs)} registro(s)**")
            cols = [c for c in [COLUNA_TC, "NÚMERO DA OB", "DATA DE EMISSÃO DA OB", "VALOR DA OB", "SITUAÇÃO DA OB"] if c in obs.columns]
            mostrar_tabela(obs[cols], ["VALOR DA OB"], 400)

        resumo = pd.DataFrame([
            {"Indicador": "Valor de repasse pactuado", "Valor": moeda(indicador.get("VALOR DE REPASSE"))},
            {"Indicador": "Total empenhado", "Valor": moeda(indicador.get("TOTAL EMPENHADO"))},
            {"Indicador": "Saldo a empenhar", "Valor": moeda(indicador.get("SALDO A EMPENHAR"))},
            {"Indicador": "Total desembolsado — soma das OBs emitidas", "Valor": moeda(indicador.get("TOTAL REPASSADO (SOMA DAS OBs)"))},
            {"Indicador": "OBs aguardando emissão (não incluídas no repasse)", "Valor": moeda(indicador.get("OBs AGUARDANDO EMISSÃO"))},
            {"Indicador": "Valor desembolsado informado pelo GERCOMP", "Valor": moeda(indicador.get("VALOR DESEMBOLSADO GERCOMP"))},
            {"Indicador": "Diferença entre soma das OBs e GERCOMP", "Valor": moeda(indicador.get("DIFERENÇA OBs X GERCOMP"))},
        ])
        st.markdown("**Conferência do repasse**")
        st.dataframe(resumo, use_container_width=True, hide_index=True)

        st.markdown("**Estimativa por fonte de recurso**")
        resumo_fontes = pd.DataFrame([
            {
                "Fonte": "Repasse federal",
                "Valor pactuado": moeda(indicador.get("VALOR DE REPASSE")),
                "Valor desembolsado": moeda(indicador.get("TOTAL REPASSADO (SOMA DAS OBs)")),
                "Percentual usado no rateio": "100% menos a contrapartida",
                "Pagamento estimado atribuído": moeda_apuracao(indicador.get("TOTAL PAGO ESTIMADO COM REPASSE")),
                "Saldo estimado": moeda_apuracao(indicador.get("SALDO ESTIMADO DE REPASSE")),
            },
            {
                "Fonte": "Contrapartida financeira",
                "Valor pactuado": moeda(indicador.get("CONTRAPARTIDA FINANCEIRA PACTUADA")),
                "Valor desembolsado": "Depósito integral presumido",
                "Percentual usado no rateio": percentual_preciso(indicador.get("PERCENTUAL CONTRAPARTIDA FINANCEIRA (%)")),
                "Pagamento estimado atribuído": moeda_apuracao(indicador.get("TOTAL PAGO ESTIMADO COM CONTRAPARTIDA")),
                "Saldo estimado": moeda_apuracao(indicador.get("SALDO ESTIMADO DE CONTRAPARTIDA")),
            },
        ])
        st.dataframe(resumo_fontes, use_container_width=True, hide_index=True)
        st.caption(
            "O rateio é estimativo e depende de percentual confirmado. Para instrumentos sem percentual definido, "
            "os pagamentos e saldos por fonte permanecem não apurados; não é feita divisão automática pela "
            "proporção entre valor do repasse e contrapartida pactuada."
        )

    with tab_obras:
        medicoes = linhas_tipo(dados_tc, tc_selecionado, "MEDIÇÃO")
        submetas = linhas_tipo(dados_tc, tc_selecionado, "SUBMETA")
        acompanhamento = linhas_tipo(dados_tc, tc_selecionado, "ACOMPANHAMENTO")
        if chave(ficha.get("STATUS MEDIÇÕES", "")) == "controle externo":
            quadro_obra = pd.DataFrame([
                {"Indicador": "Valor total contratado / referência", "Valor": moeda(indicador.get("VALOR TOTAL DA OBRA"))},
                {"Indicador": "Total medido — último acumulado da medição-base (bruto)", "Valor": moeda(indicador.get("TOTAL MEDIDO BASE"))},
                {"Indicador": "OBs atribuídas às medições-base (OBs menos reajustes pagos)", "Valor": moeda_apuracao(indicador.get("TOTAL REPASSADO PARA MEDIÇÃO-BASE"))},
                {"Indicador": "Total glosado nas medições", "Valor": moeda(indicador.get("TOTAL GLOSADO"))},
                {"Indicador": "Valor devido após glosas", "Valor": moeda(indicador.get("VALOR DEVIDO APÓS GLOSAS"))},
                {"Indicador": "Execução física — sem reajustes", "Valor": percentual(indicador.get("EXECUÇÃO FÍSICA (%)"))},
                {"Indicador": "Total pago das medições-base", "Valor": moeda(indicador.get("TOTAL PAGO BASE EXTERNO"))},
                {"Indicador": "Pago estimado com repasse", "Valor": moeda_apuracao(indicador.get("TOTAL PAGO ESTIMADO COM REPASSE"))},
                {"Indicador": "Pago estimado com contrapartida", "Valor": moeda_apuracao(indicador.get("TOTAL PAGO ESTIMADO COM CONTRAPARTIDA"))},
                {"Indicador": "Saldo estimado de repasse", "Valor": moeda_apuracao(indicador.get("SALDO ESTIMADO DE REPASSE"))},
                {"Indicador": "Saldo estimado de contrapartida", "Valor": moeda_apuracao(indicador.get("SALDO ESTIMADO DE CONTRAPARTIDA"))},
                {"Indicador": "Repasse necessário", "Valor": moeda(indicador.get("PENDENTE DE REPASSE (MEDIDO - OBs)"))},
                {"Indicador": "Medição a pagar", "Valor": moeda(indicador.get("PENDENTE DE PAGAMENTO (MEDIDO - DOCUMENTOS)"))},
            ])
        else:
            quadro_obra = pd.DataFrame([
                {"Indicador": "Valor total do acompanhamento", "Valor": moeda(indicador.get("VALOR TOTAL DA OBRA"))},
                {"Indicador": "Total medido — acumulado final dos CTEFs", "Valor": moeda(indicador.get("TOTAL MEDIDO"))},
                {"Indicador": "Execução física", "Valor": percentual(indicador.get("EXECUÇÃO FÍSICA (%)"))},
                {"Indicador": "Repasse necessário", "Valor": moeda(indicador.get("PENDENTE DE REPASSE (MEDIDO - OBs)"))},
                {"Indicador": "Pago / liquidado — documentos", "Valor": moeda(indicador.get("TOTAL PAGO (CONSIDERADO)"))},
                {"Indicador": "Pago estimado com repasse", "Valor": moeda_apuracao(indicador.get("TOTAL PAGO ESTIMADO COM REPASSE"))},
                {"Indicador": "Pago estimado com contrapartida", "Valor": moeda_apuracao(indicador.get("TOTAL PAGO ESTIMADO COM CONTRAPARTIDA"))},
                {"Indicador": "Saldo estimado de repasse", "Valor": moeda_apuracao(indicador.get("SALDO ESTIMADO DE REPASSE"))},
                {"Indicador": "Saldo estimado de contrapartida", "Valor": moeda_apuracao(indicador.get("SALDO ESTIMADO DE CONTRAPARTIDA"))},
                {"Indicador": "Medição a pagar", "Valor": moeda(indicador.get("PENDENTE DE PAGAMENTO (MEDIDO - DOCUMENTOS)"))},
            ])
        st.dataframe(quadro_obra, use_container_width=True, hide_index=True)

        if chave(ficha.get("STATUS MEDIÇÕES", "")) == "controle externo":
            st.markdown("**Medições-base informadas manualmente — arquivo externo**")
            med_ext_tc = filtrar_tc(medicoes_externas, tc_selecionado)
            if not med_ext_tc.empty:
                cols_ext_med = [c for c in [
                    COLUNA_TC, "MUNICÍPIO (AUTOMÁTICO)", "CTEF / CONTRATO",
                    "LOTE", "SUBMETA / OBJETO", "NÚMERO DA MEDIÇÃO",
                    "PERÍODO DA MEDIÇÃO", "VALOR MEDIDO NO PERÍODO (R$)",
                    "VALOR MEDIDO ACUMULADO VALIDADO (R$)", "GLOSAS (R$)",
                    "VALOR DEVIDO APÓS GLOSA (R$)", "PAGAMENTO PARCIAL",
                    "SITUAÇÃO DA MEDIÇÃO", "MEDIÇÃO REAJUSTE", "SITUAÇÃO REAJUSTE",
                    "PAGAMENTO PARCIAL DO REAJUSTE (R$)",
                    "CONSIDERADA NO TOTAL ACUMULADO",
                    "PAGO DA MEDIÇÃO CALCULADO (R$)",
                    "PAGO DO REAJUSTE CALCULADO (R$)",
                    "REAJUSTE PENDENTE CALCULADO (R$)",
                    "CONFERÊNCIA DO PAGAMENTO BASE",
                ] if c in med_ext_tc.columns]
                cols_val_ext = [
                    c for c in cols_ext_med
                    if "(R$)" in c or "ACUMULADO" in c
                ]
                mostrar_tabela(med_ext_tc[cols_ext_med], cols_val_ext, 440)
                st.caption(
                    "O painel soma somente o último acumulado de cada combinação "
                    "de CTEF, lote e submeta. As glosas são somadas nas linhas das "
                    "medições correspondentes e abatidas do valor devido e da pendência "
                    "de pagamento. Para apurar a cobertura da medição-base, as OBs são "
                    "descontadas dos reajustes efetivamente pagos, pois estes não integram "
                    "o acumulado da medição-base. A execução física continua considerando "
                    "o valor medido bruto."
                )
            else:
                st.warning(
                    "Não há medições cadastradas para este convênio na planilha externa."
                )
        else:
            st.markdown(f"**Medições detalhadas — {len(medicoes)} registro(s)**")
            cols_med = [c for c in [
                COLUNA_TC, "CTEF / CONTRATO", "LOTE", "SUBMETA / OBJETO",
                "SITUAÇÃO DA SUBMETA", "NÚMERO DA MEDIÇÃO", "PERÍODO DA MEDIÇÃO",
                "EMPRESA - PERÍODO (R$)", "EMPRESA - ACUMULADO (R$)",
                "CONVENENTE - ACUMULADO (R$)", "SITUAÇÃO DA MEDIÇÃO",
            ] if c in medicoes.columns]
            mostrar_tabela(medicoes[cols_med], [c for c in cols_med if "(R$)" in c], 440)

        if not acompanhamento.empty:
            st.markdown("**Acompanhamento sob controle externo**")
            cols_ext = [c for c in [COLUNA_TC, "CTEF / CONTRATO", "LOTE", "SUBMETA / OBJETO", "SITUAÇÃO DA SUBMETA"] if c in acompanhamento.columns]
            mostrar_tabela(acompanhamento[cols_ext], [], 180)
        if not submetas.empty:
            st.markdown(f"**Submetas sem medição detalhada — {len(submetas)} registro(s)**")
            cols_sub = [c for c in [COLUNA_TC, "CTEF / CONTRATO", "LOTE", "SUBMETA / OBJETO", "SITUAÇÃO DA SUBMETA"] if c in submetas.columns]
            mostrar_tabela(submetas[cols_sub], [], 220)

    with tab_reajustes:
        if chave(ficha.get("STATUS MEDIÇÕES", "")) != "controle externo":
            st.info("Esta aba é destinada somente aos instrumentos com acompanhamento externo.")
        else:
            externo_tc = (resumo_medicoes_externas or {}).get(str(tc_selecionado), {})
            total_reajustes = externo_tc.get("TOTAL REAJUSTES EXTERNO", float("nan"))
            total_reajustes_pagos = externo_tc.get("TOTAL REAJUSTES PAGOS EXTERNO", float("nan"))
            total_reajustes_pendentes = externo_tc.get("TOTAL REAJUSTES PENDENTES EXTERNO", float("nan"))

            st.caption(
                "Os reajustes são demonstrados separadamente. Não compõem o total medido, "
                "a execução física, o total pago da medição-base nem as pendências principais."
            )
            c1, c2, c3 = st.columns(3)
            c1.metric("Total de reajustes", moeda(total_reajustes))
            c2.metric("Total de reajustes pagos", moeda(total_reajustes_pagos))
            c3.metric("Reajustes pendentes", moeda(total_reajustes_pendentes))

            if indicador.get("PAGAMENTO REAJUSTE INCOMPLETO"):
                st.warning(
                    "Existem linhas com situação de reajuste ou pagamento parcial sem valor suficiente. "
                    + texto(indicador.get("DETALHE PAGAMENTO REAJUSTE"))
                )

            med_ext_tc = filtrar_tc(medicoes_externas, tc_selecionado)
            col_reajuste = coluna_existente(med_ext_tc, [
                "MEDIÇÃO REAJUSTE", "MEDIÇÃO DE REAJUSTE (R$)", "VALOR DO REAJUSTE (R$)"
            ])
            if col_reajuste and not med_ext_tc.empty:
                med_ext_tc["_REAJUSTE_NUM"] = med_ext_tc[col_reajuste].apply(numero)
                med_ext_tc = med_ext_tc[med_ext_tc["_REAJUSTE_NUM"].fillna(0) != 0].copy()
                cols_reaj = [c for c in [
                    COLUNA_TC, "MUNICÍPIO (AUTOMÁTICO)", "CTEF / CONTRATO",
                    "LOTE", "SUBMETA / OBJETO", "NÚMERO DA MEDIÇÃO",
                    "PERÍODO DA MEDIÇÃO", col_reajuste, "SITUAÇÃO REAJUSTE",
                    "PAGAMENTO PARCIAL DO REAJUSTE (R$)",
                    "PAGO DO REAJUSTE CALCULADO (R$)",
                    "REAJUSTE PENDENTE CALCULADO (R$)",
                    "CONFERÊNCIA DO PAGAMENTO DO REAJUSTE",
                ] if c in med_ext_tc.columns]
                mostrar_tabela(
                    med_ext_tc[cols_reaj],
                    [c for c in cols_reaj if "(R$)" in c or "REAJUSTE" in c],
                    440,
                )
            else:
                st.info("Não há valores de reajuste registrados para este instrumento.")

    with tab_documentos:
        documentos = linhas_tipo(dados_tc, tc_selecionado, "DOCUMENTO DE LIQUIDAÇÃO")
        st.markdown("**Resumo documental**")
        st.write(
            f"Total dos documentos de liquidação: {moeda(indicador.get('TOTAL PAGO (BASE DOCUMENTAL)'))}"
        )

        triagem_contra = resumo_triagem_contrapartida.get(str(tc_selecionado), {})
        contrapartida_financeira_tc = numero(ficha.get("CONTRAPARTIDA FINANCEIRA"))
        if pd.isna(contrapartida_financeira_tc) or contrapartida_financeira_tc <= 0:
            st.info(
                "Triagem de contrapartida não executada: este instrumento não possui "
                "contrapartida financeira pactuada positiva registrada."
            )
        elif not triagem_contra:
            st.info(
                "Triagem de contrapartida não executada: não há dados de medição "
                "suficientes para realizar a comparação."
            )
        else:
            total_potencial = float(triagem_contra.get("TOTAL POTENCIAL", 0.0) or 0.0)
            quantidade_potencial = int(triagem_contra.get("QUANTIDADE POTENCIAL", 0) or 0)
            m1, m2 = st.columns(2)
            m1.metric("Potencial contrapartida em documentos", moeda(total_potencial))
            m2.metric("Documentos potenciais", quantidade_potencial)
            st.caption(
                f"Status da triagem: {triagem_contra.get('STATUS', 'Não informado')}. "
                f"{triagem_contra.get('MOTIVO', '')}"
            )
            st.caption(
                "A classificação é um indício gerencial: os documentos potenciais não são "
                "automaticamente confirmados como contrapartida nem alteram os cálculos de "
                "total pago, rateio ou saldos do instrumento."
            )
        if chave(ficha.get("STATUS MEDIÇÕES", "")) == "controle externo":
            st.caption(
                "Para este convênio, o indicador 'Pago' do painel é apurado pela planilha externa "
                "(status da medição, pagamento parcial e status do reajuste). Os documentos abaixo "
                "permanecem como referência documental extraída do TransfereGov, sem substituir "
                "o controle manual de pagamento."
            )
        else:
            st.caption(
                "O cálculo documental considera somente documentos ATIVOS com VALOR BRUTO positivo. "
                "Documentos inativos ou com valor bruto zero permanecem visíveis para auditoria, "
                "mas não entram no total pago. O valor original, isoladamente, não comprova "
                "a efetivação do pagamento bancário."
            )
        cols_docs = [c for c in [
            COLUNA_TC, "ID DOCUMENTO DE LIQUIDAÇÃO", "DATA DE EMISSÃO DO DOCUMENTO",
            "NÚMERO DO DOCUMENTO", "TIPO DO DOCUMENTO", "RAZÃO SOCIAL DO DOCUMENTO",
            "VALOR ORIGINAL DO DOCUMENTO (R$)", "VALOR BRUTO DO DOCUMENTO (R$)",
            "TRIBUTOS DO DOCUMENTO (R$)", "CONTRIBUIÇÕES DO DOCUMENTO (R$)",
            "OUTRAS RETENÇÕES DO DOCUMENTO (R$)", "STATUS DO DOCUMENTO",
            "CONSIDERAR NO TOTAL PAGO", "VALOR CONSIDERADO NO TOTAL PAGO (R$)",
            "CLASSIFICAÇÃO PAGAMENTO CONTRAPARTIDA",
            "VALOR POTENCIAL DE CONTRAPARTIDA (R$)",
            "MEDIÇÃO DE REFERÊNCIA DA CONTRAPARTIDA",
            "PERCENTUAL IMPLÍCITO DOCUMENTO/MEDIÇÃO (%)",
            "MOTIVO DA CLASSIFICAÇÃO DA CONTRAPARTIDA",
        ] if c in documentos.columns]
        documentos_exibicao = documentos[cols_docs].copy()
        coluna_valor_potencial = "VALOR POTENCIAL DE CONTRAPARTIDA (R$)"
        coluna_percentual_implicito = "PERCENTUAL IMPLÍCITO DOCUMENTO/MEDIÇÃO (%)"
        if coluna_valor_potencial in documentos_exibicao.columns:
            documentos_exibicao[coluna_valor_potencial] = documentos_exibicao[
                coluna_valor_potencial
            ].apply(moeda_apuracao)
        if coluna_percentual_implicito in documentos_exibicao.columns:
            documentos_exibicao[coluna_percentual_implicito] = documentos_exibicao[
                coluna_percentual_implicito
            ].apply(percentual_preciso)
        colunas_monetarias_docs = [
            c for c in cols_docs
            if "(R$)" in c and c != coluna_valor_potencial
        ]
        mostrar_tabela(documentos_exibicao, colunas_monetarias_docs, 460)

    with tab_controle:
        cols_controle = [c for c in [
            COLUNA_TC, "DATA DA EXTRAÇÃO",
            "DATA LEITURA EMPENHOS", "STATUS EMPENHOS", "QUANTIDADE DE EMPENHOS EXTRAÍDOS",
            "DATA LEITURA OBS", "STATUS OBS", "QUANTIDADE DE OBS EXTRAÍDAS",
            "QUANTIDADE DE OBS PENDENTES", "CONFERÊNCIA DAS OBS",
            "DATA LEITURA MEDIÇÕES", "STATUS MEDIÇÕES", "QUANTIDADE DE MEDIÇÕES EXTRAÍDAS",
            "CONFERÊNCIA VALOR REALIZADO",
            "DATA LEITURA DOCUMENTOS DE LIQUIDAÇÃO", "STATUS DOCUMENTOS DE LIQUIDAÇÃO",
            "QUANTIDADE DOCUMENTOS INFORMADA", "QUANTIDADE DOCUMENTOS EXTRAÍDA",
            "QUANTIDADE DE DOCUMENTOS DE LIQUIDAÇÃO EXTRAÍDOS", "QUANTIDADE PÁGINAS DOCUMENTOS",
        ] if c in controle_tc.columns]
        mostrar_tabela(controle_tc[cols_controle], [], 380)
        with st.expander("Observações técnicas da extração"):
            cols_detalhes = [c for c in [
                COLUNA_TC, "DETALHES DA EXTRAÇÃO", "DETALHES EMPENHOS",
                "DETALHES OBS", "DETALHES MEDIÇÕES", "DETALHES DOCUMENTOS DE LIQUIDAÇÃO",
                "SITUAÇÃO DAS MEDIÇÕES (DETALHE)", "SITUAÇÃO DOS DOCUMENTOS (DETALHE)",
            ] if c in controle_tc.columns]
            mostrar_tabela(controle_tc[cols_detalhes], [], 320)

    with tab_base:
        st.markdown("**Todos os registros operacionais deste convênio**")
        st.caption(f"{len(dados_tc)} registro(s) do convênio selecionado.")
        st.dataframe(dados_tc, use_container_width=True, hide_index=True, height=520)

    csv = dados_tc.to_csv(index=False, sep=";", decimal=",", encoding="utf-8-sig").encode("utf-8-sig")
    st.download_button(
        "Baixar dados operacionais deste convênio (CSV)",
        data=csv,
        file_name=f"transferegov_{tc_selecionado}.csv",
        mime="text/csv",
    )
