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
import json
import itertools
import re
import subprocess
import hashlib
import hmac
import os
import textwrap
import unicodedata
from urllib.error import HTTPError, URLError
from urllib.parse import quote, urlencode
from urllib.request import Request, urlopen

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
    # Fonte oficial única. No GitHub/Streamlit, mantenha o Excel em
    # <raiz-do-repositorio>/03_RESULTADOS/consolidado_instrumentos.xlsx.
    # O painel não procura arquivos com sufixo "_teste", para evitar que uma
    # cópia antiga seja escolhida antes do consolidado oficial.
    PASTA_PROJETO / "03_RESULTADOS" / "consolidado_instrumentos.xlsx",
    PASTA_APP / "03_RESULTADOS" / "consolidado_instrumentos.xlsx",
    PASTA_PROJETO / "consolidado_instrumentos.xlsx",
    PASTA_APP / "consolidado_instrumentos.xlsx",
]

CAMINHOS_REFERENCIA_ANTERIOR = [
    PASTA_PROJETO / "03_RESULTADOS" / "consolidado_instrumentos_anterior.xlsx",
    PASTA_APP / "03_RESULTADOS" / "consolidado_instrumentos_anterior.xlsx",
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


def senha_configurada_painel():
    """Obtém a senha sem armazená-la no código ou no repositório."""
    senha = os.environ.get("APP_PASSWORD", "").strip()
    try:
        senha = senha or str(st.secrets.get("APP_PASSWORD", "")).strip()
    except Exception:
        pass
    return senha


def exigir_autenticacao_painel():
    """Bloqueia o painel até a senha configurada nos Secrets ser validada."""
    if st.session_state.get("cehab_autenticado", False):
        return

    st.title("Painel Gerencial | TransfereGov")
    st.subheader("Acesso restrito — CEHAB")
    senha_configurada = senha_configurada_painel()
    with st.form("form_login_cehab", clear_on_submit=False):
        senha_digitada = st.text_input("Senha de acesso", type="password")
        enviar = st.form_submit_button("Acessar painel", use_container_width=True)

    if enviar:
        if not senha_configurada:
            st.error(
                "A senha do painel ainda não foi configurada. Cadastre APP_PASSWORD "
                "nos Secrets do Streamlit e reinicie o aplicativo."
            )
        elif hmac.compare_digest(senha_digitada, senha_configurada):
            st.session_state["cehab_autenticado"] = True
            st.rerun()
        else:
            st.error("Senha incorreta.")

    st.stop()


exigir_autenticacao_painel()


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

        # Arredonda para centavos. O limite mínimo de R$ 1.000,00 continua
        # aplicado à medição pendente. Para fins gerenciais, saldo inferior a
        # R$ 1.000,00 é tratado como SEM RECURSO relevante para a obra; isso
        # inclui valores residuais de centavos e saldos negativos.
        if not pd.isna(pendente):
            pendente = round(float(pendente), 2)
        if not pd.isna(saldo_repasse):
            saldo_repasse = round(float(saldo_repasse), 2)

        if (
            pd.isna(pendente)
            or pd.isna(saldo_repasse)
            or pendente < LIMITE_MINIMO_OPORTUNIDADE_PAGAMENTO
        ):
            continue

        sem_recurso = saldo_repasse < LIMITE_MINIMO_OPORTUNIDADE_PAGAMENTO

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
        if sem_recurso:
            situacao = "SEM RECURSO"
            ordem_situacao = 0
        elif saldo_disponivel + 0.01 >= repasse_necessario:
            situacao = "INTEGRAL"
            ordem_situacao = 1
        else:
            situacao = "PARCIAL"
            ordem_situacao = 2

        linhas.append({
            "SITUAÇÃO": situacao,
            "ORDEM SITUAÇÃO": ordem_situacao,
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
    """Aplica vermelho sem recurso, verde integral e amarelo parcial."""
    if df is None or df.empty:
        return df

    def cor_linha(linha):
        situacao = texto(linha.get("SITUAÇÃO")).upper()
        if situacao == "SEM RECURSO":
            estilo = "background-color: #fee2e2; color: #7f1d1d;"
        elif situacao == "INTEGRAL":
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



def data_fim_periodo(valor):
    """Extrai a última data de um período como '01/01/2026 a 31/01/2026'."""
    bruto = texto(valor)
    datas = re.findall(r"\d{1,2}/\d{1,2}/\d{2,4}", bruto)
    if datas:
        return pd.to_datetime(datas[-1], dayfirst=True, errors="coerce")
    return pd.to_datetime(bruto, dayfirst=True, errors="coerce")


def construir_conciliacao_medicoes_documentos(medicoes, documentos, controle_externo=False):
    """Cruza medições e liquidações por valor/data, sem tratar hipótese como prova.

    No TransfereGov, a extração de documentos não contém chave direta de medição,
    CTEF ou submeta. Assim, as associações por soma de valores são candidatas e
    precisam de validação com nota fiscal/OB. Para controle externo, o status de
    pagamento declarado na planilha de medições é preservado separadamente.
    """
    colunas_saida = [
        "NÚMERO DA MEDIÇÃO", "PERÍODO DA MEDIÇÃO", "CTEF / CONTRATO",
        "SUBMETA / OBJETO", "VALOR MEDIDO NO PERÍODO (R$)", "GLOSA (R$)",
        "VALOR DEVIDO APÓS GLOSA (R$)", "PAGO INFORMADO NO CONTROLE (R$)",
        "STATUS DE PAGAMENTO DA MEDIÇÃO", "DOCUMENTOS COM VALOR COMPATÍVEL",
        "TOTAL DOS DOCUMENTOS CANDIDATOS (R$)", "DIFERENÇA PARA O VALOR DEVIDO (R$)",
        "RESULTADO DO CRUZAMENTO",
    ]
    if medicoes is None or medicoes.empty:
        return pd.DataFrame(columns=colunas_saida), pd.DataFrame()

    med = medicoes.copy().reset_index(drop=True)
    docs = documentos.copy().reset_index(drop=True) if documentos is not None else pd.DataFrame()

    col_valor_med = coluna_existente(med, [
        "VALOR MEDIDO NO PERÍODO (R$)", "EMPRESA - PERÍODO (R$)",
        "VALOR DA MEDIÇÃO (R$)", "VALOR MEDIDO (R$)",
    ])
    col_num = coluna_existente(med, ["NÚMERO DA MEDIÇÃO", "Nº DA MEDIÇÃO", "NUMERO DA MEDICAO"])
    col_periodo = coluna_existente(med, ["PERÍODO DA MEDIÇÃO", "PERÍODO", "DATA DA MEDIÇÃO"])
    col_ctef = coluna_existente(med, ["CTEF / CONTRATO", "CTEF", "CONTRATO"])
    col_submeta = coluna_existente(med, ["SUBMETA / OBJETO", "SUBMETA", "OBJETO DA SUBMETA"])
    col_status = coluna_existente(med, ["SITUAÇÃO DA MEDIÇÃO", "STATUS DA MEDIÇÃO"])
    col_glosa = coluna_existente(med, ["GLOSAS (R$)", "GLOSA (R$)", "VALOR GLOSADO (R$)", "GLOSA CONSIDERADA (R$)"])
    col_pago_externo = coluna_existente(med, ["PAGO DA MEDIÇÃO CALCULADO (R$)"])
    col_conferencia = coluna_existente(med, ["CONFERÊNCIA DO PAGAMENTO BASE"])

    col_doc_valor = coluna_existente(docs, [
        "VALOR CONSIDERADO NO TOTAL PAGO (R$)",
        "VALOR BRUTO DO DOCUMENTO (R$)",
        "VALOR ORIGINAL DO DOCUMENTO (R$)",
    ]) if not docs.empty else None
    col_doc_status = coluna_existente(docs, ["STATUS DO DOCUMENTO"])
    col_doc_considerar = coluna_existente(docs, ["CONSIDERAR NO TOTAL PAGO"])
    col_doc_numero = coluna_existente(docs, ["NÚMERO DO DOCUMENTO"])
    col_doc_id = coluna_existente(docs, ["ID DOCUMENTO DE LIQUIDAÇÃO"])
    col_doc_data = coluna_existente(docs, ["DATA DE EMISSÃO DO DOCUMENTO"])
    col_doc_tipo = coluna_existente(docs, ["TIPO DO DOCUMENTO"])

    docs_elegiveis = []
    if not docs.empty and col_doc_valor:
        for idx, linha in docs.iterrows():
            valor_doc = numero(linha.get(col_doc_valor))
            elegivel = pd.notna(valor_doc) and valor_doc > 0
            if col_doc_status:
                elegivel = elegivel and chave(linha.get(col_doc_status)) == "ativo"
            if col_doc_considerar:
                elegivel = elegivel and chave(linha.get(col_doc_considerar)) in {"sim", "s", "true", "1"}
            if not elegivel:
                continue
            data_doc = pd.to_datetime(linha.get(col_doc_data), dayfirst=True, errors="coerce") if col_doc_data else pd.NaT
            identificacao = texto(linha.get(col_doc_numero)) if col_doc_numero else ""
            if col_doc_id and texto(linha.get(col_doc_id)):
                identificacao = f"{identificacao} (ID {texto(linha.get(col_doc_id))})".strip()
            docs_elegiveis.append({
                "idx": int(idx), "valor": round(float(valor_doc), 2),
                "data": data_doc, "identificacao": identificacao or f"Linha {idx + 1}",
                "tipo": texto(linha.get(col_doc_tipo)) if col_doc_tipo else "",
            })

    medidas_trabalho = []
    for idx, linha in med.iterrows():
        valor_periodo = numero(linha.get(col_valor_med)) if col_valor_med else float("nan")
        glosa = numero(linha.get(col_glosa)) if col_glosa else 0.0
        if pd.isna(glosa):
            glosa = 0.0
        devido = max(float(valor_periodo) - float(glosa), 0.0) if pd.notna(valor_periodo) else float("nan")
        pago = numero(linha.get(col_pago_externo)) if col_pago_externo else float("nan")
        status_medicao = chave(linha.get(col_status)) if col_status else ""
        conferência = chave(linha.get(col_conferencia)) if col_conferencia else ""

        if controle_externo and col_pago_externo:
            if pd.isna(pago) or "incompleto" in conferência or "nao apurado" in conferência:
                status_pagamento = "NÃO APURADO NO CONTROLE"
            elif pd.notna(devido) and pago >= devido - 0.01:
                status_pagamento = "PAGA — CONTROLE EXTERNO"
            elif pago > 0:
                status_pagamento = "PARCIAL — CONTROLE EXTERNO"
            else:
                status_pagamento = "PENDENTE — CONTROLE EXTERNO"
        elif status_medicao in {"pago", "paga", "quitado", "quitada", "liquidado", "liquidada"}:
            status_pagamento = "STATUS DO PORTAL INDICA PAGO"
        else:
            status_pagamento = "NÃO CONFIRMADO PELO STATUS DA MEDIÇÃO"

        medidas_trabalho.append({
            "idx": int(idx),
            "numero": texto(linha.get(col_num)) if col_num else "",
            "periodo": texto(linha.get(col_periodo)) if col_periodo else "",
            "fim_periodo": data_fim_periodo(linha.get(col_periodo)) if col_periodo else pd.NaT,
            "ctef": texto(linha.get(col_ctef)) if col_ctef else "",
            "submeta": texto(linha.get(col_submeta)) if col_submeta else "",
            "valor": float(valor_periodo) if pd.notna(valor_periodo) else float("nan"),
            "glosa": float(glosa),
            "devido": float(devido) if pd.notna(devido) else float("nan"),
            "pago": float(pago) if pd.notna(pago) else float("nan"),
            "status": status_pagamento,
        })

    # Gera combinações de 1 a 3 documentos por valor. Uma combinação só vira
    # candidata se for única dentro da tolerância e os documentos não forem
    # reutilizados em outra medição.
    candidatos = []
    for medicao in medidas_trabalho:
        alvo = medicao["devido"]
        if pd.isna(alvo) or alvo <= 0 or not docs_elegiveis:
            continue
        fim = medicao["fim_periodo"]
        docs_data = []
        for doc in docs_elegiveis:
            if pd.notna(fim) and pd.notna(doc["data"]):
                dias = (doc["data"] - fim).days
                if dias < -5 or dias > 180:
                    continue
            docs_data.append(doc)
        # Para bases grandes, mantém o cruzamento computacionalmente limitado a
        # documentos individuais; nunca faz combinações potencialmente lentas.
        tamanho_maximo = 3 if len(docs_data) <= 35 else 1
        tolerancia = max(0.50, float(alvo) * 0.00005)  # 0,005% do devido ou R$ 0,50.
        combinacoes_validas = []
        for tamanho in range(1, min(tamanho_maximo, len(docs_data)) + 1):
            for combo in itertools.combinations(docs_data, tamanho):
                soma = round(sum(d["valor"] for d in combo), 2)
                diferenca = abs(soma - float(alvo))
                if diferenca <= tolerancia:
                    combinacoes_validas.append((diferenca, tamanho, combo, soma))
        combinacoes_validas.sort(key=lambda x: (x[0], x[1]))
        if combinacoes_validas:
            melhor = combinacoes_validas[0]
            empatadas = [c for c in combinacoes_validas if abs(c[0] - melhor[0]) <= 0.01 and c[1] == melhor[1]]
            candidatos.append({
                "medicao_idx": medicao["idx"], "erro": melhor[0],
                "combo": melhor[2], "soma": melhor[3],
                "ambiguo": len(empatadas) > 1,
            })

    candidatos.sort(key=lambda c: (c["erro"], len(c["combo"])))
    atribuicoes = {}
    documentos_usados = set()
    for cand in candidatos:
        if cand["ambiguo"]:
            atribuicoes[cand["medicao_idx"]] = ("AMBÍGUO — MAIS DE UMA COMBINAÇÃO POR VALOR", cand["combo"], cand["soma"])
            continue
        ids_docs = {d["idx"] for d in cand["combo"]}
        if ids_docs.intersection(documentos_usados):
            atribuicoes[cand["medicao_idx"]] = ("CONFLITO — DOCUMENTO CANDIDATO JÁ VINCULADO", cand["combo"], cand["soma"])
            continue
        documentos_usados.update(ids_docs)
        atribuicoes[cand["medicao_idx"]] = ("CORRESPONDÊNCIA CANDIDATA POR VALOR/DATA", cand["combo"], cand["soma"])

    saida = []
    for medicao in medidas_trabalho:
        atribuicao = atribuicoes.get(medicao["idx"])
        if atribuicao:
            resultado, combo, total_docs = atribuicao
            docs_texto = "; ".join(d["identificacao"] for d in combo)
            diferenca = round(float(medicao["devido"]) - float(total_docs), 2)
        else:
            resultado = "SEM CORRESPONDÊNCIA AUTOMÁTICA"
            docs_texto = ""
            total_docs = float("nan")
            diferenca = float("nan")
        saida.append({
            "NÚMERO DA MEDIÇÃO": medicao["numero"],
            "PERÍODO DA MEDIÇÃO": medicao["periodo"],
            "CTEF / CONTRATO": medicao["ctef"],
            "SUBMETA / OBJETO": medicao["submeta"],
            "VALOR MEDIDO NO PERÍODO (R$)": medicao["valor"],
            "GLOSA (R$)": medicao["glosa"],
            "VALOR DEVIDO APÓS GLOSA (R$)": medicao["devido"],
            "PAGO INFORMADO NO CONTROLE (R$)": medicao["pago"],
            "STATUS DE PAGAMENTO DA MEDIÇÃO": medicao["status"],
            "DOCUMENTOS COM VALOR COMPATÍVEL": docs_texto,
            "TOTAL DOS DOCUMENTOS CANDIDATOS (R$)": total_docs,
            "DIFERENÇA PARA O VALOR DEVIDO (R$)": diferenca,
            "RESULTADO DO CRUZAMENTO": resultado,
        })

    cruzamento = pd.DataFrame(saida, columns=colunas_saida)
    docs_vinculados = {
        d["idx"]
        for _, (resultado_vinculo, combo, _) in atribuicoes.items()
        if resultado_vinculo == "CORRESPONDÊNCIA CANDIDATA POR VALOR/DATA"
        for d in combo
    }
    docs_sem_vinculo = docs.drop(index=list(docs_vinculados), errors="ignore").copy() if not docs.empty else pd.DataFrame()
    return cruzamento, docs_sem_vinculo


def gerar_excel_individual(planilhas_por_aba):
    """Gera um arquivo Excel com abas de resumo, medições, documentos e base."""
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        for nome_aba, quadro in planilhas_por_aba.items():
            if quadro is None:
                continue
            df = quadro.copy()
            if df.empty and nome_aba not in {"Resumo", "Indicadores"}:
                continue
            # Remove timezone de datas antes de gravar no Excel.
            for coluna in df.columns:
                if pd.api.types.is_datetime64tz_dtype(df[coluna]):
                    df[coluna] = df[coluna].dt.tz_localize(None)
            df.to_excel(writer, sheet_name=str(nome_aba)[:31], index=False)
            ws = writer.book[str(nome_aba)[:31]]
            ws.freeze_panes = "A2"
            if ws.max_column and ws.max_row:
                ws.auto_filter.ref = ws.dimensions
            for coluna_celulas in ws.columns:
                letra = coluna_celulas[0].column_letter
                maior = max((len(str(c.value)) for c in coluna_celulas if c.value is not None), default=10)
                ws.column_dimensions[letra].width = min(max(maior + 2, 12), 48)
            for celulas in ws.iter_rows(min_row=2):
                for celula in celulas:
                    cabecalho = str(ws.cell(row=1, column=celula.column).value or "")
                    if "(R$)" in cabecalho and isinstance(celula.value, (int, float)):
                        celula.number_format = 'R$ #,##0.00'
                    elif "(%)" in cabecalho and isinstance(celula.value, (int, float)):
                        # Os percentuais do painel são armazenados como 1,00 para 1%,
                        # não como fração 0,01; o formato literal evita multiplicar por 100.
                        celula.number_format = '0.00"%"'
    buffer.seek(0)
    return buffer.getvalue()



def gerar_excel_quadro_geral(planilhas_por_aba, colunas_monetarias_por_aba=None):
    """Gera Excel dos quadros gerais, mantendo números, filtros e abas separadas."""
    colunas_monetarias_por_aba = colunas_monetarias_por_aba or {}
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        for nome_aba, quadro in planilhas_por_aba.items():
            df = quadro.copy() if quadro is not None else pd.DataFrame()
            df.to_excel(writer, sheet_name=str(nome_aba)[:31], index=False)
            ws = writer.book[str(nome_aba)[:31]]
            ws.freeze_panes = "A2"
            if ws.max_column and ws.max_row:
                ws.auto_filter.ref = ws.dimensions
                for celula in ws[1]:
                    celula.font = celula.font.copy(bold=True, color="FFFFFF")
                    celula.fill = __import__("openpyxl").styles.PatternFill(
                        fill_type="solid", fgColor="243447"
                    )
                    celula.alignment = __import__("openpyxl").styles.Alignment(
                        horizontal="center", vertical="center", wrap_text=True
                    )
                ws.row_dimensions[1].height = 32
            monetarias = set(colunas_monetarias_por_aba.get(nome_aba, []))
            for coluna_celulas in ws.columns:
                letra = coluna_celulas[0].column_letter
                nome_coluna = str(coluna_celulas[0].value or "")
                maior = max(
                    (len(str(c.value)) for c in coluna_celulas if c.value is not None),
                    default=10,
                )
                ws.column_dimensions[letra].width = min(max(maior + 2, 12), 42)
                for celula in coluna_celulas[1:]:
                    if nome_coluna in monetarias and isinstance(celula.value, (int, float)):
                        celula.number_format = 'R$ #,##0.00'
                    elif "(%)" in nome_coluna and isinstance(celula.value, (int, float)):
                        celula.number_format = '0.00"%"'
                    elif isinstance(celula.value, (int, float)) and nome_coluna.upper().endswith(" (%)"):
                        celula.number_format = '0.00"%"'
    buffer.seek(0)
    return buffer.getvalue()



def _valor_exportacao_quadro(valor, coluna, colunas_monetarias=None, colunas_percentuais=None):
    """Converte valores para exibição nos PDFs sem alterar os dados do Excel."""
    colunas_monetarias = set(colunas_monetarias or [])
    colunas_percentuais = set(colunas_percentuais or [])
    if coluna in colunas_monetarias:
        return moeda_apuracao(valor)
    if coluna in colunas_percentuais or "(%)" in str(coluna):
        n = numero(valor)
        return "Não apurado" if pd.isna(n) else f"{n:.2f}%".replace(".", ",")
    if valor is None:
        return ""
    try:
        if pd.isna(valor):
            return "Não apurado"
    except (TypeError, ValueError):
        pass
    if isinstance(valor, float) and valor.is_integer():
        return str(int(valor))
    return texto(valor)


def gerar_excel_quadro_formatado(
    quadro, titulo, nome_aba, filtros_texto="", colunas_monetarias=None,
    colunas_percentuais=None, aplicar_cores_situacao=False,
):
    """Gera Excel individual por quadro, com filtros, estilos e impressão paisagem."""
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    colunas_monetarias = set(colunas_monetarias or [])
    colunas_percentuais = set(colunas_percentuais or [])
    df = quadro.copy() if quadro is not None else pd.DataFrame()
    if df.empty and len(df.columns) == 0:
        df = pd.DataFrame({"Informação": ["Nenhum registro para os filtros aplicados."]})

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name=str(nome_aba)[:31], index=False, startrow=2)
        ws = writer.book[str(nome_aba)[:31]]
        max_col = max(1, len(df.columns))
        ultima_coluna = get_column_letter(max_col)

        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
        ws.cell(1, 1, titulo)
        ws.cell(1, 1).font = Font(name="Aptos Display", size=16, bold=True, color="FFFFFF")
        ws.cell(1, 1).fill = PatternFill("solid", fgColor="243447")
        ws.cell(1, 1).alignment = Alignment(vertical="center", horizontal="left")
        ws.row_dimensions[1].height = 28

        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
        ws.cell(2, 1, f"Filtros aplicados: {filtros_texto or 'Nenhum — todos os registros'}")
        ws.cell(2, 1).font = Font(name="Aptos", size=9, italic=True, color="475569")
        ws.cell(2, 1).fill = PatternFill("solid", fgColor="EAF0F6")
        ws.cell(2, 1).alignment = Alignment(vertical="center", wrap_text=True)
        ws.row_dimensions[2].height = 22

        header_row = 3
        ws.freeze_panes = "A4"
        ws.sheet_view.showGridLines = False
        ws.auto_filter.ref = f"A{header_row}:{ultima_coluna}{max(header_row, ws.max_row)}"
        ws.row_dimensions[header_row].height = 42
        ws.print_title_rows = f"1:{header_row}"
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = ws.PAPERSIZE_A3
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.page_margins.left = 0.25
        ws.page_margins.right = 0.25
        ws.page_margins.top = 0.45
        ws.page_margins.bottom = 0.45
        ws.sheet_properties.outlinePr.summaryBelow = True

        cor_cabecalho = PatternFill("solid", fgColor="243447")
        borda_fina = Side(style="hair", color="CBD5E1")
        for cell in ws[header_row]:
            cell.font = Font(name="Aptos", size=11, bold=True, color="FFFFFF")
            cell.fill = cor_cabecalho
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = Border(bottom=Side(style="medium", color="38BDF8"))

        col_status = None
        if aplicar_cores_situacao and "SITUAÇÃO" in df.columns:
            col_status = list(df.columns).index("SITUAÇÃO") + 1

        for row_idx in range(header_row + 1, ws.max_row + 1):
            status = str(ws.cell(row_idx, col_status).value or "").upper() if col_status else ""
            if status == "SEM RECURSO":
                fill = PatternFill("solid", fgColor="FEE2E2")
                font_color = "7F1D1D"
            elif status == "INTEGRAL":
                fill = PatternFill("solid", fgColor="DCFCE7")
                font_color = "14532D"
            elif status == "PARCIAL":
                fill = PatternFill("solid", fgColor="FEF3C7")
                font_color = "78350F"
            else:
                fill = PatternFill("solid", fgColor="FFFFFF" if row_idx % 2 else "F1F5F9")
                font_color = "1F2937"
            ws.row_dimensions[row_idx].height = 30
            for col_idx, cell in enumerate(ws[row_idx], start=1):
                nome_coluna = str(ws.cell(header_row, col_idx).value or "")
                cell.fill = fill
                cell.font = Font(name="Aptos", size=10.5, color=font_color)
                cell.alignment = Alignment(
                    horizontal="right" if nome_coluna in colunas_monetarias or nome_coluna in colunas_percentuais else "left",
                    vertical="center", wrap_text=True,
                )
                cell.border = Border(bottom=borda_fina)
                if nome_coluna in colunas_monetarias and isinstance(cell.value, (int, float)):
                    cell.number_format = 'R$ #,##0.00'
                elif (nome_coluna in colunas_percentuais or "(%)" in nome_coluna) and isinstance(cell.value, (int, float)):
                    cell.number_format = '0.00"%"'

        # Larguras controladas para manter os textos legíveis sem criar colunas
        # desproporcionalmente extensas. A impressão ajusta a largura à paisagem.
        for col_idx, coluna in enumerate(df.columns, start=1):
            letra = get_column_letter(col_idx)
            nome = str(coluna)
            if nome.upper() in {"NOME", "SUBMETA / OBJETO", "DOCUMENTOS COM VALOR COMPATÍVEL"}:
                largura = 34
            elif "MUNICÍPIO" in nome.upper():
                largura = 19
            elif "TC" in nome.upper() or "INSTRUMENTO" in nome.upper():
                largura = 14
            elif nome in colunas_monetarias:
                largura = 19
            elif nome in colunas_percentuais or "(%)" in nome:
                largura = 15
            else:
                largura = min(max(len(nome) + 3, 16), 28)
            ws.column_dimensions[letra].width = largura

        ws.print_area = f"A1:{ultima_coluna}{max(ws.max_row, header_row)}"
        ws.sheet_view.zoomScale = 85

    buffer.seek(0)
    return buffer.getvalue()


def gerar_pdf_quadro_formatado(
    quadro, titulo, filtros_texto="", colunas_monetarias=None,
    colunas_percentuais=None, tipo_quadro="resumo",
):
    """Gera PDF tabular A3 paisagem, com cabeçalho, cores e dados formatados."""
    df = quadro.copy() if quadro is not None else pd.DataFrame()
    colunas_monetarias = set(colunas_monetarias or [])
    colunas_percentuais = set(colunas_percentuais or [])

    largura_pagina, altura_pagina = 1190.55, 841.89  # A3 paisagem em pontos
    margem = 24
    largura_util = largura_pagina - 2 * margem
    # Fonte maior que a versão anterior: 7,5 pt nos quadros mais estreitos
    # e 7,2 pt no resumo financeiro, que possui mais colunas.
    tamanho_fonte = 7.2 if len(df.columns) >= 14 else 7.5
    entrelinha = tamanho_fonte + 2.0
    padding_x = 4
    padding_y = 4

    pesos = []
    for coluna in df.columns:
        nome = str(coluna).upper()
        if nome in {"NOME", "SUBMETA / OBJETO", "DOCUMENTOS COM VALOR COMPATÍVEL"}:
            pesos.append(2.6 if len(df.columns) < 14 else 2.1)
        elif "MUNICÍPIO" in nome:
            pesos.append(1.35)
        elif "TC" in nome or "INSTRUMENTO" in nome:
            pesos.append(0.9)
        elif coluna in colunas_monetarias:
            pesos.append(1.25)
        else:
            pesos.append(1.15)
    if not pesos:
        pesos = [1.0]
    soma_pesos = sum(pesos)
    larguras = [largura_util * peso / soma_pesos for peso in pesos]

    def escapar_pdf(valor):
        bruto = str(valor).encode("cp1252", errors="replace")
        saida = bytearray(b"(")
        for byte in bruto:
            if byte in (40, 41, 92):
                saida.extend(b"\\" + bytes([byte]))
            elif byte < 32 or byte > 126:
                saida.extend(f"\\{byte:03o}".encode("ascii"))
            else:
                saida.append(byte)
        saida.extend(b")")
        return bytes(saida)

    def quebrar(valor, largura, fonte=tamanho_fonte, max_linhas=3):
        # Aproximação conservadora para Helvetica; evita cortar nomes e cabeçalhos.
        max_chars = max(7, int((largura - 2 * padding_x) / (fonte * 0.52)))
        partes = textwrap.wrap(
            str(valor), width=max_chars, break_long_words=True,
            break_on_hyphens=False,
        ) or [""]
        if len(partes) > max_linhas:
            partes = partes[:max_linhas]
            ultima = partes[-1]
            partes[-1] = (ultima[:max(1, max_chars - 1)] + "…") if len(ultima) >= max_chars else ultima + "…"
        return partes

    def texto_pdf(comandos, valor, x, y, fonte=tamanho_fonte, negrito=False, cor=(0.12, 0.16, 0.21)):
        r, g, b = cor
        font_name = b"F2" if negrito else b"F1"
        comandos.append(
            f"{r:.3f} {g:.3f} {b:.3f} rg BT /{font_name.decode()} {fonte:.2f} Tf 1 0 0 1 {x:.2f} {y:.2f} Tm ".encode("ascii")
            + escapar_pdf(valor) + b" Tj ET"
        )

    def retangulo(comandos, x, y, w, h, cor, contorno=None):
        r, g, b = cor
        comandos.append(f"{r:.3f} {g:.3f} {b:.3f} rg {x:.2f} {y:.2f} {w:.2f} {h:.2f} re f".encode("ascii"))
        if contorno:
            cr, cg, cb = contorno
            comandos.append(f"{cr:.3f} {cg:.3f} {cb:.3f} RG 0.45 w {x:.2f} {y:.2f} {w:.2f} {h:.2f} re S".encode("ascii"))

    def formatar_linha(linha):
        saida = []
        for coluna in df.columns:
            saida.append(_valor_exportacao_quadro(linha[coluna], coluna, colunas_monetarias, colunas_percentuais))
        return saida

    def desenhar_cabecalho(comandos, topo):
        altura_cab = 34 if len(df.columns) <= 12 else 40
        x = margem
        y = topo - altura_cab
        for indice, coluna in enumerate(df.columns):
            w = larguras[indice]
            retangulo(comandos, x, y, w, altura_cab, (0.141, 0.204, 0.278), (0.78, 0.83, 0.88))
            partes = quebrar(coluna, w, fonte=7.0, max_linhas=3)
            altura_texto = len(partes) * 7.8
            y_texto = y + (altura_cab + altura_texto) / 2 - 6.0
            for parte in partes:
                texto_pdf(comandos, parte, x + padding_x, y_texto, fonte=7.0, negrito=True, cor=(1, 1, 1))
                y_texto -= 7.8
            x += w
        return y, altura_cab

    dados = [formatar_linha(linha) for _, linha in df.iterrows()]
    if df.empty:
        dados = [["Nenhum registro para os filtros aplicados."] + [""] * max(0, len(df.columns) - 1)] if len(df.columns) else [["Nenhum registro para os filtros aplicados."]]
        if not df.columns.size:
            df = pd.DataFrame(columns=["Informação"])
            larguras = [largura_util]

    paginas_comandos = []
    comandos = []
    topo = altura_pagina - 84
    altura_legend = 0

    def iniciar_pagina(numero_pagina):
        nonlocal comandos, topo
        comandos = []
        comandos.append(b"0.85 w 0.89 0.92 0.95 RG 24 811 m 1166 811 l S")
        texto_pdf(comandos, titulo, margem, 785, fonte=15, negrito=True, cor=(0.09, 0.16, 0.25))
        texto_pdf(
            comandos,
            f"Filtros: {filtros_texto or 'Nenhum — todos os registros'} | Registros: {len(df)}",
            margem, 766, fonte=8.2, cor=(0.30, 0.36, 0.43),
        )
        topo = 748
        if tipo_quadro == "gestao":
            retangulo(comandos, margem, topo - 18, 18, 12, (0.86, 0.97, 0.89), (0.48, 0.72, 0.55))
            texto_pdf(comandos, "COBRE INTEGRALMENTE", margem + 23, topo - 14, fonte=7.0, negrito=True, cor=(0.08, 0.32, 0.18))
            x2 = margem + 205
            retangulo(comandos, x2, topo - 18, 18, 12, (1.0, 0.96, 0.80), (0.85, 0.72, 0.27))
            texto_pdf(comandos, "COBRE PARCIALMENTE", x2 + 23, topo - 14, fonte=7.0, negrito=True, cor=(0.45, 0.29, 0.03))
            topo -= 28
        desenhar_cabecalho(comandos, topo)
        topo -= 34 if len(df.columns) <= 12 else 40

    iniciar_pagina(1)
    for indice_linha, valores in enumerate(dados):
        linhas_celulas = []
        max_linhas = 1
        for idx, valor in enumerate(valores):
            col = df.columns[idx] if idx < len(df.columns) else ""
            max_l = 3 if col in {"NOME", "SUBMETA / OBJETO", "DOCUMENTOS COM VALOR COMPATÍVEL"} else 2
            partes = quebrar(valor, larguras[idx], fonte=tamanho_fonte, max_linhas=max_l)
            linhas_celulas.append(partes)
            max_linhas = max(max_linhas, len(partes))
        altura_linha = max(22, max_linhas * entrelinha + 2 * padding_y)
        if topo - altura_linha < 42:
            paginas_comandos.append(comandos)
            iniciar_pagina(len(paginas_comandos) + 1)
        status = str(valores[0]).upper() if valores else ""
        if tipo_quadro == "gestao" and status == "SEM RECURSO":
            cor_fundo = (1.0, 0.88, 0.88)
            cor_texto = (0.50, 0.10, 0.10)
        elif tipo_quadro == "gestao" and status == "INTEGRAL":
            cor_fundo = (0.86, 0.97, 0.89)
            cor_texto = (0.08, 0.32, 0.18)
        elif tipo_quadro == "gestao" and status == "PARCIAL":
            cor_fundo = (1.0, 0.96, 0.80)
            cor_texto = (0.45, 0.29, 0.03)
        else:
            cor_fundo = (1.0, 1.0, 1.0) if indice_linha % 2 == 0 else (0.95, 0.97, 0.98)
            cor_texto = (0.12, 0.16, 0.21)
        x = margem
        y = topo - altura_linha
        for idx, partes in enumerate(linhas_celulas):
            w = larguras[idx]
            retangulo(comandos, x, y, w, altura_linha, cor_fundo, (0.78, 0.82, 0.86))
            y_texto = topo - padding_y - tamanho_fonte
            for parte in partes:
                texto_pdf(comandos, parte, x + padding_x, y_texto, fonte=tamanho_fonte, cor=cor_texto)
                y_texto -= entrelinha
            x += w
        topo -= altura_linha

    paginas_comandos.append(comandos)
    objetos = []
    def add_obj(conteudo):
        objetos.append(conteudo)
        return len(objetos)
    id_catalogo = add_obj(b"<< /Type /Catalog /Pages 2 0 R >>")
    id_paginas = add_obj(b"")
    id_fonte = add_obj(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>")
    id_fonte_bold = add_obj(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>")
    ids_paginas = []
    total_paginas = len(paginas_comandos)
    for numero_pagina, comandos_pagina in enumerate(paginas_comandos, start=1):
        comandos_pagina = list(comandos_pagina)
        texto_pdf(comandos_pagina, f"Página {numero_pagina}/{total_paginas}", largura_pagina - 82, 20, fonte=7.5, cor=(0.38, 0.43, 0.50))
        stream = b"\n".join(comandos_pagina)
        id_stream = add_obj(b"<< /Length " + str(len(stream)).encode("ascii") + b" >>\nstream\n" + stream + b"\nendstream")
        id_pagina = add_obj(
            f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {largura_pagina:.2f} {altura_pagina:.2f}] "
            f"/Resources << /Font << /F1 {id_fonte} 0 R /F2 {id_fonte_bold} 0 R >> >> /Contents {id_stream} 0 R >>".encode("ascii")
        )
        ids_paginas.append(id_pagina)
    kids = " ".join(f"{i} 0 R" for i in ids_paginas)
    objetos[id_paginas - 1] = f"<< /Type /Pages /Kids [{kids}] /Count {total_paginas} >>".encode("ascii")
    pdf = bytearray(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
    offsets = [0]
    for numero_objeto, objeto in enumerate(objetos, start=1):
        offsets.append(len(pdf))
        pdf.extend(f"{numero_objeto} 0 obj\n".encode("ascii"))
        pdf.extend(objeto)
        pdf.extend(b"\nendobj\n")
    inicio_xref = len(pdf)
    pdf.extend(f"xref\n0 {len(objetos) + 1}\n".encode("ascii"))
    pdf.extend(b"0000000000 65535 f \n")
    for offset in offsets[1:]:
        pdf.extend(f"{offset:010d} 00000 n \n".encode("ascii"))
    pdf.extend(
        f"trailer\n<< /Size {len(objetos) + 1} /Root {id_catalogo} 0 R >>\nstartxref\n{inicio_xref}\n%%EOF".encode("ascii")
    )
    return bytes(pdf)


def montar_linhas_pdf_quadro_geral(resumo_financeiro, gestao_pagamento, qualidade_extracao, filtros_texto):
    """Organiza todos os quadros do painel geral em relatório PDF paisagem."""
    linhas = [
        ("PAINEL GERENCIAL TRANSFEREGOV — QUADRO GERAL", 16),
        (f"Filtros aplicados: {filtros_texto or 'Nenhum — todos os convênios'}", 9),
        (f"Convênios no resumo financeiro: {len(resumo_financeiro)}", 9),
        ("", 8),
        ("1. RESUMO FINANCEIRO — UM CONVÊNIO POR LINHA", 13),
    ]
    if resumo_financeiro is None or resumo_financeiro.empty:
        linhas.append(("Nenhum convênio corresponde aos filtros aplicados.", 9))
    else:
        for _, r in resumo_financeiro.iterrows():
            municipio = texto(r.get("Município"))
            tc = texto(r.get("Convênio / TC"))
            nome = texto(r.get("Nome"))
            linhas.append((f"{municipio} — TC {tc} — {nome}", 10.5))
            linhas.append((
                f"Repasse pactuado: {moeda_apuracao(r.get('Repasse pactuado'))} | "
                f"Contrapartida financeira: {moeda_apuracao(r.get('Contrapartida financeira'))}", 8.5
            ))
            linhas.append((
                f"Empenhado: {moeda_apuracao(r.get('Empenhado'))} | "
                f"Repassado (OBs): {moeda_apuracao(r.get('Repassado (OBs)'))} | "
                f"Medido: {moeda_apuracao(r.get('Medido'))} | Glosas: {moeda_apuracao(r.get('Glosas'))}", 8.5
            ))
            linhas.append((
                f"Pago apurado: {moeda_apuracao(r.get('Pago apurado'))} | "
                f"Pago com repasse: {moeda_apuracao(r.get('Pago com repasse'))} | "
                f"Pago com contrapartida: {moeda_apuracao(r.get('Pago com contrapartida'))}", 8.5
            ))
            linhas.append((
                f"Saldo de repasse: {moeda_apuracao(r.get('Saldo de repasse'))} | "
                f"Saldo de contrapartida: {moeda_apuracao(r.get('Saldo de contrapartida'))}", 8.5
            ))
            linhas.append((
                f"Medição a pagar: {moeda_apuracao(r.get('Medição a pagar'))} | "
                f"Repasse necessário: {moeda_apuracao(r.get('Repasse necessário'))}", 8.5
            ))
            linhas.append(("", 6))

    linhas.extend([
        ("2. GESTÃO DE DISPONIBILIDADE PARA PAGAMENTO", 13),
        ("Vermelho = medição pendente sem saldo de repasse. Verde = cobre integralmente. Amarelo = cobre parcialmente.", 8.5),
    ])
    if gestao_pagamento is None or gestao_pagamento.empty:
        linhas.append(("Nenhuma oportunidade de pagamento identificada para os filtros aplicados.", 9))
    else:
        for _, r in gestao_pagamento.iterrows():
            situacao = texto(r.get("SITUAÇÃO"))
            if situacao == "SEM RECURSO":
                legenda = "VERMELHO — SEM SALDO DE REPASSE"
            elif situacao == "INTEGRAL":
                legenda = "VERDE — COBERTURA INTEGRAL"
            else:
                legenda = "AMARELO — COBERTURA PARCIAL"
            linhas.append((
                f"[{legenda}] {texto(r.get('MUNICÍPIO'))} — TC {texto(r.get(COLUNA_TC))} — {texto(r.get('NOME'))}",
                9.5,
            ))
            linhas.append((
                f"Medição a pagar: {moeda_apuracao(r.get('MEDIÇÃO A PAGAR'))} | "
                f"Repasse necessário: {moeda_apuracao(r.get('REPASSE NECESSÁRIO PARA QUITAR PENDÊNCIAS'))}", 8.5
            ))
            linhas.append((
                f"Saldo de repasse disponível: {moeda_apuracao(r.get('SALDO DE REPASSE DISPONÍVEL'))} | "
                f"Saldo de repasse a complementar: {moeda_apuracao(r.get('SALDO DE REPASSE A COMPLEMENTAR'))}", 8.5
            ))
            linhas.append(("", 6))

    linhas.extend([
        ("3. CONFERÊNCIAS E QUALIDADE DA EXTRAÇÃO", 13),
        ("Esta seção reproduz os status operacionais do quadro geral para os mesmos convênios filtrados.", 8.5),
    ])
    if qualidade_extracao is None or qualidade_extracao.empty:
        linhas.append(("Nenhum registro de conferência disponível.", 9))
    else:
        for _, r in qualidade_extracao.iterrows():
            linhas.append((
                f"{texto(r.get('MUNICÍPIO'))} — TC {texto(r.get(COLUNA_TC))} — {texto(r.get('NOME'))}", 9
            ))
            status_campos = [
                f"Extração: {texto(r.get('STATUS DA EXTRAÇÃO')) or 'Não informado'}",
                f"Empenhos: {texto(r.get('STATUS EMPENHOS')) or 'Não informado'}",
                f"OBs: {texto(r.get('STATUS OBS')) or 'Não informado'}",
                f"Medições: {texto(r.get('STATUS MEDIÇÕES')) or 'Não informado'}",
                f"Documentos: {texto(r.get('STATUS DOCUMENTOS DE LIQUIDAÇÃO')) or 'Não informado'}",
            ]
            linhas.append((" | ".join(status_campos), 8))
            if "Diferença OBs x GERCOMP" in qualidade_extracao.columns:
                linhas.append((f"Diferença OBs x GERCOMP: {moeda_apuracao(r.get('Diferença OBs x GERCOMP'))}", 8))
            linhas.append(("", 6))
    return linhas


def gerar_pdf_individual(titulo, linhas_relatorio):
    """Gera PDF textual paginado sem dependência externa, compatível com Streamlit Cloud."""
    largura_pagina, altura_pagina = 842, 595  # A4 paisagem
    linhas_formatadas = []
    for item in linhas_relatorio:
        texto_linha, tamanho = item if isinstance(item, tuple) else (item, 8.5)
        limite = 142 if tamanho <= 9 else 105
        partes = textwrap.wrap(str(texto_linha), width=limite, break_long_words=True, break_on_hyphens=False) or [""]
        for parte in partes:
            linhas_formatadas.append((parte, tamanho))
    por_pagina = []
    pagina_atual = []
    y = 558
    for linha, tamanho in linhas_formatadas:
        espacamento = 18 if tamanho >= 12 else 12
        if y - espacamento < 38:
            por_pagina.append(pagina_atual)
            pagina_atual = []
            y = 558
        pagina_atual.append((linha, tamanho, y))
        y -= espacamento
    if pagina_atual or not por_pagina:
        por_pagina.append(pagina_atual)

    def pdf_string(valor):
        dados = str(valor).encode("cp1252", errors="replace")
        saida = bytearray(b"(")
        for byte in dados:
            if byte in (40, 41, 92):
                saida.extend(b"\\" + bytes([byte]))
            elif byte < 32 or byte > 126:
                saida.extend(f"\\{byte:03o}".encode("ascii"))
            else:
                saida.append(byte)
        saida.extend(b")")
        return bytes(saida)

    objetos = []
    def add_obj(conteudo):
        objetos.append(conteudo)
        return len(objetos)

    id_catalogo = add_obj(b"<< /Type /Catalog /Pages 2 0 R >>")
    id_paginas = add_obj(b"")
    id_fonte = add_obj(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>")
    ids_paginas = []
    total_paginas = len(por_pagina)
    for numero_pagina, conteudo_linhas in enumerate(por_pagina, start=1):
        comandos = [b"BT"]
        comandos.append(b"/F1 8 Tf 1 0 0 1 790 20 Tm " + pdf_string(f"Página {numero_pagina}/{total_paginas}") + b" Tj")
        for linha, tamanho, y in conteudo_linhas:
            comandos.append(f"/F1 {tamanho:g} Tf 1 0 0 1 36 {y:g} Tm ".encode("ascii") + pdf_string(linha) + b" Tj")
        comandos.append(b"ET")
        stream = b"\n".join(comandos)
        id_stream = add_obj(b"<< /Length " + str(len(stream)).encode("ascii") + b" >>\nstream\n" + stream + b"\nendstream")
        id_pagina = add_obj(
            f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {largura_pagina} {altura_pagina}] /Resources << /Font << /F1 {id_fonte} 0 R >> >> /Contents {id_stream} 0 R >>".encode("ascii")
        )
        ids_paginas.append(id_pagina)
    kids = " ".join(f"{i} 0 R" for i in ids_paginas)
    objetos[id_paginas - 1] = f"<< /Type /Pages /Kids [{kids}] /Count {total_paginas} >>".encode("ascii")

    pdf = bytearray(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
    offsets = [0]
    for numero_objeto, objeto in enumerate(objetos, start=1):
        offsets.append(len(pdf))
        pdf.extend(f"{numero_objeto} 0 obj\n".encode("ascii"))
        pdf.extend(objeto)
        pdf.extend(b"\nendobj\n")
    inicio_xref = len(pdf)
    pdf.extend(f"xref\n0 {len(objetos) + 1}\n".encode("ascii"))
    pdf.extend(b"0000000000 65535 f \n")
    for offset in offsets[1:]:
        pdf.extend(f"{offset:010d} 00000 n \n".encode("ascii"))
    pdf.extend(
        f"trailer\n<< /Size {len(objetos) + 1} /Root {id_catalogo} 0 R >>\nstartxref\n{inicio_xref}\n%%EOF".encode("ascii")
    )
    return bytes(pdf)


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


def _configuracao_github_historico():
    """Lê o repositório e a credencial opcional para consultar o histórico remoto."""
    repositorio = os.environ.get("GITHUB_REPOSITORY", "").strip()
    token = os.environ.get("GITHUB_TOKEN", "").strip()
    branch = os.environ.get("GITHUB_BRANCH", "").strip()

    try:
        repositorio = repositorio or str(
            st.secrets.get("GITHUB_REPOSITORY", "")
        ).strip()
        token = token or str(st.secrets.get("GITHUB_TOKEN", "")).strip()
        branch = branch or str(st.secrets.get("GITHUB_BRANCH", "")).strip()
    except Exception:
        # Secrets é opcional para repositórios públicos.
        pass

    # Repositório utilizado pelo painel da CEHAB. Pode ser sobrescrito em
    # st.secrets ou nas variáveis de ambiente, sem editar o código.
    repositorio = repositorio or "engraulgondim-cyberl/painel-transferegov"
    return repositorio, token, branch


@st.cache_data(ttl=180, show_spinner=False)
def _consultar_historico_arquivo_github(
    repositorio, caminho_repositorio, hash_atual, token="", branch=""
):
    """Encontra no GitHub a revisão anterior à versão XLSX carregada no painel.

    Não presume que o último commit do repositório seja o commit do arquivo:
    compara o conteúdo do Excel carregado com as revisões do próprio arquivo.
    """
    if not repositorio or "/" not in repositorio:
        raise ValueError(
            "Repositório GitHub inválido. Use usuario/repositorio."
        )

    parametros = {"path": caminho_repositorio, "per_page": "10"}
    if branch:
        parametros["sha"] = branch
    url_commits = (
        f"https://api.github.com/repos/{repositorio}/commits?"
        f"{urlencode(parametros)}"
    )

    cabecalhos = {
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
        "User-Agent": "CEHAB-Painel-TransfereGov",
    }
    if token:
        cabecalhos["Authorization"] = f"Bearer {token}"

    def requisitar(url, accept=None):
        headers = dict(cabecalhos)
        if accept:
            headers["Accept"] = accept
        requisicao = Request(url, headers=headers)
        with urlopen(requisicao, timeout=18) as resposta:
            return resposta.read()

    try:
        resposta = requisitar(url_commits)
        commits = json.loads(resposta.decode("utf-8"))
    except HTTPError as erro:
        detalhe = ""
        try:
            detalhe = erro.read().decode("utf-8", errors="replace")[:500]
        except Exception:
            pass

        limite = erro.headers.get("X-RateLimit-Limit", "não informado")
        restante = erro.headers.get("X-RateLimit-Remaining", "não informado")
        reset = erro.headers.get("X-RateLimit-Reset", "")
        diagnostico_cota = (
            f" Cota informada pelo GitHub: limite={limite}, "
            f"restantes={restante}."
        )
        if reset:
            try:
                from datetime import datetime, timezone
                horario_reset = datetime.fromtimestamp(
                    int(reset), tz=timezone.utc
                ).astimezone(FUSO_HORARIO_PAINEL)
                diagnostico_cota += (
                    " Próxima renovação indicada pelo GitHub: "
                    f"{horario_reset.strftime('%d/%m/%Y às %H:%M')} (Recife)."
                )
            except (TypeError, ValueError, OverflowError, OSError):
                pass

        if erro.code == 401:
            raise RuntimeError(
                "GitHub rejeitou GITHUB_TOKEN (HTTP 401). O token foi enviado, "
                "mas é inválido, expirou ou não foi aceito. Gere um Fine-grained "
                "token válido e conceda Contents: Read-only ao repositório. "
                f"Detalhe: {detalhe}"
            ) from erro
        if erro.code == 404:
            raise RuntimeError(
                "GitHub retornou 404. Verifique se o repositório e o caminho "
                "do Excel estão corretos; se o repositório for privado, configure "
                "GITHUB_TOKEN nos Secrets do Streamlit."
            ) from erro
        if erro.code == 403:
            if token:
                causa = (
                    "O painel detectou GITHUB_TOKEN e enviou autenticação, mas "
                    "o GitHub bloqueou a consulta. Verifique o cabeçalho de cota "
                    "abaixo; se restantes=0, aguarde a renovação. Se a cota não "
                    "estiver esgotada, confira se o token tem acesso ao repositório."
                )
            else:
                causa = (
                    "O painel NÃO detectou GITHUB_TOKEN nos Secrets/variáveis "
                    "de ambiente do Streamlit. Cadastre-o como chave no nível "
                    "principal dos Secrets e reinicie o aplicativo."
                )
            raise RuntimeError(
                f"GitHub bloqueou a consulta (HTTP 403). {causa}"
                f"{diagnostico_cota} Detalhe: {detalhe}"
            ) from erro
        raise RuntimeError(
            f"GitHub respondeu HTTP {erro.code}. {detalhe}"
        ) from erro
    except URLError as erro:
        raise RuntimeError(
            f"Não foi possível acessar a API do GitHub: {erro.reason}"
        ) from erro

    if not isinstance(commits, list):
        raise RuntimeError("A API do GitHub não retornou uma lista de commits.")
    if len(commits) < 2:
        return None, None, (
            "O GitHub encontrou menos de duas versões desse arquivo. "
            "É necessário que a planilha tenha sido enviada em pelo menos dois commits."
        )

    caminho_url = quote(caminho_repositorio, safe="/")
    revisoes_lidas = 0
    erros_conteudo = []

    # Identifica qual commit corresponde exatamente ao Excel que o Streamlit
    # carregou. Isso também protege contra deploy atrasado ou commits recentes
    # que ainda não tenham sido refletidos no aplicativo.
    for indice, item in enumerate(commits):
        sha = str(item.get("sha", "")).strip()
        if not sha:
            continue
        url_conteudo = (
            f"https://api.github.com/repos/{repositorio}/contents/"
            f"{caminho_url}?ref={quote(sha, safe='')}"
        )
        try:
            conteudo = requisitar(url_conteudo, "application/vnd.github.raw+json")
            revisoes_lidas += 1
            if hashlib.sha256(conteudo).hexdigest() == hash_atual:
                if indice + 1 >= len(commits):
                    return None, None, (
                        "A versão carregada foi encontrada no histórico do GitHub, "
                        "mas não há uma revisão anterior disponível."
                    )
                # O próximo commit da lista é a revisão cronologicamente anterior
                # que alterou este mesmo arquivo.
                sha_anterior = str(commits[indice + 1].get("sha", "")).strip()
                url_anterior = (
                    f"https://api.github.com/repos/{repositorio}/contents/"
                    f"{caminho_url}?ref={quote(sha_anterior, safe='')}"
                )
                conteudo_anterior = requisitar(
                    url_anterior, "application/vnd.github.raw+json"
                )
                return (
                    conteudo_anterior,
                    sha_anterior,
                    "GitHub — revisão anterior do próprio consolidado",
                )
        except HTTPError as erro:
            erros_conteudo.append(f"HTTP {erro.code} ao ler {sha[:8]}")
        except (URLError, TimeoutError) as erro:
            erros_conteudo.append(f"falha de rede ao ler {sha[:8]}: {erro}")

    if erros_conteudo and revisoes_lidas == 0:
        raise RuntimeError(
            "Não foi possível recuperar o conteúdo das revisões do Excel pela "
            "API do GitHub. " + "; ".join(erros_conteudo[:3])
        )

    raise RuntimeError(
        "O Excel carregado pelo Streamlit não corresponde ao conteúdo de nenhuma "
        "das 10 revisões mais recentes encontradas no GitHub para esse caminho. "
        "Isso pode indicar caminho diferente, deploy desatualizado ou arquivo "
        "carregado manualmente em vez da cópia do repositório."
    )


def obter_versao_anterior_git(caminho_atual, bytes_atuais=None):
    """Recupera a revisão anterior usando snapshot local como fonte prioritária.

    O GitHub Actions mantém 03_RESULTADOS/consolidado_instrumentos_anterior.xlsx
    antes de cada atualização do consolidado. Isso evita depender da API do
    GitHub sem autenticação e do limite compartilhado de 60 requisições/hora.
    A API remota só é usada como contingência quando GITHUB_TOKEN está presente.
    """
    if not caminho_atual:
        return None, None, "Caminho do consolidado não identificado."

    hash_atual = hashlib.sha256(bytes_atuais).hexdigest() if bytes_atuais else ""
    for caminho_snapshot in CAMINHOS_REFERENCIA_ANTERIOR:
        try:
            if caminho_snapshot.exists():
                conteudo_snapshot = caminho_snapshot.read_bytes()
                if conteudo_snapshot and hashlib.sha256(conteudo_snapshot).hexdigest() != hash_atual:
                    return (
                        conteudo_snapshot,
                        "snapshot-local",
                        f"Arquivo de referência anterior: {caminho_snapshot}",
                    )
                if conteudo_snapshot:
                    return (
                        None,
                        None,
                        "O arquivo de referência anterior é idêntico ao consolidado atual.",
                    )
        except OSError as erro:
            snapshot_erro = f"Não foi possível ler {caminho_snapshot}: {erro}"
            break
    else:
        snapshot_erro = "Arquivo consolidado_instrumentos_anterior.xlsx não localizado."

    # O Git local continua disponível em execuções instaladas com o repositório.
    try:
        raiz_resultado = subprocess.run(
            ["git", "rev-parse", "--show-toplevel"],
            cwd=str(PASTA_APP), capture_output=True, text=True, timeout=8,
            check=True,
        )
        raiz_git = Path(raiz_resultado.stdout.strip()).resolve()
        caminho = Path(caminho_atual).resolve()
        caminho_relativo = caminho.relative_to(raiz_git).as_posix()
        historico = subprocess.run(
            ["git", "log", "--follow", "--format=%H", "-n", "2", "--", caminho_relativo],
            cwd=str(raiz_git), capture_output=True, text=True, timeout=12,
            check=True,
        )
        commits = [linha.strip() for linha in historico.stdout.splitlines() if linha.strip()]
        if len(commits) >= 2:
            commit_anterior = commits[1]
            arquivo_anterior = subprocess.run(
                ["git", "show", f"{commit_anterior}:{caminho_relativo}"],
                cwd=str(raiz_git), capture_output=True, timeout=20, check=True,
            )
            if arquivo_anterior.stdout:
                return (
                    arquivo_anterior.stdout,
                    commit_anterior,
                    "Histórico Git local — revisão anterior do consolidado",
                )
    except Exception:
        pass

    # Não consulta a API anônima: no Streamlit Cloud o limite de 60/h é
    # compartilhado pelo IP de saída e já causou bloqueios HTTP 403.
    try:
        _, token, _ = _configuracao_github_historico()
    except Exception:
        token = ""
    if token and bytes_atuais:
        try:
            caminho = Path(caminho_atual).resolve()
            raiz = PASTA_PROJETO.resolve()
            try:
                caminho_relativo = caminho.relative_to(raiz).as_posix()
            except ValueError:
                caminho_relativo = caminho.name
            repositorio, token, branch = _configuracao_github_historico()
            conteudo, sha, diagnostico = _consultar_historico_arquivo_github(
                repositorio,
                caminho_relativo,
                hash_atual,
                token,
                branch,
            )
            if conteudo:
                return conteudo, sha, diagnostico
            diagnostico_remoto = diagnostico
        except Exception as erro:
            diagnostico_remoto = str(erro)
    else:
        diagnostico_remoto = (
            "Consulta à API do GitHub não executada para evitar o limite público de "
            "requisições. Configure o workflow de preservação do consolidado para "
            "gerar automaticamente consolidado_instrumentos_anterior.xlsx."
        )

    return None, None, f"{snapshot_erro} {diagnostico_remoto}"


def _valor_evolucao(valor):
    """Converte valores do Excel para comparação estável entre versões."""
    if valor is None:
        return ""
    try:
        ausente = pd.isna(valor)
        if isinstance(ausente, bool) and ausente:
            return ""
    except (TypeError, ValueError):
        pass
    if isinstance(valor, (int, float)) and not isinstance(valor, bool):
        try:
            numero_valor = float(valor)
            if numero_valor.is_integer():
                return str(int(numero_valor))
            return format(numero_valor, ".12g")
        except (TypeError, ValueError, OverflowError):
            pass
    if hasattr(valor, "isoformat"):
        try:
            return valor.isoformat(sep=" ")
        except TypeError:
            try:
                return valor.isoformat()
            except Exception:
                pass
    return texto(valor)


def _chave_registro_evolucao(registro):
    """Monta uma identidade estável por tipo de registro e instrumento."""
    tc = _valor_evolucao(registro.get(COLUNA_TC))
    tipo = chave(registro.get(COLUNA_TIPO)) or "instrumento"
    tipo_exibicao = texto(registro.get(COLUNA_TIPO)) or "INSTRUMENTO"

    identificadores = {
        "empenho": ["NÚMERO DA NOTA DE EMPENHO"],
        "ob": ["NÚMERO DA OB"],
        "medicao": [
            "CTEF / CONTRATO", "LOTE", "SUBMETA / OBJETO", "NÚMERO DA MEDIÇÃO"
        ],
        "submeta": ["CTEF / CONTRATO", "LOTE", "SUBMETA / OBJETO"],
        "acompanhamento": ["CTEF / CONTRATO", "LOTE", "SUBMETA / OBJETO"],
        "documento de liquidacao": ["ID DOCUMENTO DE LIQUIDAÇÃO"],
    }
    colunas = identificadores.get(tipo, [])
    valores = tuple(_valor_evolucao(registro.get(coluna)) for coluna in colunas)

    if colunas and all(valores):
        identidade = valores
    elif tipo == "empenho":
        identidade = tuple(
            _valor_evolucao(registro.get(coluna))
            for coluna in ["DATA DO EMPENHO", "VALOR DO EMPENHO", "VALOR DO EMPENHO NO SIAFI"]
        )
    elif tipo == "ob":
        # A situação não integra a identidade: uma OB sem número pode mudar
        # de "aguardando emissão" para emitida sem ser tratada como outro registro.
        identidade = tuple(
            _valor_evolucao(registro.get(coluna))
            for coluna in ["DATA DE EMISSÃO DA OB", "VALOR DA OB"]
        )
    elif tipo == "medicao":
        identidade = tuple(
            _valor_evolucao(registro.get(coluna))
            for coluna in ["CTEF / CONTRATO", "LOTE", "SUBMETA / OBJETO", "PERÍODO DA MEDIÇÃO"]
        )
    elif tipo == "documento de liquidacao":
        identidade = tuple(
            _valor_evolucao(registro.get(coluna))
            for coluna in ["NÚMERO DO DOCUMENTO", "TIPO DO DOCUMENTO", "DATA DE EMISSÃO DO DOCUMENTO"]
        )
    elif tipo in {"instrumento", "controle de extracao"}:
        # Chave única por TC; os demais campos podem mudar entre extrações.
        identidade = (tipo,)
    else:
        identidade = tuple(valores)

    if not any(identidade):
        # Último recurso para linhas sem identificador: a própria composição
        # dos campos evita fundir registros distintos sem inventar uma chave.
        identidade = tuple(
            (str(coluna), valor)
            for coluna, valor in sorted(registro.items())
            if valor not in (None, "") and coluna not in {COLUNA_TC, COLUNA_TIPO}
        )
    return (tc, tipo, tuple(identidade)), tipo_exibicao


def _identificador_exibicao_evolucao(registro, tipo):
    mapa = {
        "EMPENHO": ["NÚMERO DA NOTA DE EMPENHO"],
        "OB": ["NÚMERO DA OB", "SITUAÇÃO DA OB"],
        "MEDIÇÃO": ["CTEF / CONTRATO", "NÚMERO DA MEDIÇÃO", "SUBMETA / OBJETO"],
        "SUBMETA": ["CTEF / CONTRATO", "LOTE", "SUBMETA / OBJETO"],
        "ACOMPANHAMENTO": ["CTEF / CONTRATO", "LOTE", "SUBMETA / OBJETO"],
        "DOCUMENTO DE LIQUIDAÇÃO": ["ID DOCUMENTO DE LIQUIDAÇÃO", "NÚMERO DO DOCUMENTO"],
        "INSTRUMENTO": [COLUNA_TC],
    }
    campos = mapa.get(str(tipo).upper(), [COLUNA_TC])
    partes = [f"{campo}: {_valor_evolucao(registro.get(campo))}" for campo in campos if _valor_evolucao(registro.get(campo))]
    return " | ".join(partes) or "Identificador não informado"


def _mapear_registros_evolucao(df, tipo_padrao="INSTRUMENTO"):
    """Mapeia linhas por chave de negócio e preserva duplicidades legítimas."""
    if df is None or df.empty or COLUNA_TC not in df.columns:
        return {}
    base = df.copy()
    if COLUNA_TIPO not in base.columns:
        base[COLUNA_TIPO] = tipo_padrao

    grupos = {}
    tipos = {}
    for _, linha in base.iterrows():
        registro = {str(coluna): _valor_evolucao(valor) for coluna, valor in linha.items()}
        chave_registro, tipo_exibicao = _chave_registro_evolucao(registro)
        grupos.setdefault(chave_registro, []).append(registro)
        tipos[chave_registro] = tipo_exibicao

    resultado = {}
    for chave_registro, registros in grupos.items():
        # A ordenação torna o pareamento determinístico quando o Excel contém
        # mais de uma linha com a mesma identidade de negócio.
        registros_ordenados = sorted(
            registros,
            key=lambda item: tuple(sorted(item.items())),
        )
        for indice, registro in enumerate(registros_ordenados):
            resultado[(chave_registro, indice)] = {
                "registro": registro,
                "tipo": tipos[chave_registro],
            }
    return resultado


def _tipo_evolucao_relevante(tipo):
    """Retorna o rótulo gerencial dos tipos que interessam ao acompanhamento."""
    normalizado = chave(tipo)
    mapa = {
        "empenho": "EMPENHO",
        "ob": "OB",
        "medicao": "MEDIÇÃO",
        "documento de liquidacao": "LIQUIDAÇÃO",
    }
    return mapa.get(normalizado)


def _resumo_registro_evolucao(registro, tipo):
    """Monta uma descrição curta com os dados principais do novo registro."""
    tipo_normalizado = chave(tipo)
    campos_por_tipo = {
        "empenho": [
            ("Nota de empenho", "NÚMERO DA NOTA DE EMPENHO"),
            ("Data", "DATA DO EMPENHO"),
            ("Valor", "VALOR DO EMPENHO"),
        ],
        "ob": [
            ("OB", "NÚMERO DA OB"),
            ("Data de emissão", "DATA DE EMISSÃO DA OB"),
            ("Valor", "VALOR DA OB"),
            ("Situação", "SITUAÇÃO DA OB"),
        ],
        "medicao": [
            ("Medição", "NÚMERO DA MEDIÇÃO"),
            ("Período", "PERÍODO DA MEDIÇÃO"),
            ("Contrato", "CTEF / CONTRATO"),
            ("Submeta", "SUBMETA / OBJETO"),
            ("Situação", "SITUAÇÃO DA MEDIÇÃO"),
            ("Valor do período", "CONVENENTE - PERÍODO (R$)"),
        ],
        "documento de liquidacao": [
            ("Documento", "NÚMERO DO DOCUMENTO"),
            ("Data", "DATA DE EMISSÃO DO DOCUMENTO"),
            ("Tipo", "TIPO DO DOCUMENTO"),
            ("Credor", "RAZÃO SOCIAL DO DOCUMENTO"),
            ("Valor bruto", "VALOR BRUTO DO DOCUMENTO (R$)"),
            ("Status", "STATUS DO DOCUMENTO"),
        ],
    }

    partes = []
    for rotulo, coluna in campos_por_tipo.get(tipo_normalizado, []):
        valor = _valor_evolucao(registro.get(coluna))
        if not valor:
            continue
        if "VALOR" in coluna or "(R$)" in coluna:
            try:
                valor_numerico = float(valor.replace(",", "."))
                valor = "R$ " + f"{valor_numerico:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
            except (TypeError, ValueError):
                pass
        partes.append(f"{rotulo}: {valor}")
    return " | ".join(partes) or "Registro incluído no TransfereGov."


def _identificar_pendencia_evolucao(registro, tipo):
    """Identifica pendência de negócio, sem considerar falhas de extração."""
    tipo_normalizado = chave(tipo)

    if tipo_normalizado == "ob":
        campos = ["SITUAÇÃO DA OB"]
        termos = ("aguardando", "processamento", "tramitacao", "emissao pendente", "pendente", "pendencia")
    elif tipo_normalizado == "medicao":
        campos = ["FASE / INTERPRETAÇÃO DA SITUAÇÃO", "SITUAÇÃO DA MEDIÇÃO"]
        termos = ("pendente", "pendencia", "em analise", "analise")
    elif tipo_normalizado == "documento de liquidacao":
        campos = ["STATUS DO DOCUMENTO"]
        termos = ("pendente", "pendencia")
    else:
        return None

    for campo in campos:
        valor = _valor_evolucao(registro.get(campo))
        normalizado = chave(valor)
        if valor and any(termo in normalizado for termo in termos):
            return campo, valor
    return None


def comparar_planilhas_evolucao(planilhas_atuais, planilhas_anteriores):
    """Compara somente novidades operacionais e novas pendências de negócio.

    A aba CONTROLE DE EXTRAÇÃO é deliberadamente ignorada: datas, horários,
    status de leitura, paginação e detalhes técnicos não são novidades gerenciais.
    """
    def obter_operacionais(planilhas):
        if "DADOS OPERACIONAIS" in planilhas:
            return planilhas["DADOS OPERACIONAIS"]
        if "CONSOLIDADO" in planilhas:
            return planilhas["CONSOLIDADO"]
        return next(iter(planilhas.values())) if planilhas else pd.DataFrame()

    df_atual = obter_operacionais(planilhas_atuais)
    df_anterior = obter_operacionais(planilhas_anteriores)
    atual_completo = _mapear_registros_evolucao(df_atual, "INSTRUMENTO")
    anterior_completo = _mapear_registros_evolucao(df_anterior, "INSTRUMENTO")

    # Mantém apenas empenhos, OBs, medições efetivas e documentos de liquidação.
    atual = {
        chave_item: item for chave_item, item in atual_completo.items()
        if _tipo_evolucao_relevante(item.get("tipo"))
    }
    anterior = {
        chave_item: item for chave_item, item in anterior_completo.items()
        if _tipo_evolucao_relevante(item.get("tipo"))
    }

    chaves_atual = set(atual)
    chaves_anterior = set(anterior)
    adicionados = chaves_atual - chaves_anterior
    compartilhados = chaves_atual & chaves_anterior
    detalhes = []
    tcs_com_novidades = set()
    contagem_novos = {}
    pendencias_novas = 0

    def incluir(acao, item, campo="", valor_anterior="", valor_atual=""):
        registro = item["registro"]
        tipo = item["tipo"]
        tc = registro.get(COLUNA_TC, "")
        identificador = _identificador_exibicao_evolucao(registro, tipo)
        detalhes.append({
            "ORIGEM": "DADOS OPERACIONAIS",
            "ALTERAÇÃO": acao,
            "TC": tc,
            "TIPO": tipo,
            "REGISTRO": identificador,
            "CAMPO": campo,
            "VERSÃO ANTERIOR": valor_anterior,
            "VERSÃO ATUAL": valor_atual,
        })
        if tc:
            tcs_com_novidades.add(str(tc))

    # Novos registros: quatro categorias operacionais, sem submetas genéricas
    # nem linhas de acompanhamento técnico.
    for chave_item in sorted(adicionados, key=lambda k: str(k)):
        item = atual[chave_item]
        rotulo_tipo = _tipo_evolucao_relevante(item["tipo"])
        if not rotulo_tipo:
            continue
        acoes = {
            "EMPENHO": "NOVO EMPENHO",
            "OB": "NOVA OB",
            "MEDIÇÃO": "NOVA MEDIÇÃO",
            "LIQUIDAÇÃO": "NOVA LIQUIDAÇÃO",
        }
        registro = item["registro"]
        incluir(
            acoes[rotulo_tipo],
            item,
            "Dados do registro",
            "",
            _resumo_registro_evolucao(registro, item["tipo"]),
        )
        contagem_novos[rotulo_tipo] = contagem_novos.get(rotulo_tipo, 0) + 1

        # Uma nova OB ou medição já pode nascer pendente. Registra também a
        # pendência, para destacá-la no resumo gerencial sem perder a categoria.
        pendencia_atual = _identificar_pendencia_evolucao(registro, item["tipo"])
        if pendencia_atual:
            campo, situacao = pendencia_atual
            incluir("NOVA PENDÊNCIA", item, campo, "Registro novo", situacao)
            pendencias_novas += 1

    # Em registros já existentes, ignora alterações cadastrais e metadados.
    # Só registra a transição de uma situação normal para uma situação pendente.
    for chave_item in sorted(compartilhados, key=lambda k: str(k)):
        item_atual = atual[chave_item]
        item_anterior = anterior[chave_item]
        pendencia_atual = _identificar_pendencia_evolucao(
            item_atual["registro"], item_atual["tipo"]
        )
        if not pendencia_atual:
            continue
        pendencia_anterior = _identificar_pendencia_evolucao(
            item_anterior["registro"], item_anterior["tipo"]
        )
        if pendencia_anterior:
            continue
        campo, situacao_atual = pendencia_atual
        situacao_anterior = _valor_evolucao(item_anterior["registro"].get(campo))
        incluir(
            "NOVA PENDÊNCIA",
            item_atual,
            campo,
            situacao_anterior or "Sem pendência identificada",
            situacao_atual,
        )
        pendencias_novas += 1

    detalhes_df = pd.DataFrame(detalhes)
    if not detalhes_df.empty:
        detalhes_df = detalhes_df.drop_duplicates().sort_values(
            ["TC", "ALTERAÇÃO", "TIPO", "REGISTRO"],
            kind="stable",
        ).reset_index(drop=True)
    else:
        detalhes_df = pd.DataFrame(columns=[
            "ORIGEM", "ALTERAÇÃO", "TC", "TIPO", "REGISTRO", "CAMPO",
            "VERSÃO ANTERIOR", "VERSÃO ATUAL",
        ])

    atuais_tc = {
        _valor_evolucao(valor)
        for valor in df_atual.get(COLUNA_TC, pd.Series(dtype=object)).tolist()
        if _valor_evolucao(valor)
    }
    anteriores_tc = {
        _valor_evolucao(valor)
        for valor in df_anterior.get(COLUNA_TC, pd.Series(dtype=object)).tolist()
        if _valor_evolucao(valor)
    }

    por_tipo = [
        {"TIPO": tipo, "NOVOS": quantidade, "PENDÊNCIAS NOVAS": 0}
        for tipo, quantidade in sorted(contagem_novos.items())
    ]
    if pendencias_novas:
        por_tipo.append({
            "TIPO": "PENDÊNCIA",
            "NOVOS": 0,
            "PENDÊNCIAS NOVAS": pendencias_novas,
        })

    return {
        "novos_instrumentos": len(atuais_tc - anteriores_tc),
        "instrumentos_removidos": len(anteriores_tc - atuais_tc),
        "instrumentos_atualizados": len(tcs_com_novidades),
        "tcs_novos": sorted(atuais_tc - anteriores_tc),
        "tcs_removidos": sorted(anteriores_tc - atuais_tc),
        "tcs_com_alteracoes": sorted(tcs_com_novidades),
        "registros_novos": len(adicionados),
        "registros_alterados": 0,
        "registros_removidos": 0,
        "pendencias_novas": pendencias_novas,
        "detalhes": detalhes_df,
        "por_tipo": pd.DataFrame(por_tipo, columns=["TIPO", "NOVOS", "PENDÊNCIAS NOVAS"]),
        "sem_alteracoes": detalhes_df.empty,
    }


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
        "Caminho esperado no repositório: 03_RESULTADOS/"
        "consolidado_instrumentos.xlsx"
    )
    st.stop()

try:
    planilhas = carregar_planilhas(bytes_excel)
    dados, instrumentos, controle, formato = preparar_fontes(planilhas)
except Exception as erro:
    st.error(f"Não foi possível ler a planilha: {erro}")
    st.stop()

# Compara o consolidado atual com o snapshot anterior mantido pelo GitHub Actions.
# O upload manual também é comparado ao mesmo snapshot, quando disponível.
_hash_consolidado_atual = hashlib.sha256(bytes_excel).hexdigest()
_bytes_consolidado_anterior = None
_origem_versao_anterior = ""
_commit_versao_anterior = None
_diagnostico_versao_anterior = ""

if caminho_encontrado is not None:
    (
        _bytes_consolidado_anterior,
        _commit_versao_anterior,
        _diagnostico_versao_anterior,
    ) = obter_versao_anterior_git(caminho_encontrado, bytes_excel)
elif bytes_excel:
    # O upload manual também pode ser comparado ao snapshot anterior do repositório.
    caminho_referencia = PASTA_PROJETO / "03_RESULTADOS" / "consolidado_instrumentos.xlsx"
    (
        _bytes_consolidado_anterior,
        _commit_versao_anterior,
        _diagnostico_versao_anterior,
    ) = obter_versao_anterior_git(caminho_referencia, bytes_excel)

if _bytes_consolidado_anterior:
    if _commit_versao_anterior == "snapshot-local":
        _origem_versao_anterior = _diagnostico_versao_anterior
    else:
        _origem_versao_anterior = (
            _diagnostico_versao_anterior
            + " — commit " + str(_commit_versao_anterior)[:8]
        )

if not _bytes_consolidado_anterior:
    _referencia_sessao = st.session_state.get("_referencia_evolucao_consolidado")
    if (
        isinstance(_referencia_sessao, dict)
        and _referencia_sessao.get("hash") != _hash_consolidado_atual
        and _referencia_sessao.get("bytes")
    ):
        _bytes_consolidado_anterior = _referencia_sessao["bytes"]
        _origem_versao_anterior = "Última versão carregada nesta sessão"

_evolucao_consolidado = None
_erro_evolucao_consolidado = ""
if _bytes_consolidado_anterior:
    try:
        _planilhas_anteriores = carregar_planilhas(_bytes_consolidado_anterior)
        _evolucao_consolidado = comparar_planilhas_evolucao(
            planilhas, _planilhas_anteriores
        )
    except Exception as erro:
        _erro_evolucao_consolidado = str(erro)

# Guarda uma referência para que a próxima atualização possa ser comparada,
# inclusive quando o ambiente de hospedagem não expuser o histórico Git.
st.session_state["_referencia_evolucao_consolidado"] = {
    "hash": _hash_consolidado_atual,
    "bytes": bytes_excel,
    "nome": nome_fonte,
}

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
    st.caption(f"Localização da fonte: {nome_fonte}")
    st.caption(f"Formato identificado: {formato}")
    st.caption(f"Convênios carregados: {instrumentos[COLUNA_TC].nunique()}")
    _snapshot_disponivel = any(p.exists() for p in CAMINHOS_REFERENCIA_ANTERIOR)
    st.caption(
        "Referência anterior: "
        + ("arquivo localizado" if _snapshot_disponivel else "aguardando criação no GitHub")
    )

    st.divider()
    st.subheader("Evolução dos dados")
    if _evolucao_consolidado is not None:
        st.caption(f"Comparação com: {_origem_versao_anterior}")
        st.write(
            f"**{_evolucao_consolidado['instrumentos_atualizados']}** convênio(s) com novidades operacionais"
        )
        st.write(
            f"**{_evolucao_consolidado['novos_instrumentos']}** novo(s) convênio(s)  ·  "
            f"**{_evolucao_consolidado['instrumentos_removidos']}** removido(s)"
        )

        _detalhes_evolucao = _evolucao_consolidado["detalhes"]
        _tcs_com_alteracoes = _evolucao_consolidado.get("tcs_com_alteracoes", [])
        st.write(
            f"**{_evolucao_consolidado.get('registros_novos', 0)}** novo(s) registro(s) operacional(is)  ·  "
            f"**{_evolucao_consolidado.get('pendencias_novas', 0)}** nova(s) pendência(s)"
        )

        if _tcs_com_alteracoes:
            st.markdown("**Convênios com novidades operacionais**")
            for _tc_evolucao in _tcs_com_alteracoes:
                _grupo_tc = _detalhes_evolucao[
                    _detalhes_evolucao["TC"].astype(str) == str(_tc_evolucao)
                ].copy()
                _ficha_tc = instrumentos[
                    instrumentos[COLUNA_TC].astype(str) == str(_tc_evolucao)
                ]
                _rotulo_tc = f"TC {_tc_evolucao}"
                if not _ficha_tc.empty:
                    _linha_tc = _ficha_tc.iloc[0]
                    _municipio_tc = extrair_municipio(
                        _linha_tc, cadastro_externo, str(_tc_evolucao)
                    )
                    _nome_tc = texto(_linha_tc.get("NOME", ""))
                    _rotulo_tc += f" — {_municipio_tc}" if _municipio_tc else ""
                    if _nome_tc:
                        _rotulo_tc += f" — {_nome_tc}"
                with st.expander(
                    f"{_rotulo_tc} ({len(_grupo_tc)} novidade(s))",
                    expanded=False,
                ):
                    for _indice_alt, _alteracao in _grupo_tc.head(100).iterrows():
                        _acao_alt = texto(_alteracao.get("ALTERAÇÃO", ""))
                        _tipo_alt = texto(_alteracao.get("TIPO", ""))
                        _campo_alt = texto(_alteracao.get("CAMPO", ""))
                        _registro_alt = texto(_alteracao.get("REGISTRO", ""))
                        _valor_anterior_alt = texto(_alteracao.get("VERSÃO ANTERIOR", ""))
                        _valor_atual_alt = texto(_alteracao.get("VERSÃO ATUAL", ""))

                        st.markdown(f"**{_acao_alt} — {_tipo_alt}**")
                        if _registro_alt:
                            st.caption(_registro_alt)

                        if _acao_alt == "NOVA PENDÊNCIA":
                            if _valor_anterior_alt:
                                st.markdown(f"**Situação anterior:** {_valor_anterior_alt}")
                            st.markdown(f"**Pendência identificada:** {_valor_atual_alt or 'Situação pendente'}")
                        elif _valor_atual_alt:
                            st.write(_valor_atual_alt)
                        st.divider()

                    if len(_grupo_tc) > 100:
                        st.caption(
                            f"Exibidas 100 de {len(_grupo_tc)} novidades deste convênio."
                        )
        else:
            st.success("Nenhum novo empenho, OB, medição, liquidação ou nova pendência identificado.")

        _tcs_novos = _evolucao_consolidado.get("tcs_novos", [])
        if _tcs_novos:
            with st.expander(f"Novos convênios ({len(_tcs_novos)})"):
                for _tc_novo in _tcs_novos:
                    st.write(f"TC {_tc_novo}")
        _tcs_removidos = _evolucao_consolidado.get("tcs_removidos", [])
        if _tcs_removidos:
            with st.expander(f"Convênios removidos ({len(_tcs_removidos)})"):
                for _tc_removido in _tcs_removidos:
                    st.write(f"TC {_tc_removido}")

        with st.expander("Resumo das novidades operacionais"):
            st.write(
                f"Novos registros: **{_evolucao_consolidado.get('registros_novos', 0)}**  ·  "
                f"Novas pendências: **{_evolucao_consolidado.get('pendencias_novas', 0)}**"
            )
            if not _evolucao_consolidado["por_tipo"].empty:
                st.dataframe(
                    _evolucao_consolidado["por_tipo"],
                    use_container_width=True,
                    hide_index=True,
                )
    elif _erro_evolucao_consolidado:
        st.warning(f"Não foi possível comparar as versões: {_erro_evolucao_consolidado}")
    else:
        if _diagnostico_versao_anterior:
            st.info(
                "A versão anterior ainda não está disponível. O painel precisa do "
                "arquivo consolidado_instrumentos_anterior.xlsx, criado pelo workflow "
                "de preservação do histórico no GitHub."
            )
            st.caption(_diagnostico_versao_anterior)
        else:
            st.info("A leitura atual será usada como referência até existir uma versão anterior.")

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

    filtros_ativos = []
    if municipios_selecionados:
        filtros_ativos.append("Municípios: " + ", ".join(municipios_selecionados))
    if busca_tc.strip():
        filtros_ativos.append(f"TC contém: {busca_tc.strip()}")
    if busca_nome.strip():
        filtros_ativos.append(f"Nome contém: {busca_nome.strip()}")
    filtros_texto = " | ".join(filtros_ativos)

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

    # Downloads exclusivos deste quadro, preservando os filtros ativos.
    colunas_monetarias_resumo = [
        "Repasse pactuado", "Contrapartida financeira", "Empenhado", "Repassado (OBs)",
        "Medido", "Glosas", "Pago apurado", "Pago com repasse", "Pago com contrapartida",
        "Saldo de repasse", "Saldo de contrapartida", "Medição a pagar", "Repasse necessário",
    ]
    excel_resumo = gerar_excel_quadro_formatado(
        quadro_filtrado,
        "Resumo financeiro — um convênio por linha",
        "Resumo financeiro",
        filtros_texto,
        colunas_monetarias=colunas_monetarias_resumo,
    )
    pdf_resumo = gerar_pdf_quadro_formatado(
        quadro_filtrado,
        "RESUMO FINANCEIRO — UM CONVÊNIO POR LINHA",
        filtros_texto,
        colunas_monetarias=colunas_monetarias_resumo,
        tipo_quadro="resumo",
    )
    st.markdown("**Baixar este quadro**")
    resumo_excel_col, resumo_pdf_col = st.columns(2)
    resumo_excel_col.download_button(
        "Baixar resumo em Excel",
        data=excel_resumo,
        file_name="resumo_financeiro_transferegov.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
        key="download_resumo_financeiro_excel",
    )
    resumo_pdf_col.download_button(
        "Baixar resumo em PDF",
        data=pdf_resumo,
        file_name="resumo_financeiro_transferegov.pdf",
        mime="application/pdf",
        use_container_width=True,
        key="download_resumo_financeiro_pdf",
    )

    # O quadro de gestão recebe os mesmos filtros aplicados ao resumo financeiro.
    tcs_filtrados = (
        quadro_filtrado["Convênio / TC"].astype(str).drop_duplicates().tolist()
        if "Convênio / TC" in quadro_filtrado.columns else []
    )
    oportunidades_todas = construir_oportunidades_pagamento(indicadores)
    if oportunidades_todas.empty:
        oportunidades_pagamento = oportunidades_todas.copy()
    else:
        oportunidades_pagamento = oportunidades_todas[
            oportunidades_todas[COLUNA_TC].astype(str).isin(tcs_filtrados)
        ].copy()

    with st.expander("Gestão de disponibilidade para pagamento", expanded=False):
        st.caption(
            "Identifica obras com medições pendentes e saldo estimado de repasse disponível. "
            "A análise é feita individualmente para cada Termo de Compromisso (TC). "
            "Os mesmos filtros do resumo financeiro são aplicados a esta tabela."
        )

        if oportunidades_pagamento.empty:
            st.info(
                "Não há obras com medição pendente igual ou superior a R$ 1.000,00 "
                "com situação de saldo de repasse classificável nos dados disponíveis."
            )
        else:
            quantidade_sem_recurso = int(oportunidades_pagamento["SITUAÇÃO"].eq("SEM RECURSO").sum())
            quantidade_integral = int(oportunidades_pagamento["SITUAÇÃO"].eq("INTEGRAL").sum())
            quantidade_parcial = int(oportunidades_pagamento["SITUAÇÃO"].eq("PARCIAL").sum())

            metrica1, metrica2, metrica3 = st.columns(3)
            metrica1.metric("Obras sem saldo de repasse", quantidade_sem_recurso)
            metrica2.metric("Obras com cobertura integral", quantidade_integral)
            metrica3.metric("Obras com cobertura parcial", quantidade_parcial)

            st.markdown(
                """
                <div style="display:flex; flex-wrap:wrap; gap:12px; margin:8px 0 12px 0;">
                    <div style="display:flex; align-items:center; gap:8px; padding:8px 12px; border:1px solid #ef9a9a; border-radius:6px; background:#fee2e2; color:#7f1d1d;">
                        <span style="display:inline-block; width:13px; height:13px; border-radius:3px; background:#dc2626;"></span>
                        <strong>VERMELHO — Há medição pendente, mas não há saldo de repasse disponível.</strong>
                    </div>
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
                "Linhas vermelhas indicam saldo de repasse inferior a R$ 1.000,00, considerado insuficiente para a obra. "
                "A classificação considera 100% de repasse quando não há contrapartida financeira, "
                "99% para contrapartida de 1% e 99,85% para contrapartida de 0,15%. "
                "Nos convênios com contrapartida, a cor representa a cobertura da parcela de repasse; "
                "não confirma a disponibilidade da contrapartida. A avaliação não substitui a conferência "
                "do saldo bancário e dos documentos de cada medição."
            )

            # Downloads exclusivos da tabela de gestão, mantendo o destaque verde/amarelo.
            colunas_monetarias_gestao = [
                "MEDIÇÃO A PAGAR", "REPASSE NECESSÁRIO PARA QUITAR PENDÊNCIAS",
                "SALDO DE REPASSE DISPONÍVEL", "CAPACIDADE ESTIMADA DE PAGAMENTO",
                "SALDO DE REPASSE A COMPLEMENTAR",
            ]
            colunas_percentuais_gestao = ["COBERTURA DO REPASSE (%)"]
            excel_gestao = gerar_excel_quadro_formatado(
                oportunidades_pagamento,
                "Gestão de disponibilidade para pagamento",
                "Gestão de pagamento",
                filtros_texto,
                colunas_monetarias=colunas_monetarias_gestao,
                colunas_percentuais=colunas_percentuais_gestao,
                aplicar_cores_situacao=True,
            )
            pdf_gestao = gerar_pdf_quadro_formatado(
                oportunidades_pagamento,
                "GESTÃO DE DISPONIBILIDADE PARA PAGAMENTO",
                filtros_texto,
                colunas_monetarias=colunas_monetarias_gestao,
                colunas_percentuais=colunas_percentuais_gestao,
                tipo_quadro="gestao",
            )
            st.markdown("**Baixar este quadro**")
            gestao_excel_col, gestao_pdf_col = st.columns(2)
            gestao_excel_col.download_button(
                "Baixar gestão em Excel",
                data=excel_gestao,
                file_name="gestao_disponibilidade_pagamento_transferegov.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="download_gestao_pagamento_excel",
            )
            gestao_pdf_col.download_button(
                "Baixar gestão em PDF",
                data=pdf_gestao,
                file_name="gestao_disponibilidade_pagamento_transferegov.pdf",
                mime="application/pdf",
                use_container_width=True,
                key="download_gestao_pagamento_pdf",
            )

    colunas_status = [
        "MUNICÍPIO", COLUNA_TC, "NOME", "STATUS DA EXTRAÇÃO", "STATUS EMPENHOS",
        "STATUS OBS", "STATUS MEDIÇÕES", "ORIGEM DAS MEDIÇÕES",
        "STATUS DOCUMENTOS DE LIQUIDAÇÃO", "DIFERENÇA OBs X GERCOMP",
    ]
    status_view = indicadores[[c for c in colunas_status if c in indicadores.columns]].copy()
    status_view.rename(columns={"DIFERENÇA OBs X GERCOMP": "Diferença OBs x GERCOMP"}, inplace=True)
    if COLUNA_TC in status_view.columns:
        status_view = status_view[status_view[COLUNA_TC].astype(str).isin(tcs_filtrados)].copy()

    with st.expander("Conferências e qualidade da extração"):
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

    st.caption(
        "Pesquise diretamente no campo abaixo: ao abrir a lista e digitar, "
        "as opções serão filtradas pelo número do TC ou pela identificação do convênio."
    )
    tc_selecionado = st.selectbox(
        "Pesquisar e selecionar município / convênio",
        options=lista_tcs,
        format_func=lambda tc: nomes_por_tc.get(str(tc), str(tc)),
        index=None,
        placeholder="Digite o número do TC (ex.: 96...) ou o município",
        key="tc_individual_unico_v3",
    )
    if tc_selecionado is None:
        st.info("Digite parte do número do instrumento e selecione um convênio na lista.")
        st.stop()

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

    # Bases por instrumento para a conciliação e os arquivos de exportação.
    eh_controle_externo_individual = chave(ficha.get("STATUS MEDIÇÕES", "")) == "controle externo"
    medicoes_individuais_exportacao = (
        filtrar_tc(medicoes_externas, tc_selecionado)
        if eh_controle_externo_individual
        else linhas_tipo(dados, tc_selecionado, "MEDIÇÃO")
    )
    documentos_individuais_exportacao = linhas_tipo(dados, tc_selecionado, "DOCUMENTO DE LIQUIDAÇÃO")
    conciliacao_medicoes_documentos, documentos_sem_vinculo = construir_conciliacao_medicoes_documentos(
        medicoes_individuais_exportacao,
        documentos_individuais_exportacao,
        controle_externo=eh_controle_externo_individual,
    )

    tab_ficha, tab_financeiro, tab_obras, tab_reajustes, tab_documentos, tab_conciliacao, tab_controle, tab_base = st.tabs([
        "Ficha e situação",
        "Empenhos e OBs",
        "Obras e medições",
        "Reajustes — controle externo",
        "Documentos de liquidação",
        "Medições x liquidações",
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

    with tab_conciliacao:
        st.markdown("**Conciliação individual entre medições e documentos de liquidação**")
        st.caption(
            "A análise considera somente documentos ativos e elegíveis para o total pago. "
            "Como o documento extraído não possui campo próprio de número da medição, CTEF ou submeta, "
            "o vínculo por valor/data é apresentado como candidato e exige conferência com a nota fiscal e a OB."
        )
        if conciliacao_medicoes_documentos.empty:
            st.info("Não há medições suficientes para montar a conciliação deste instrumento.")
        else:
            if eh_controle_externo_individual:
                pagas_controle = int(conciliacao_medicoes_documentos["STATUS DE PAGAMENTO DA MEDIÇÃO"].eq("PAGA — CONTROLE EXTERNO").sum())
                parciais_controle = int(conciliacao_medicoes_documentos["STATUS DE PAGAMENTO DA MEDIÇÃO"].eq("PARCIAL — CONTROLE EXTERNO").sum())
                pendentes_controle = int(conciliacao_medicoes_documentos["STATUS DE PAGAMENTO DA MEDIÇÃO"].eq("PENDENTE — CONTROLE EXTERNO").sum())
                c1, c2, c3 = st.columns(3)
                c1.metric("Medições pagas — controle externo", pagas_controle)
                c2.metric("Medições com pagamento parcial", parciais_controle)
                c3.metric("Medições pendentes", pendentes_controle)
            else:
                correspondencias = int(conciliacao_medicoes_documentos["RESULTADO DO CRUZAMENTO"].eq("CORRESPONDÊNCIA CANDIDATA POR VALOR/DATA").sum())
                c1, c2, c3 = st.columns(3)
                c1.metric("Medições analisadas", len(conciliacao_medicoes_documentos))
                c2.metric("Correspondências candidatas", correspondencias)
                c3.metric("Sem vínculo automático", len(conciliacao_medicoes_documentos) - correspondencias)
            colunas_conciliacao = [
                "NÚMERO DA MEDIÇÃO", "PERÍODO DA MEDIÇÃO", "CTEF / CONTRATO",
                "SUBMETA / OBJETO", "VALOR MEDIDO NO PERÍODO (R$)", "GLOSA (R$)",
                "VALOR DEVIDO APÓS GLOSA (R$)", "PAGO INFORMADO NO CONTROLE (R$)",
                "STATUS DE PAGAMENTO DA MEDIÇÃO", "DOCUMENTOS COM VALOR COMPATÍVEL",
                "TOTAL DOS DOCUMENTOS CANDIDATOS (R$)", "DIFERENÇA PARA O VALOR DEVIDO (R$)",
                "RESULTADO DO CRUZAMENTO",
            ]
            colunas_conciliacao = [c for c in colunas_conciliacao if c in conciliacao_medicoes_documentos.columns]
            mostrar_tabela(
                conciliacao_medicoes_documentos[colunas_conciliacao],
                [c for c in colunas_conciliacao if "(R$)" in c],
                520,
            )
            if not eh_controle_externo_individual:
                st.warning(
                    "A extração do TransfereGov não informa diretamente qual documento quitou cada medição. "
                    "A correspondência por valor/data é apenas uma indicação para conferência; não deve ser "
                    "tratada isoladamente como comprovação de pagamento. Medições sem correspondência podem "
                    "ter sido pagas por vários documentos, parcialmente ou em datas diferentes."
                )
            else:
                st.caption(
                    "Para este instrumento, o status de pagamento é calculado a partir da situação da medição "
                    "e do valor de pagamento parcial informado na planilha externa. Os documentos compatíveis "
                    "são uma conferência complementar, não substituem o controle externo."
                )
            if not documentos_sem_vinculo.empty:
                with st.expander(f"Documentos sem correspondência automática ({len(documentos_sem_vinculo)})"):
                    cols_sem_vinculo = [c for c in [
                        "ID DOCUMENTO DE LIQUIDAÇÃO", "DATA DE EMISSÃO DO DOCUMENTO",
                        "NÚMERO DO DOCUMENTO", "TIPO DO DOCUMENTO",
                        "RAZÃO SOCIAL DO DOCUMENTO", "VALOR CONSIDERADO NO TOTAL PAGO (R$)",
                        "VALOR BRUTO DO DOCUMENTO (R$)", "STATUS DO DOCUMENTO",
                    ] if c in documentos_sem_vinculo.columns]
                    mostrar_tabela(documentos_sem_vinculo[cols_sem_vinculo], [c for c in cols_sem_vinculo if "(R$)" in c], 320)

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

    # Exportações da análise individual: CSV (compatibilidade), Excel (abas) e PDF.
    indicadores_exportaveis = [
        ("Valor global", "VALOR GLOBAL"),
        ("Valor de repasse pactuado", "VALOR DE REPASSE"),
        ("Contrapartida financeira pactuada", "CONTRAPARTIDA FINANCEIRA PACTUADA"),
        ("Total empenhado", "TOTAL EMPENHADO"),
        ("Total repassado — OBs", "TOTAL REPASSADO (SOMA DAS OBs)"),
        ("Total medido", "TOTAL MEDIDO"),
        ("Total glosado", "TOTAL GLOSADO"),
        ("Total pago apurado", "TOTAL PAGO (CONSIDERADO)"),
        ("Pago estimado com repasse", "TOTAL PAGO ESTIMADO COM REPASSE"),
        ("Pago estimado com contrapartida", "TOTAL PAGO ESTIMADO COM CONTRAPARTIDA"),
        ("Saldo estimado de repasse", "SALDO ESTIMADO DE REPASSE"),
        ("Saldo estimado de contrapartida", "SALDO ESTIMADO DE CONTRAPARTIDA"),
        ("Medição a pagar", "PENDENTE DE PAGAMENTO (MEDIDO - DOCUMENTOS)"),
        ("Repasse necessário", "PENDENTE DE REPASSE (MEDIDO - OBs)"),
    ]
    resumo_exportacao = pd.DataFrame([
        {"MUNICÍPIO": municipio_tc, "Nº DO INSTRUMENTO": str(tc_selecionado), "NOME": nome_tc, "OBJETO": objeto_tc}
    ])
    indicadores_exportacao = pd.DataFrame([
        {"INDICADOR": rotulo, "CAMPO": campo, "VALOR": indicador.get(campo)}
        for rotulo, campo in indicadores_exportaveis
        if campo in indicador.index
    ])
    empenhos_exportacao = linhas_tipo(dados_tc, tc_selecionado, "EMPENHO")
    obs_exportacao = linhas_tipo(dados_tc, tc_selecionado, "OB")
    controle_exportacao = filtrar_tc(controle, tc_selecionado)
    planilhas_exportacao = {
        "Resumo": resumo_exportacao,
        "Indicadores": indicadores_exportacao,
        "Medições": medicoes_individuais_exportacao,
        "Conciliação": conciliacao_medicoes_documentos,
        "Documentos": documentos_individuais_exportacao,
        "Empenhos": empenhos_exportacao,
        "OBs": obs_exportacao,
        "Controle": controle_exportacao,
        "Dados operacionais": dados_tc,
    }
    excel_individual = gerar_excel_individual(planilhas_exportacao)
    csv = dados_tc.to_csv(index=False, sep=";", decimal=",", encoding="utf-8-sig").encode("utf-8-sig")

    linhas_pdf = [
        (f"ANÁLISE INDIVIDUAL — {municipio_tc} — TC {tc_selecionado}", 15),
        (nome_tc, 11),
        (objeto_tc, 9),
        ("", 8),
        ("RESUMO FINANCEIRO", 12),
    ]
    for rotulo, campo in indicadores_exportaveis:
        if campo in indicador.index:
            valor = indicador.get(campo)
            valor_texto = moeda_apuracao(valor) if "SALDO" in campo or "ESTIMADO" in campo else moeda(valor)
            linhas_pdf.append((f"{rotulo}: {valor_texto}", 8.5))
    linhas_pdf.extend([( "", 8), ("EMPENHOS", 12)])
    if empenhos_exportacao.empty:
        linhas_pdf.append(("Nenhum empenho extraído para este instrumento.", 8.5))
    else:
        for _, linha in empenhos_exportacao.iterrows():
            linhas_pdf.append((
                f"Empenho {texto(linha.get('NÚMERO DO EMPENHO'))} | Data: {texto(linha.get('DATA DO EMPENHO'))} | "
                f"Valor: {moeda(linha.get('VALOR DO EMPENHO'))}", 8.5
            ))
    linhas_pdf.extend([( "", 8), ("ORDENS BANCÁRIAS", 12)])
    if obs_exportacao.empty:
        linhas_pdf.append(("Nenhuma OB extraída para este instrumento.", 8.5))
    else:
        for _, linha in obs_exportacao.iterrows():
            linhas_pdf.append((
                f"OB {texto(linha.get('NÚMERO DA OB'))} | Data: {texto(linha.get('DATA DE EMISSÃO DA OB'))} | "
                f"Valor: {moeda(linha.get('VALOR DA OB'))} | Situação: {texto(linha.get('SITUAÇÃO DA OB'))}", 8.5
            ))
    linhas_pdf.extend([( "", 8), ("CONCILIAÇÃO DE MEDIÇÕES E DOCUMENTOS", 12)])
    if conciliacao_medicoes_documentos.empty:
        linhas_pdf.append(("Não há dados suficientes de medição para cruzamento.", 8.5))
    else:
        for _, linha in conciliacao_medicoes_documentos.iterrows():
            numero_med = texto(linha.get("NÚMERO DA MEDIÇÃO")) or "Sem número"
            linhas_pdf.append((f"Medição {numero_med} | Período: {texto(linha.get('PERÍODO DA MEDIÇÃO'))}", 9.5))
            linhas_pdf.append((
                f"CTEF: {texto(linha.get('CTEF / CONTRATO'))} | Submeta: {texto(linha.get('SUBMETA / OBJETO'))}", 8.5
            ))
            linhas_pdf.append((
                f"Devido após glosa: {moeda(linha.get('VALOR DEVIDO APÓS GLOSA (R$)'))} | "
                f"Status: {texto(linha.get('STATUS DE PAGAMENTO DA MEDIÇÃO'))}", 8.5
            ))
            linhas_pdf.append((
                f"Documentos candidatos: {texto(linha.get('DOCUMENTOS COM VALOR COMPATÍVEL')) or 'Nenhum'} | "
                f"Resultado: {texto(linha.get('RESULTADO DO CRUZAMENTO'))}", 8.5
            ))
    linhas_pdf.extend([( "", 8), ("DOCUMENTOS DE LIQUIDAÇÃO", 12)])
    if documentos_individuais_exportacao.empty:
        linhas_pdf.append(("Nenhum documento de liquidação extraído para este instrumento.", 8.5))
    else:
        for _, linha in documentos_individuais_exportacao.iterrows():
            numero_doc = texto(linha.get("NÚMERO DO DOCUMENTO")) or texto(linha.get("ID DOCUMENTO DE LIQUIDAÇÃO")) or "Sem identificação"
            linhas_pdf.append((
                f"Documento {numero_doc} | Data: {texto(linha.get('DATA DE EMISSÃO DO DOCUMENTO'))} | "
                f"Tipo: {texto(linha.get('TIPO DO DOCUMENTO'))}", 8.5
            ))
            linhas_pdf.append((
                f"Favorecido: {texto(linha.get('RAZÃO SOCIAL DO DOCUMENTO'))} | "
                f"Valor considerado: {moeda(linha.get('VALOR CONSIDERADO NO TOTAL PAGO (R$)'))} | "
                f"Status: {texto(linha.get('STATUS DO DOCUMENTO'))}", 8.5
            ))
    linhas_pdf.extend([
        ("", 8),
        ("NOTA METODOLÓGICA", 12),
        ("A correspondência entre documentos e medições é sugerida por compatibilidade de valores e datas.", 8.5),
        ("Os documentos extraídos não possuem vínculo direto com o número da medição, CTEF ou submeta.", 8.5),
        ("Portanto, a correspondência candidata deve ser conferida com a nota fiscal, a medição e a OB.", 8.5),
    ])
    pdf_individual = gerar_pdf_individual(
        f"Relatório TransfereGov — TC {tc_selecionado}", linhas_pdf
    )

    st.markdown("**Exportar dados desta análise individual**")
    ex1, ex2, ex3 = st.columns(3)
    ex1.download_button(
        "Baixar CSV", data=csv,
        file_name=f"transferegov_{tc_selecionado}.csv", mime="text/csv",
        use_container_width=True,
    )
    ex2.download_button(
        "Baixar Excel", data=excel_individual,
        file_name=f"transferegov_{tc_selecionado}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )
    ex3.download_button(
        "Baixar PDF", data=pdf_individual,
        file_name=f"transferegov_{tc_selecionado}.pdf", mime="application/pdf",
        use_container_width=True,
    )
