"""
Módulo: src/bpc_rmv.py
Projeto: Gerador RMA Gestão — Cadastro Único & Frequência (CRAS Sul)

Descrição:
    Lê de forma independente (somente leitura) a planilha BPC-RMV.xls,
    extraindo apenas os indicadores agregados da aba selecionada (ex.: BPCs
    atualizados, desatualizados, não cadastrados e óbitos), sem mesclar
    ou alterar nenhuma planilha original.

Entradas:
    - Caminho do arquivo BPC-RMV.xls (ou .xlsx / .xlsm).
    - Nome da aba/unidade desejada (ex.: 'SUL', 'NORTE', 'LESTE', 'ZONA RURAL', 'GERAL').

Saídas:
    - Dicionário com contagens agregadas e identificação da aba de origem
      (sem dados pessoais — LGPD).

Autor: Juliano França da Mata
Unidade: CRAS Sul — Campo Belo/MG
Licença: Todos os direitos reservados (Copyright © 2026 Juliano França da Mata)
"""

import unicodedata
import pandas as pd


def _normalizar(texto) -> str:
    """
    Padroniza uma string para facilitar buscas por expressão regular.
    Remove acentos, converte para maiúsculas e elimina espaços nas extremidades.

    Args:
        texto: Valor bruto da célula da planilha (texto, nulo ou número).

    Returns:
        str: Texto normalizado em maiúsculas sem acentuação, ou string vazia.
    """
    if not isinstance(texto, str):
        return ""
    return "".join(
        c for c in unicodedata.normalize("NFD", texto)
        if unicodedata.category(c) != "Mn"
    ).upper().strip()


def extrair_resumo_bpc(caminho_bpc: str, aba: str = "SUL") -> dict:
    """
    Extrai os totais de situação cadastral dos beneficiários BPC/RMV
    da aba informada, sem modificar o arquivo de origem.

    Args:
        caminho_bpc (str): Caminho completo do arquivo BPC-RMV.xls/.xlsx.
        aba (str): Nome da aba correspondente à unidade (padrão: 'SUL').

    Returns:
        dict: Dicionário com ABA_ORIGEM e contagens agregadas de BPC/RMV.
    """
    df = pd.read_excel(caminho_bpc, sheet_name=aba)
    if df.empty or "Situacao Cadastral" not in df.columns:
        return {}

    sit = df["Situacao Cadastral"].apply(_normalizar)
    esp = df["Especie Ben."].apply(_normalizar) if "Especie Ben." in df.columns else pd.Series("", index=df.index)
    obito = df["ÓBITO"].apply(_normalizar) if "ÓBITO" in df.columns else pd.Series("", index=df.index)

    is_bpc_rmv = esp.str.contains(r"BPC|RMV", regex=True)
    is_desat = sit.str.contains(r"DESATUALIZADO", regex=True)
    is_nao_cad = sit.str.contains(r"NAO CADASTRADO", regex=True)
    is_atual = sit.str.contains(r"\bATUALIZADO\b", regex=True) & ~is_desat
    is_obito = obito == "SIM"

    return {
        "ABA_ORIGEM": aba,
        "BPC_RMV_TOTAL": int(is_bpc_rmv.sum()),
        "BPC_RMV_ATUALIZADOS": int((is_bpc_rmv & is_atual).sum()),
        "BPC_RMV_DESATUALIZADOS": int((is_bpc_rmv & is_desat).sum()),
        "BPC_RMV_NAO_CADASTRADOS": int((is_bpc_rmv & is_nao_cad).sum()),
        "BPC_RMV_OBITOS": int((is_bpc_rmv & is_obito).sum()),
    }
    