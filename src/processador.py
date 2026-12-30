"""
Módulo: src/processador.py
Projeto: Gerador RMA Gestão — Cadastro Único & Frequência (CRAS Sul)

Descrição:
    Motor de leitura, normalização de texto e categorização estatística dos
    atendimentos do Cadastro Único. Separa atendimentos na Unidade (CRAS) e
    In Loco (domiciliar), além de cruzar as colunas INTENCAO e OBS para
    contabilizar programas e benefícios (BPC, PBF, ProUni, FIES, etc.).
    Trata múltiplos benefícios BPC na mesma família (ex.: '2 BPC', '3 BPC',
    'BPC IDOSO / BPC DEFICIENTE', '2 BPC IDOSO / 1 BPC DEFICIENTE').
    Também agrupa demandas por Unidade de Saúde (PSF) e faixa horária (HORAS)
    para o Painel de Apoio com gráficos.

Entradas:
    - Planilha Excel anual (.xlsx) com abas mensais (JANEIRO a DEZEMBRO).

Saídas:
    - Dicionário estruturado contendo as métricas agregadas por mês.
    - Dicionário estruturado com a distribuição anual por PSF e HORAS.

Autor: Juliano França da Mata
Unidade: CRAS Sul — Campo Belo/MG
Licença: Todos os direitos reservados (Copyright © 2026 Juliano França da Mata)
"""

import re
import unicodedata
import pandas as pd


# Ordem padrão das abas mensais esperadas na planilha anual
MESES_ORDEM = [
    "JANEIRO", "FEVEREIRO", "MARÇO", "ABRIL", "MAIO", "JUNHO",
    "JULHO", "AGOSTO", "SETEMBRO", "OUTUBRO", "NOVEMBRO", "DEZEMBRO"
]

# Chaves padronizadas que compõem o dicionário de saída de cada mês
CHAVES_METRICAS = [
    # Unidade e In Loco
    "INC_UNID", "ATU_UNID", "TOT_UNID",
    "BPC_UNID", "PBF_UNID", "UNI_UNID",
    "ATU_INLOCO", "INC_INLOCO", "TOT_INLOCO",
    "BPC_INLOCO", "PBF_INLOCO", "UNI_INLOCO",
    # Consultas, Exclusões e Tipos de Consulta
    "CONSULTAS_TOT", "EXCLUSOES",
    "CONS_CAD_UNICO", "CONS_SIBEC", "CONS_IMPRESSAO", "CONS_GOV_APP",
    "CONS_OUTROS",
    # BPC Detalhado
    "BPC_IDOSO", "BPC_DEF", "BPC_NAO_DEF", "BPC_TOTAL",
    # Programas e Demandas
    "CART_IDOSO", "TAR_SOCIAL", "PE_MEIA", "GAS_POVO",
    "CONCURSO", "SEG_DEFESO", "ID_JOVEM", "PROUNI", "FIES",
    "OXIGENIO", "INSS",
]

# Mapeamento de variações de digitação para nomes padronizados de PSF
MAPA_PSF_ALIASES = {
    "VILA ESOLASTICA": "VILA ESCOLASTICA",
    "VILA ETINA": "VILA ETNA",
    "VILA SAO FRANCISCO": "SAO FRANCISCO",
    "VILA SAO LUIZ": "SAO LUIZ",
    "RURAL": "ZONA RURAL",
    "RIBEIRAO STO ANTONIO": "RIBEIRAO SANTO ANTONIO",
}


def normalizar(texto) -> str:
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


def _normalizar_psf(valor) -> str:
    """Normaliza o nome do PSF e unifica variações conhecidas de digitação."""
    psf = normalizar(valor)
    if not psf or psf in ("-", "N/A", "NA", "S/I", "SEM PSF", "NAO INFORMADO"):
        return ""
    return MAPA_PSF_ALIASES.get(psf, psf)


def _contar_bpc_linha(texto: str) -> dict:
    """
    Identifica a quantidade de benefícios BPC em um mesmo atendimento.
    Suporta 2, 3, 4 ou mais BPCs na mesma casa, em formatos como:
      - 'BPC' -> total 1 (nao_def 1)
      - '2 BPC' / '3X BPC' -> total 2 / 3
      - '2 BPC IDOSO' -> total 2 (idoso 2)
      - 'BPC IDOSO / BPC DEFICIENTE' -> total 2 (idoso 1, def 1)
      - '2 BPC IDOSO / 1 BPC DEFICIENTE' -> total 3 (idoso 2, def 1)
      - 'BPC IDOSO / BPC DEF / BPC DEF' -> total 3 (idoso 1, def 2)
    """
    if not texto or not re.search(r"\bBPC\b", texto):
        return {"total": 0, "idoso": 0, "def": 0, "nao_def": 0}

    # Divide por separadores comuns (/, +, ,, ;, ou " E ") para analisar cada menção
    partes = [p.strip() for p in re.split(r"[/+,;]|(?:\bE\b)", texto) if "BPC" in p]

    idoso = 0
    deficiente = 0
    nao_def = 0

    if len(partes) > 1:
        for parte in partes:
            m = re.search(r"\b(\d+)\s*(?:X\s*)?BPC\b", parte)
            qtd = int(m.group(1)) if m else 1
            if "IDOSO" in parte:
                idoso += qtd
            elif "DEF" in parte:
                deficiente += qtd
            else:
                nao_def += qtd
        total = idoso + deficiente + nao_def
        return {"total": total, "idoso": idoso, "def": deficiente, "nao_def": nao_def}

    # Caso único ou sem separadores
    m = re.search(r"\b(\d+)\s*(?:X\s*)?BPC\b", texto)
    qtd_explicita = int(m.group(1)) if m else 0
    tem_idoso = bool(re.search(r"BPC.*IDOSO|IDOSO.*BPC", texto))
    tem_def = bool(re.search(r"BPC.*DEF|DEF.*BPC", texto))

    if tem_idoso and not tem_def:
        idoso = qtd_explicita if qtd_explicita > 1 else 1
        total = idoso
    elif tem_def and not tem_idoso:
        deficiente = qtd_explicita if qtd_explicita > 1 else 1
        total = deficiente
    elif tem_idoso and tem_def:
        idoso = 1
        deficiente = 1
        total = max(qtd_explicita, 2)
        nao_def = max(0, total - 2)
    else:
        nao_def = qtd_explicita if qtd_explicita > 1 else 1
        total = nao_def

    return {"total": total, "idoso": idoso, "def": deficiente, "nao_def": nao_def}


def processar_aba_mes(df: pd.DataFrame) -> dict:
    """
    Lê os registros de uma única aba mensal e calcula todas as métricas do RMA.
    Separa atendimentos na Unidade (CRAS) e In Loco (domiciliar) e cruza as
    colunas INTENCAO e OBS para capturar programas mesmo em caso de digitação cruzada.

    Args:
        df (pd.DataFrame): DataFrame carregado da aba do mês.

    Returns:
        dict: Dicionário com a contagem de cada chave definida em CHAVES_METRICAS.
    """
    # Retorna tudo zerado caso a aba esteja vazia ou sem a coluna principal
    if df.empty or "SERVICO" not in df.columns:
        return {k: 0 for k in CHAVES_METRICAS}

    # Descarta linhas totalmente em branco (sem nome e sem serviço)
    df = df.dropna(subset=["NOME", "SERVICO"], how="all").copy()
    if df.empty:
        return {k: 0 for k in CHAVES_METRICAS}

    # Normaliza as colunas utilizadas nas regras de negócio
    df["SERV_N"] = df["SERVICO"].apply(normalizar)
    df["OBS_N"] = df["OBS"].apply(normalizar) if "OBS" in df.columns else ""
    df["INT_N"] = df["INTENCAO"].apply(normalizar) if "INTENCAO" in df.columns else ""

    # Concatena INTENCAO + OBS para tolerar digitação cruzada entre as colunas
    texto_busca = df["INT_N"] + " " + df["OBS_N"]

    # Local de atendimento: In Loco = Domiciliar; demais (ex.: CRAS) = Unidade
    is_inloco = df["OBS_N"].str.contains(r"DOMICILIAR|IN LOCO|VISITA", regex=True)
    is_unidade = ~is_inloco

    # Tipo de serviço principal
    is_inc = df["SERV_N"].str.contains(r"INCLUSAO|CADASTRAMENTO", regex=True)
    is_atu = df["SERV_N"].str.contains(r"ATUALIZACAO", regex=True)
    is_con = df["SERV_N"].str.contains(r"CONSULTA", regex=True)
    is_exc = df["SERV_N"].str.contains(r"EXCLUSAO", regex=True)
    is_cad_valido = is_inc | is_atu

    # Presença de BPC (por atendimento/família para BPC_UNID e BPC_INLOCO)
    is_bpc = texto_busca.str.contains(r"\bBPC\b", regex=True)

    # Contagem detalhada de BPC (considerando múltiplos benefícios na mesma casa)
    bpc_idoso_tot = 0
    bpc_def_tot = 0
    bpc_nao_def_tot = 0
    bpc_total_benef = 0

    for t in texto_busca:
        c = _contar_bpc_linha(t)
        bpc_idoso_tot += c["idoso"]
        bpc_def_tot += c["def"]
        bpc_nao_def_tot += c["nao_def"]
        bpc_total_benef += c["total"]

    is_pbf = texto_busca.str.contains(r"\bPBF\b|BOLSA FAMILIA", regex=True)

    # Unipessoal (desconsidera registros explicitamente marcados como não unipessoal)
    is_unipessoal = (
        df["OBS_N"].str.contains(r"UNIPESSOAL", regex=True) &
        ~df["OBS_N"].str.contains(r"N UNIPESSOAL|NAO UNIPESSOAL", regex=True)
    )

    # Subtipos de Consulta / Impressão / SIBEC / Gov.br
    cons_sibec = is_con & texto_busca.str.contains(r"SIBEC", regex=True)
    cons_impressao = is_con & texto_busca.str.contains(r"IMPRESSAO|COMPROVANTE|FOLHA RESUMO", regex=True)
    cons_gov = is_con & texto_busca.str.contains(r"GOV\.?BR|\bGOV\b|SENHA GOV|APP", regex=True)
    cons_cad = is_con & texto_busca.str.contains(r"CADASTRO UNICO|CADATRO UNICO|CADUNICO", regex=True)
    cons_outros = is_con & ~(cons_sibec | cons_impressao | cons_gov | cons_cad)

    # Consolida todas as contagens em inteiros nativos do Python
    return {
        # Unidade (CRAS)
        "INC_UNID": int((is_unidade & is_inc).sum()),
        "ATU_UNID": int((is_unidade & is_atu).sum()),
        "TOT_UNID": int((is_unidade & is_cad_valido).sum()),
        "BPC_UNID": int((is_unidade & is_cad_valido & is_bpc).sum()),
        "PBF_UNID": int((is_unidade & is_cad_valido & is_pbf).sum()),
        "UNI_UNID": int((is_unidade & is_cad_valido & is_unipessoal).sum()),
        # In Loco (Domiciliar)
        "ATU_INLOCO": int((is_inloco & is_atu).sum()),
        "INC_INLOCO": int((is_inloco & is_inc).sum()),
        "TOT_INLOCO": int((is_inloco & is_cad_valido).sum()),
        "BPC_INLOCO": int((is_inloco & is_cad_valido & is_bpc).sum()),
        "PBF_INLOCO": int((is_inloco & is_cad_valido & is_pbf).sum()),
        "UNI_INLOCO": int((is_inloco & is_cad_valido & is_unipessoal).sum()),
        # Consultas e Exclusões
        "CONSULTAS_TOT": int(is_con.sum()),
        "EXCLUSOES": int(is_exc.sum()),
        "CONS_CAD_UNICO": int(cons_cad.sum()),
        "CONS_SIBEC": int(cons_sibec.sum()),
        "CONS_IMPRESSAO": int(cons_impressao.sum()),
        "CONS_GOV_APP": int(cons_gov.sum()),
        "CONS_OUTROS": int(cons_outros.sum()),
        # BPC Detalhado (considera múltiplos benefícios por família)
        "BPC_IDOSO": bpc_idoso_tot,
        "BPC_DEF": bpc_def_tot,
        "BPC_NAO_DEF": bpc_nao_def_tot,
        "BPC_TOTAL": bpc_total_benef,
        # Programas / Demandas Intersetoriais
        "CART_IDOSO": int(texto_busca.str.contains(r"CART.*IDOSO|CARTEIRA.*IDOSO", regex=True).sum()),
        "TAR_SOCIAL": int(texto_busca.str.contains(r"TAR.*SOCIAL|TARIFA.*SOCIAL|TSEE", regex=True).sum()),
        "PE_MEIA": int(texto_busca.str.contains(r"PE.*MEIA", regex=True).sum()),
        "GAS_POVO": int(texto_busca.str.contains(r"GAS.*POVO|AUXILIO GAS", regex=True).sum()),
        "CONCURSO": int(texto_busca.str.contains(r"CONCURSO", regex=True).sum()),
        "SEG_DEFESO": int(texto_busca.str.contains(r"DEFESO|PESCADOR", regex=True).sum()),
        "ID_JOVEM": int(texto_busca.str.contains(r"ID.*JOVEM|IDJOVEM", regex=True).sum()),
        "PROUNI": int(texto_busca.str.contains(r"\bPROUNI\b", regex=True).sum()),
        "FIES": int(texto_busca.str.contains(r"\bFIES\b", regex=True).sum()),
        "OXIGENIO": int(texto_busca.str.contains(r"OXIGENIO", regex=True).sum()),
        "INSS": int(texto_busca.str.contains(r"\bINSS\b", regex=True).sum()),
    }


def extrair_dados_anuais(caminho_excel: str) -> dict:
    """
    Percorre todas as abas mensais (JANEIRO a DEZEMBRO) da planilha anual.
    Meses sem aba correspondente recebem dicionário zerado automaticamente.

    Args:
        caminho_excel (str): Caminho completo do arquivo .xlsx.

    Returns:
        dict: Dicionário no formato { "JANEIRO": {metricas}, ... }.
    """
    xl = pd.ExcelFile(caminho_excel)
    dados = {}
    for mes in MESES_ORDEM:
        if mes in xl.sheet_names:
            dados[mes] = processar_aba_mes(xl.parse(mes))
        else:
            dados[mes] = {k: 0 for k in CHAVES_METRICAS}
    return dados


def _extrair_hora_cheia(valor) -> int | None:
    """
    Extrai a hora cheia (0..23) de células de horário no Excel
    (datetime.time, Timestamp ou string '08:30', '8h15', etc.).
    """
    if pd.isna(valor):
        return None
    if hasattr(valor, "hour"):
        return int(valor.hour)
    s = str(valor).strip()
    if not s:
        return None
    m = re.search(r"\b(\d{1,2})[:hH]", s)
    if m:
        hora = int(m.group(1))
        if 0 <= hora <= 23:
            return hora
    return None


def _valor_contagem(item: tuple) -> int:
    """Retorna o valor numérico de um par (chave, contagem) para ordenação."""
    return item[1]


def extrair_painel_apoio(caminho_excel: str) -> dict:
    """
    Percorre todas as abas mensais (JANEIRO a DEZEMBRO) da planilha anual e
    agrupa o total de atendimentos por Unidade de Saúde (PSF) e por faixa
    horária (HORAS), sem expor dados pessoais (LGPD).

    Returns:
        dict: {
            "TOTAL_REGISTROS": int,
            "MESES_COM_DADOS": list[str],
            "PSF": dict[str, int],            # ordenado do maior para o menor
            "HORAS": dict[int, int],          # ordenado da menor hora para a maior
            "SEM_PSF": int,
            "SEM_HORA": int,
        }
    """
    xl = pd.ExcelFile(caminho_excel)
    cont_psf: dict[str, int] = {}
    cont_horas: dict[int, int] = {}
    total_registros = 0
    sem_psf = 0
    sem_hora = 0
    meses_com_dados = []

    for mes in MESES_ORDEM:
        if mes not in xl.sheet_names:
            continue
        df = xl.parse(mes)
        if df.empty or "SERVICO" not in df.columns:
            continue

        col_drop = [c for c in ("NOME", "SERVICO") if c in df.columns]
        df = df.dropna(subset=col_drop, how="all").copy()
        if df.empty:
            continue

        meses_com_dados.append(mes)
        total_registros += len(df)

        # Contagem por PSF (com normalização de nomes similares)
        if "PSF" in df.columns:
            for val in df["PSF"]:
                psf_norm = _normalizar_psf(val)
                if not psf_norm:
                    sem_psf += 1
                else:
                    cont_psf[psf_norm] = cont_psf.get(psf_norm, 0) + 1
        else:
            sem_psf += len(df)

        # Contagem por faixa horária (HORAS)
        if "HORAS" in df.columns:
            for val in df["HORAS"]:
                hora = _extrair_hora_cheia(val)
                if hora is None:
                    sem_hora += 1
                else:
                    cont_horas[hora] = cont_horas.get(hora, 0) + 1
        else:
            sem_hora += len(df)

    psf_ordenado = dict(sorted(cont_psf.items(), key=_valor_contagem, reverse=True))
    horas_ordenado = dict(sorted(cont_horas.items()))

    return {
        "TOTAL_REGISTROS": total_registros,
        "MESES_COM_DADOS": meses_com_dados,
        "PSF": psf_ordenado,
        "HORAS": horas_ordenado,
        "SEM_PSF": sem_psf,
        "SEM_HORA": sem_hora,
    }
    