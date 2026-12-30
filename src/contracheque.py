"""
Módulo: src/contracheque.py
Projeto: Gerador RMA Gestão — Cadastro Único & Frequência (CRAS Sul)

Descrição:
    Extrai e consolida registros financeiros dos contracheques em PDF emitidos
    pelo sistema Atende.Net / IPM Sistemas (Prefeitura Municipal de Campo Belo/MG).
    Separa automaticamente Folha Mensal, Adiantamento/Parcela de 13º Salário e
    verbas de Férias (1/3 constitucional e médias), além de Abono Estudantil,
    Horas Extras pagas, Outros Proventos (Bônus, Diferenças etc.), Descontos
    e Salário Líquido.
    Inclui quadro completo de auditoria discriminando TODAS as verbas de cada
    recibo para apresentação transparente à gestão e demais servidores.

Entradas:
    - Pasta contendo os contracheques em formato PDF (dados/contra_cheque).
    - meta_responsavel (dict | None): opcional, nome, cargo, matrícula e setor
      para personalização do cabeçalho do PDF.

Saídas:
    - Dicionário estruturado com registros mensais, férias, 13º e lista de verbas.
    - Arquivo PDF com o resumo anual consolidado e detalhamento completo por verba.

Autor: Juliano França da Mata
Unidade: CRAS Sul — Campo Belo/MG
Licença: Todos os direitos reservados (Copyright © 2026 Juliano França da Mata)
"""

import os
import re
from datetime import datetime
from pypdf import PdfReader
from reportlab.lib.pagesizes import letter, landscape
from reportlab.lib import colors
from reportlab.lib.styles import ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak


MESES_MAP = {
    1: "JANEIRO", 2: "FEVEREIRO", 3: "MARÇO", 4: "ABRIL",
    5: "MAIO", 6: "JUNHO", 7: "JULHO", 8: "AGOSTO",
    9: "SETEMBRO", 10: "OUTUBRO", 11: "NOVEMBRO", 12: "DEZEMBRO"
}

PADRAO_PERIODO_INLINE = re.compile(r"Per[íi]odo\s+Folha:?\s*(\d{2})/(\d{4})", re.IGNORECASE)
PADRAO_PERIODO_CABECALHO = re.compile(r"(?<!\d/)(0[1-9]|1[0-2])/(20\d{2})(?!\d)")
PADRAO_TIPO = re.compile(r"Tipo\s+Folha:?\s*(.*?)(?:\s+Chave\s+Recibo|\n|$)", re.IGNORECASE)

PADRAO_VERBA = re.compile(
    r"^(\d{2,5})\s+([A-ZÀ-Úa-zà-ú0-9./%\-\s]+?)\s+"
    r"(\d{1,3}(?:[.,]\d{3})*[.,]\d{2}|\d+[.,]\d{2})\s+"
    r"(\d{1,3}(?:[.,]\d{3})*[.,]\d{2}|\d+[.,]\d{2})"
)

CODIGOS_DESCONTO = {"201", "202", "203", "204", "205", "210", "211"}
TERMOS_DESCONTO = (
    "INSS", "I.N.S.S.", "IRRF", "I.R.R.F.",
    "DESCONTO", "CONSIGN", "FALTA", "ATRASO", "PENSAO", "PENSÃO"
)


def _para_float(valor_str: str) -> float:
    """Converte string monetária brasileira (ex.: '2.033,27' ou '2.016.93') em float."""
    s = valor_str.strip()
    if not s:
        return 0.0
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    elif s.count(".") > 1:
        partes = s.split(".")
        s = "".join(partes[:-1]) + "." + partes[-1]
    return float(s)


def _formatar_brl(valor: float) -> str:
    """Formata um float no padrão monetário brasileiro (ex.: R$ 2.033,27)."""
    if valor == 0:
        return "-"
    s = f"{valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"R$ {s}"


def _eh_desconto(codigo: str, descricao: str) -> bool:
    """Identifica se a verba corresponde a desconto (ex.: INSS, IRRF)."""
    if codigo in CODIGOS_DESCONTO:
        return True
    desc_up = descricao.upper()
    for termo in TERMOS_DESCONTO:
        if termo in desc_up:
            return True
    return False


def _extrair_periodo(texto_limpo: str) -> tuple[int, int] | None:
    """Extrai (mês, ano) do contracheque no formato do Atende.Net / IPM Sistemas."""
    m_inline = PADRAO_PERIODO_INLINE.search(texto_limpo)
    if m_inline:
        return int(m_inline.group(1)), int(m_inline.group(2))

    bloco_cab = texto_limpo.split("Cód. Verba")[0]
    for linha in bloco_cab.splitlines():
        if "BANCO" in linha.upper() or re.search(r"\d{5,}-\d{2}", linha):
            m_cab = PADRAO_PERIODO_CABECALHO.search(linha)
            if m_cab:
                return int(m_cab.group(1)), int(m_cab.group(2))

    m_fb = PADRAO_PERIODO_CABECALHO.search(bloco_cab)
    if m_fb:
        return int(m_fb.group(1)), int(m_fb.group(2))

    return None


def _extrair_contracheque_pdf(caminho_pdf: str) -> dict | None:
    """
    Lê um único contracheque em PDF do sistema Atende.Net / IPM Sistemas e
    retorna os valores consolidados e a lista completa de verbas daquele recibo.
    """
    reader = PdfReader(caminho_pdf)
    texto = "\n".join(page.extract_text() or "" for page in reader.pages)
    texto_limpo = texto.replace("|", " ")

    periodo = _extrair_periodo(texto_limpo)
    if not periodo:
        return None

    mes_num, ano = periodo
    mes_nome = MESES_MAP.get(mes_num, f"MÊS {mes_num:02d}")

    m_tipo = PADRAO_TIPO.search(texto_limpo)
    tipo_raw = m_tipo.group(1).strip() if m_tipo else ""
    if not tipo_raw or tipo_raw.upper().startswith("CHAVE") or tipo_raw.upper().startswith("BANCO"):
        if re.search(r"ADIANTAMENTO\s+13|13[°º]?\s*SAL[ÁA]RIO", texto_limpo, re.IGNORECASE):
            tipo_raw = "Adiantamento 13º Salário"
        else:
            tipo_raw = "Mensal"

    tipo_upper = tipo_raw.upper()
    if "13" in tipo_upper or "DECIMO" in tipo_upper or "DÉCIMO" in tipo_upper:
        categoria = "DECIMO_TERCEIRO"
    elif "FERIAS" in tipo_upper or "FÉRIAS" in tipo_upper:
        categoria = "FERIAS"
    else:
        categoria = "MENSAL"

    vencimentos = 0.0
    descontos = 0.0
    abono_rs = 0.0
    horas_extras_rs = 0.0
    ferias_rs = 0.0
    outros_prov_rs = 0.0
    verbas = []

    for linha in texto_limpo.splitlines():
        linha_esp = " ".join(linha.split())
        if not linha_esp:
            continue

        m_verba = PADRAO_VERBA.match(linha_esp)
        if not m_verba:
            continue

        cod = m_verba.group(1).strip()
        desc = m_verba.group(2).strip().upper()
        ref = m_verba.group(3).strip()
        valor = _para_float(m_verba.group(4))
        eh_desc = _eh_desconto(cod, desc)

        if eh_desc:
            descontos += valor
            tipo_verba = "DESCONTO"
        else:
            vencimentos += valor
            tipo_verba = "PROVENTO"

            if cod == "367" or "ABONO FAMILIA" in desc or "ABONO ESTUD" in desc:
                abono_rs += valor
            elif cod in ("126", "1037", "1109") or "HORA EXTRA" in desc or "HORAS EXTRAS" in desc:
                horas_extras_rs += valor
            elif cod == "144" or "FERIAS" in desc or "FÉRIAS" in desc:
                ferias_rs += valor
            elif cod != "100" and "VENCIMENTO" != desc:
                # Qualquer outro provento (Bônus, Dif. Vencimento, etc.)
                outros_prov_rs += valor

        verbas.append({
            "MES_NUM": mes_num,
            "MES_NOME": mes_nome,
            "ANO": ano,
            "TIPO_FOLHA": tipo_raw,
            "CODIGO": cod,
            "DESCRICAO": desc,
            "REFERENCIA": ref,
            "TIPO_VERBA": tipo_verba,
            "VALOR": round(valor, 2),
        })

    liquido = round(vencimentos - descontos, 2)

    return {
        "ARQUIVO": os.path.basename(caminho_pdf),
        "MES_NUM": mes_num,
        "MES_NOME": mes_nome,
        "ANO": ano,
        "CATEGORIA": categoria,
        "TIPO_DESC": tipo_raw,
        "PROVENTOS": round(vencimentos, 2),
        "DESCONTOS": round(descontos, 2),
        "LIQUIDO": liquido,
        "ABONO_RS": round(abono_rs, 2),
        "HORAS_EXTRAS_RS": round(horas_extras_rs, 2),
        "FERIAS_RS": round(ferias_rs, 2),
        "OUTROS_PROV_RS": round(outros_prov_rs, 2),
        "VERBAS": verbas,
    }


def _chave_ordenacao_verba(item: dict) -> tuple:
    """Chave de ordenação cronológica e por código de verba (sem lambda)."""
    return (item["ANO"], item["MES_NUM"], item["TIPO_FOLHA"], item["TIPO_VERBA"], int(item["CODIGO"]))


def extrair_contracheques_anuais(pasta_cc: str) -> dict:
    """
    Percorre todos os PDFs dentro de `pasta_cc` e consolida em:
    MENSAL (por mês), DECIMO_TERCEIRO, FERIAS e TODAS_VERBAS (auditoria completa).
    """
    mensal = {
        mes: {
            "PROVENTOS": 0.0,
            "DESCONTOS": 0.0,
            "LIQUIDO": 0.0,
            "ABONO_RS": 0.0,
            "HORAS_EXTRAS_RS": 0.0,
            "FERIAS_RS": 0.0,
            "OUTROS_PROV_RS": 0.0,
        }
        for mes in MESES_MAP.values()
    }
    decimo_terceiro = []
    ferias_recibos = []
    todas_verbas = []

    if not os.path.isdir(pasta_cc):
        return {
            "MENSAL": mensal,
            "DECIMO_TERCEIRO": decimo_terceiro,
            "FERIAS": ferias_recibos,
            "TODAS_VERBAS": todas_verbas,
        }

    for arquivo in sorted(os.listdir(pasta_cc)):
        if not arquivo.lower().endswith(".pdf"):
            continue
        caminho = os.path.join(pasta_cc, arquivo)
        info = _extrair_contracheque_pdf(caminho)
        if not info:
            continue

        todas_verbas.extend(info["VERBAS"])

        cat = info["CATEGORIA"]
        if cat == "DECIMO_TERCEIRO":
            decimo_terceiro.append(info)
        elif cat == "FERIAS":
            ferias_recibos.append(info)
        else:
            mes_nome = info["MES_NOME"]
            if mes_nome in mensal:
                mensal[mes_nome]["PROVENTOS"] += info["PROVENTOS"]
                mensal[mes_nome]["DESCONTOS"] += info["DESCONTOS"]
                mensal[mes_nome]["LIQUIDO"] += info["LIQUIDO"]
                mensal[mes_nome]["ABONO_RS"] += info["ABONO_RS"]
                mensal[mes_nome]["HORAS_EXTRAS_RS"] += info["HORAS_EXTRAS_RS"]
                mensal[mes_nome]["FERIAS_RS"] += info["FERIAS_RS"]
                mensal[mes_nome]["OUTROS_PROV_RS"] += info["OUTROS_PROV_RS"]

    todas_verbas.sort(key=_chave_ordenacao_verba)

    return {
        "MENSAL": mensal,
        "DECIMO_TERCEIRO": decimo_terceiro,
        "FERIAS": ferias_recibos,
        "TODAS_VERBAS": todas_verbas,
    }


def _cabecalho_rodape_cc(canvas, doc, meta_responsavel: dict | None = None):
    """Desenha o cabeçalho institucional e o rodapé no PDF de resumo de contracheques."""
    meta = meta_responsavel or {}
    setor = meta.get("setor", "CRAS Sul")
    nome = meta.get("nome", "Não informado")
    cargo = meta.get("cargo", "Agente Administrativo")
    matricula = meta.get("matricula", "").strip()

    linha_servidor = f"Servidor: {nome} ({cargo})"
    if matricula:
        linha_servidor += f"  |  Mat.: {matricula}"

    canvas.saveState()
    largura, altura = landscape(letter)

    canvas.setFillColor(colors.HexColor("#1E3A8A"))
    canvas.rect(0, altura - 48, largura, 48, fill=1, stroke=0)

    canvas.setFillColor(colors.whitesmoke)
    canvas.setFont("Helvetica-Bold", 11)
    canvas.drawString(24, altura - 22, "PREFEITURA MUNICIPAL DE CAMPO BELO / MG — SMAS")
    canvas.setFont("Helvetica", 8.5)
    canvas.drawString(24, altura - 36, f"{setor}  |  Resumo Financeiro Anual (Contracheques — Mensal, Férias e 13º)")

    canvas.setFont("Helvetica-Bold", 9)
    canvas.drawRightString(largura - 24, altura - 22, "CONTRACHEQUES — 2026")
    canvas.setFont("Helvetica", 7.5)
    canvas.drawRightString(largura - 24, altura - 36, linha_servidor)

    canvas.setStrokeColor(colors.HexColor("#D97706"))
    canvas.setLineWidth(1.5)
    canvas.line(0, altura - 48, largura, altura - 48)

    canvas.setStrokeColor(colors.HexColor("#CBD5E1"))
    canvas.setLineWidth(0.6)
    canvas.line(24, 30, largura - 24, 30)

    data_emissao = datetime.now().strftime("%d/%m/%Y às %H:%M")
    canvas.setFillColor(colors.HexColor("#475569"))
    canvas.setFont("Helvetica", 7)
    canvas.drawString(
        24, 18,
        f"Emitido em: {data_emissao}  |  Fonte: Recibos Atende.Net / IPM Sistemas (Uso institucional / LGPD)"
    )
    canvas.drawRightString(largura - 24, 18, f"Página {canvas.getPageNumber()}")
    canvas.restoreState()


def gerar_pdf_contracheque(
    dados_cc: dict,
    caminho_saida: str,
    meta_responsavel: dict | None = None
) -> None:
    """
    Gera o PDF institucional com:
    1. Consolidado da Folha Mensal (8 colunas, incluindo Outros Proventos);
    2. Recibos Separados (13º Salário / Adiantamento / Férias);
    3. Resumo Geral Anual (Bruto, Descontos, Líquido);
    4. Detalhamento Completo de Todas as Verbas por Mês/Recibo (auditoria sem omissões).
    """
    os.makedirs(os.path.dirname(caminho_saida) or ".", exist_ok=True)

    doc = SimpleDocTemplate(
        caminho_saida,
        pagesize=landscape(letter),
        leftMargin=24,
        rightMargin=24,
        topMargin=58,
        bottomMargin=38
    )

    estilo_sub = ParagraphStyle(
        name="CCSub",
        fontName="Helvetica-Bold",
        fontSize=9.5,
        leading=12,
        textColor=colors.HexColor("#1E293B"),
        spaceAfter=5
    )

    mensal = dados_cc.get("MENSAL", {})
    decimo = dados_cc.get("DECIMO_TERCEIRO", [])
    ferias_rec = dados_cc.get("FERIAS", [])
    todas_verbas = dados_cc.get("TODAS_VERBAS", [])

    # Tabela 1: Folha Mensal (8 colunas)
    linhas_m = [[
        "MÊS DE REFERÊNCIA",
        "PROVENTOS (BRUTO)",
        "DESCONTOS (INSS)",
        "ABONO ESTUDANTIL",
        "HORAS EXTRAS",
        "FÉRIAS / 1/3",
        "OUTROS (BÔNUS/DIF.)",
        "SALÁRIO LÍQUIDO"
    ]]

    tot_prov = 0.0
    tot_desc = 0.0
    tot_abono = 0.0
    tot_he = 0.0
    tot_fer = 0.0
    tot_outros = 0.0
    tot_liq = 0.0

    for mes, info in mensal.items():
        p = info["PROVENTOS"]
        d = info["DESCONTOS"]
        ab = info["ABONO_RS"]
        he = info["HORAS_EXTRAS_RS"]
        f = info["FERIAS_RS"]
        out = info["OUTROS_PROV_RS"]
        lq = info["LIQUIDO"]

        tot_prov += p
        tot_desc += d
        tot_abono += ab
        tot_he += he
        tot_fer += f
        tot_outros += out
        tot_liq += lq

        linhas_m.append([
            mes,
            _formatar_brl(p),
            _formatar_brl(d),
            _formatar_brl(ab),
            _formatar_brl(he),
            _formatar_brl(f),
            _formatar_brl(out),
            _formatar_brl(lq),
        ])

    linhas_m.append([
        "TOTAL FOLHA MENSAL",
        _formatar_brl(tot_prov),
        _formatar_brl(tot_desc),
        _formatar_brl(tot_abono),
        _formatar_brl(tot_he),
        _formatar_brl(tot_fer),
        _formatar_brl(tot_outros),
        _formatar_brl(tot_liq),
    ])

    larguras_m = [114, 92, 92, 88, 86, 84, 94, 94]
    tabela_m = Table(linhas_m, colWidths=larguras_m)
    tabela_m.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1E3A8A")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.whitesmoke),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 6.8),
        ("ALIGN", (0, 0), (0, -1), "LEFT"),
        ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("FONTNAME", (0, 1), (-1, -2), "Helvetica"),
        ("FONTSIZE", (0, 1), (-1, -1), 7.6),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#CBD5E1")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, colors.HexColor("#F8FAFC")]),
        ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#E2E8F0")),
        ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
    ]))

    elementos = [
        Paragraph("1. CONSOLIDADO DA FOLHA MENSAL (TODAS AS RUBRICAS AGRUPADAS)", estilo_sub),
        tabela_m,
        Spacer(1, 12),
    ]

    # Tabela 2: 13º Salário e Recibos Separados de Férias (se houver)
    extras_linhas = [["TIPO / REFERÊNCIA", "PERÍODO", "PROVENTOS", "DESCONTOS", "LÍQUIDO"]]
    tot_13_prov = 0.0
    tot_13_desc = 0.0
    tot_13_liq = 0.0

    for item in decimo + ferias_rec:
        tot_13_prov += item["PROVENTOS"]
        tot_13_desc += item["DESCONTOS"]
        tot_13_liq += item["LIQUIDO"]
        extras_linhas.append([
            item["TIPO_DESC"],
            f"{item['MES_NOME']}/{item['ANO']}",
            _formatar_brl(item["PROVENTOS"]),
            _formatar_brl(item["DESCONTOS"]),
            _formatar_brl(item["LIQUIDO"]),
        ])

    if len(extras_linhas) > 1:
        extras_linhas.append([
            "TOTAL (13º / FÉRIAS SEPARADOS)",
            "-",
            _formatar_brl(tot_13_prov),
            _formatar_brl(tot_13_desc),
            _formatar_brl(tot_13_liq),
        ])
        tabela_ex = Table(extras_linhas, colWidths=[244, 140, 120, 120, 120])
        tabela_ex.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#0F766E")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.whitesmoke),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, 0), 7.5),
            ("ALIGN", (0, 0), (1, -1), "LEFT"),
            ("ALIGN", (2, 0), (-1, -1), "RIGHT"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("FONTSIZE", (0, 1), (-1, -1), 7.8),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#CBD5E1")),
            ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#E2E8F0")),
            ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
        ]))
        elementos.append(Paragraph("2. RECIBOS SEPARADOS (13º SALÁRIO / ADIANTAMENTO / FÉRIAS)", estilo_sub))
        elementos.append(tabela_ex)
        elementos.append(Spacer(1, 10))

    # Resumo Geral Anual
    total_geral_prov = tot_prov + tot_13_prov
    total_geral_desc = tot_desc + tot_13_desc
    total_geral_liq = tot_liq + tot_13_liq

    resumo_linhas = [
        ["TOTAL GERAL BRUTO (MENSAL + 13º/FÉRIAS)", "TOTAL GERAL DESCONTOS", "TOTAL GERAL LÍQUIDO RECEBIDO"],
        [_formatar_brl(total_geral_prov), _formatar_brl(total_geral_desc), _formatar_brl(total_geral_liq)],
    ]
    tabela_res = Table(resumo_linhas, colWidths=[248, 248, 248])
    tabela_res.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#334155")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.whitesmoke),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 8),
        ("BACKGROUND", (0, 1), (-1, 1), colors.HexColor("#F8FAFC")),
        ("FONTNAME", (0, 1), (-1, 1), "Helvetica-Bold"),
        ("FONTSIZE", (0, 1), (-1, 1), 10),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E1")),
    ]))
    elementos.append(tabela_res)

    # Seção 3: Auditoria Completa — TODAS as verbas discriminadas sem omissões
    if todas_verbas:
        elementos.append(PageBreak())
        verbas_linhas = [[
            "PERÍODO", "FOLHA", "CÓD.", "DESCRIÇÃO DA VERBA", "REF.", "NATUREZA", "PROVENTO", "DESCONTO"
        ]]
        for v in todas_verbas:
            val_prov = _formatar_brl(v["VALOR"]) if v["TIPO_VERBA"] == "PROVENTO" else "-"
            val_desc = _formatar_brl(v["VALOR"]) if v["TIPO_VERBA"] == "DESCONTO" else "-"
            verbas_linhas.append([
                f"{v['MES_NOME']}/{v['ANO']}",
                v["TIPO_FOLHA"],
                v["CODIGO"],
                v["DESCRICAO"],
                v["REFERENCIA"],
                v["TIPO_VERBA"],
                val_prov,
                val_desc,
            ])

        tabela_verbas = Table(
            verbas_linhas,
            colWidths=[88, 96, 40, 232, 56, 68, 82, 82],
            repeatRows=1
        )
        tabela_verbas.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1E293B")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.whitesmoke),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, 0), 7),
            ("ALIGN", (0, 0), (5, -1), "LEFT"),
            ("ALIGN", (2, 0), (2, -1), "CENTER"),
            ("ALIGN", (4, 0), (4, -1), "RIGHT"),
            ("ALIGN", (6, 0), (7, -1), "RIGHT"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("FONTSIZE", (0, 1), (-1, -1), 6.8),
            ("TOPPADDING", (0, 0), (-1, -1), 3),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
            ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#CBD5E1")),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
        ]))
        elementos.append(Paragraph(
            "3. DETALHAMENTO COMPLETO DE VERBAS POR MÊS / RECIBO (AUDITORIA SEM OMISSÕES)",
            estilo_sub
        ))
        elementos.append(tabela_verbas)

    def ao_desenhar_pagina(canvas, doc):
        _cabecalho_rodape_cc(canvas, doc, meta_responsavel)

    doc.build(elementos, onFirstPage=ao_desenhar_pagina, onLaterPages=ao_desenhar_pagina)


if __name__ == "__main__":
    pasta = os.path.join("dados", "contra_cheque")
    dados = extrair_contracheques_anuais(pasta)

    for mes, info in dados["MENSAL"].items():
        if info["PROVENTOS"] > 0 or info["DESCONTOS"] > 0:
            print(
                f"{mes:10s} | Bruto: {_formatar_brl(info['PROVENTOS']):>12s} | "
                f"Desc: {_formatar_brl(info['DESCONTOS']):>10s} | "
                f"Abono: {_formatar_brl(info['ABONO_RS']):>10s} | "
                f"HE: {_formatar_brl(info['HORAS_EXTRAS_RS']):>10s} | "
                f"Ferias: {_formatar_brl(info['FERIAS_RS']):>10s} | "
                f"Outros: {_formatar_brl(info['OUTROS_PROV_RS']):>10s} | "
                f"Liq: {_formatar_brl(info['LIQUIDO']):>12s}"
            )
    for item in dados["DECIMO_TERCEIRO"] + dados["FERIAS"]:
        print(
            f"[EXTRA] {item['TIPO_DESC']} ({item['MES_NOME']}/{item['ANO']}) | "
            f"Liq: {_formatar_brl(item['LIQUIDO'])}"
        )

    saida = os.path.join("relatorios", f"RESUMO_CONTRACHEQUE_2026_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf")
    gerar_pdf_contracheque(dados, saida)
    print(f"\n[SUCESSO] Resumo completo gerado em: {os.path.abspath(saida)}")
    