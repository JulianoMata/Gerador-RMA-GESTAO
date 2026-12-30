"""
Módulo: src/ponto.py
Projeto: Gerador RMA Gestão — Cadastro Único & Frequência (CRAS Sul)

Descrição:
    Extrai e consolida registros de frequência dos espelhos de ponto em PDF
    (AtendeNet). Calcula dias trabalhados, horas totais (considerando chegadas
    antecipadas) e horas extras. Em caso de batida única, aplica a jornada
    padrão (06:00h seg-qui; 05:00h sex).

Entradas:
    - Pasta contendo espelhos de ponto mensais em formato PDF (AtendeNet).
    - meta_responsavel (dict | None): opcional, nome, cargo, matrícula e setor
      para personalização do cabeçalho do PDF.

Saídas:
    - Dicionário anual com dias trabalhados, horas totais e horas extras.
    - Arquivo PDF com o resumo anual de frequência (RESUMO_PONTO_2026.pdf).

Autor: Juliano França da Mata
Unidade: CRAS Sul — Campo Belo/MG
Licença: Todos os direitos reservados (Copyright © 2026 Juliano França da Mata)
"""

import os
import re
from datetime import datetime
from pypdf import PdfReader
from reportlab.lib.pagesizes import letter
from reportlab.lib import colors
from reportlab.lib.styles import ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle


# Mapeamento do número do mês para o nome padronizado usado no projeto
MESES_MAP = {
    1: "JANEIRO", 2: "FEVEREIRO", 3: "MARÇO", 4: "ABRIL",
    5: "MAIO", 6: "JUNHO", 7: "JULHO", 8: "AGOSTO",
    9: "SETEMBRO", 10: "OUTUBRO", 11: "NOVEMBRO", 12: "DEZEMBRO"
}

# Expressões regulares para identificar linhas de registro diário e horários (HH:MM)
PADRAO_DIA = re.compile(
    r"^(seg|ter|qua|qui|sex|sáb|sab|dom)\s+(\d{2}/\d{2}/\d{4})\s+(.*)$",
    re.IGNORECASE
)
PADRAO_HORA = re.compile(r"\b(\d{2}:\d{2})\b")


def _minutos(hora_str: str) -> int:
    """
    Converte uma string de horário no formato 'HH:MM' para o total de minutos.

    Args:
        hora_str (str): Horário extraído do espelho de ponto (ex.: '07:30').

    Returns:
        int: Quantidade equivalente em minutos desde 00:00.
    """
    h, m = map(int, hora_str.split(":"))
    return h * 60 + m


def _extrair_ponto_pdf(caminho_pdf: str) -> tuple[str | None, dict]:
    """
    Lê um único espelho de ponto em PDF (AtendeNet) e consolida os indicadores
    do mês: dias trabalhados, horas totais e horas extras.

    Regras aplicadas:
        - Os dois primeiros horários da linha correspondem à jornada prevista;
          as batidas efetivas aparecem a partir do terceiro horário.
        - Dias sem batida (folgas, feriados ou dispensas) são ignorados.
        - Batida única (esquecimento de entrada/saída) assume a jornada padrão
          (05:00h na sexta-feira; 06:00h de segunda a quinta).
        - Tempo excedente à jornada padrão é somado como hora extra.

    Args:
        caminho_pdf (str): Caminho completo do arquivo PDF mensal.

    Returns:
        tuple[str | None, dict]: Nome do mês identificado e dicionário com
            DIAS_TRAB, HORAS_TRAB e HORAS_EXTRAS.
    """
    reader = PdfReader(caminho_pdf)
    texto_completo = "\n".join(page.extract_text() or "" for page in reader.pages)

    mes_nome = None
    dias_trabalhados = 0
    minutos_trabalhados = 0
    minutos_extras = 0

    for linha in texto_completo.splitlines():
        linha_limpa = linha.strip()
        m = PADRAO_DIA.match(linha_limpa)
        if not m:
            continue

        dia_semana = m.group(1).lower()
        data_str = m.group(2)
        resto = m.group(3)

        # Identifica o mês de referência pela primeira data válida encontrada
        if mes_nome is None:
            dt = datetime.strptime(data_str, "%d/%m/%Y")
            mes_nome = MESES_MAP.get(dt.month)

        # Ignora os dois horários previstos do cabeçalho da linha e pega as batidas reais
        horarios = PADRAO_HORA.findall(resto)
        batidas = horarios[2:] if len(horarios) > 2 else []

        if len(batidas) == 0:
            continue

        dias_trabalhados += 1
        carga_padrao_min = 300 if dia_semana == "sex" else 360  # 05:00h sex | 06:00h seg-qui

        # Calcula duração efetiva (ou assume carga padrão em caso de batida única/inconsistente)
        if len(batidas) == 1:
            duracao_min = carga_padrao_min
        else:
            duracao_min = _minutos(batidas[-1]) - _minutos(batidas[0])
            if duracao_min <= 0:
                duracao_min = carga_padrao_min

        minutos_trabalhados += duracao_min

        if duracao_min > carga_padrao_min:
            minutos_extras += (duracao_min - carga_padrao_min)

    resumo = {
        "DIAS_TRAB": dias_trabalhados,
        "HORAS_TRAB": round(minutos_trabalhados / 60, 2),
        "HORAS_EXTRAS": round(minutos_extras / 60, 2),
    }
    return mes_nome, resumo


def extrair_pontos_anuais(pasta_ponto: str) -> dict:
    """
    Percorre todos os arquivos PDF dentro da pasta informada e consolida os
    dados mensais de frequência em um dicionário anual (JANEIRO a DEZEMBRO).

    Args:
        pasta_ponto (str): Caminho da pasta contendo os PDFs do AtendeNet.

    Returns:
        dict: Dicionário no formato { "JANEIRO": {DIAS_TRAB, HORAS_TRAB, HORAS_EXTRAS}, ... }.
    """
    # Inicializa todos os meses zerados para manter estrutura fixa no relatório
    dados_ponto = {
        mes: {"DIAS_TRAB": 0, "HORAS_TRAB": 0.0, "HORAS_EXTRAS": 0.0}
        for mes in MESES_MAP.values()
    }

    if not os.path.isdir(pasta_ponto):
        return dados_ponto

    for arquivo in sorted(os.listdir(pasta_ponto)):
        if not arquivo.lower().endswith(".pdf"):
            continue
        caminho = os.path.join(pasta_ponto, arquivo)
        mes_nome, resumo = _extrair_ponto_pdf(caminho)
        if mes_nome:
            dados_ponto[mes_nome] = resumo

    return dados_ponto


def _cabecalho_rodape_ponto(canvas, doc, meta_responsavel: dict | None = None):
    """
    Callback do ReportLab para desenhar o cabeçalho institucional (faixa azul)
    e o rodapé (data de emissão, fonte e paginação) em todas as páginas do PDF.
    """
    meta = meta_responsavel or {}
    setor = meta.get("setor", "CRAS Sul")
    nome = meta.get("nome", "Não informado")
    cargo = meta.get("cargo", "Agente Administrativo")
    matricula = meta.get("matricula", "").strip()

    linha_servidor = f"Servidor: {nome} ({cargo})"
    if matricula:
        linha_servidor += f"  |  Mat.: {matricula}"

    canvas.saveState()
    largura, altura = letter

    # Faixa superior azul-marinho
    canvas.setFillColor(colors.HexColor("#1E3A8A"))
    canvas.rect(0, altura - 48, largura, 48, fill=1, stroke=0)

    # Identificação institucional (esquerda)
    canvas.setFillColor(colors.whitesmoke)
    canvas.setFont("Helvetica-Bold", 10.5)
    canvas.drawString(28, altura - 22, "PREFEITURA MUNICIPAL DE CAMPO BELO / MG — SMAS")
    canvas.setFont("Helvetica", 8)
    canvas.drawString(28, altura - 36, f"{setor}  |  Cadastro Único  |  Resumo Anual de Frequência (Folha de Ponto)")

    # Identificação do documento e servidor (direita)
    canvas.setFont("Helvetica-Bold", 9)
    canvas.drawRightString(largura - 28, altura - 22, "PONTO — 2026")
    canvas.setFont("Helvetica", 7.2)
    canvas.drawRightString(largura - 28, altura - 36, linha_servidor)

    # Linha dourada de destaque
    canvas.setStrokeColor(colors.HexColor("#D97706"))
    canvas.setLineWidth(1.5)
    canvas.line(0, altura - 48, largura, altura - 48)

    # Rodapé com data de emissão e número da página
    canvas.setStrokeColor(colors.HexColor("#CBD5E1"))
    canvas.setLineWidth(0.6)
    canvas.line(28, 30, largura - 28, 30)

    data_emissao = datetime.now().strftime("%d/%m/%Y às %H:%M")
    canvas.setFillColor(colors.HexColor("#475569"))
    canvas.setFont("Helvetica", 7)
    canvas.drawString(28, 18, f"Emitido em: {data_emissao}  |  Fonte: Espelhos de Ponto AtendeNet (dados/folha_de_ponto)")
    canvas.drawRightString(largura - 28, 18, f"Página {canvas.getPageNumber()}")

    canvas.restoreState()


def gerar_pdf_ponto(
    dados_ponto: dict,
    caminho_saida: str,
    meta_responsavel: dict | None = None
) -> None:
    """
    Gera o PDF institucional com o resumo anual de frequência (dias trabalhados,
    horas totais e horas extras) e a nota explicativa das regras de cálculo.

    Args:
        dados_ponto (dict): Dicionário anual retornado por extrair_pontos_anuais().
        caminho_saida (str): Caminho completo onde o PDF será salvo.
        meta_responsavel (dict | None): Opcional. Dados do servidor e setor
            ({nome, cargo, matricula, setor}).
    """
    os.makedirs(os.path.dirname(caminho_saida) or ".", exist_ok=True)

    doc = SimpleDocTemplate(
        caminho_saida,
        pagesize=letter,
        leftMargin=28,
        rightMargin=28,
        topMargin=64,
        bottomMargin=42
    )

    estilo_sub = ParagraphStyle(
        name="PontoSub",
        fontName="Helvetica-Bold",
        fontSize=10,
        leading=13,
        textColor=colors.HexColor("#1E293B"),
        spaceAfter=6
    )
    estilo_nota = ParagraphStyle(
        name="PontoNota",
        fontName="Helvetica-Oblique",
        fontSize=8,
        leading=11,
        textColor=colors.HexColor("#475569"),
        spaceBefore=12
    )

    # Monta a matriz de dados da tabela e acumula os totais anuais
    linhas = [["MÊS DE REFERÊNCIA", "DIAS TRABALHADOS", "HORAS TOTAIS", "HORAS EXTRAS"]]
    tot_dias = 0
    tot_horas = 0.0
    tot_extras = 0.0

    for mes, info in dados_ponto.items():
        d = info["DIAS_TRAB"]
        h = info["HORAS_TRAB"]
        e = info["HORAS_EXTRAS"]
        tot_dias += d
        tot_horas += h
        tot_extras += e

        linhas.append([
            mes,
            str(d) if d > 0 else "-",
            f"{h:.2f} h" if d > 0 else "-",
            f"{e:.2f} h" if e > 0 else "-",
        ])

    # Linha final de total acumulado
    linhas.append([
        "TOTAL ACUMULADO (2026)",
        str(tot_dias),
        f"{tot_horas:.2f} h",
        f"{tot_extras:.2f} h",
    ])

    tabela = Table(linhas, colWidths=[190, 120, 120, 120])
    tabela.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1E3A8A")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.whitesmoke),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 8.5),
        ("ALIGN", (0, 0), (0, -1), "LEFT"),
        ("ALIGN", (1, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("FONTNAME", (0, 1), (-1, -2), "Helvetica"),
        ("FONTSIZE", (0, 1), (-1, -1), 8.5),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E1")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, colors.HexColor("#F8FAFC")]),
        ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#E2E8F0")),
        ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
    ]))

    elementos = [
        Paragraph("CONSOLIDADO MENSAL — DIAS TRABALHADOS, HORAS TOTAIS E HORAS EXTRAS", estilo_sub),
        Spacer(1, 4),
        tabela,
        Paragraph(
            "*Regras de cálculo: dias com apenas uma batida registrada (entrada ou saída) consideram a jornada padrão "
            "por esquecimento de registro (06:00h de segunda a quinta; 05:00h na sexta-feira). O cálculo considera "
            "os registros efetivos de entrada e saída — incluindo dias em que houve chegada antecipada. O tempo total "
            "excedente à jornada padrão é contabilizado como horas extras. Folgas, feriados e dispensas sem registro "
            "não são contabilizados.",
            estilo_nota
        ),
    ]

    def ao_desenhar_pagina(canvas, doc):
        """Encaminha os metadados do servidor ao callback de cabeçalho/rodapé."""
        _cabecalho_rodape_ponto(canvas, doc, meta_responsavel)

    doc.build(elementos, onFirstPage=ao_desenhar_pagina, onLaterPages=ao_desenhar_pagina)


# Execução direta para testes independentes do módulo de ponto
if __name__ == "__main__":
    pasta = os.path.join("dados", "folha_de_ponto")
    saida_pdf = os.path.join("relatorios", "RESUMO_PONTO_2026.pdf")

    resultado = extrair_pontos_anuais(pasta)
    for mes, info in resultado.items():
        if info["DIAS_TRAB"] > 0:
            print(
                f"{mes:10s} | Dias: {info['DIAS_TRAB']:2d} | "
                f"Horas: {info['HORAS_TRAB']:6.2f}h | "
                f"Extras: {info['HORAS_EXTRAS']:5.2f}h"
            )

    gerar_pdf_ponto(resultado, saida_pdf)
    print(f"\n[SUCESSO] PDF de ponto salvo em: {os.path.abspath(saida_pdf)}")
    