"""
Módulo: src/painel.py
Projeto: Gerador RMA Gestão — Cadastro Único, Frequência & Contracheques

Descrição:
    Gera o PDF de Painel de Apoio (PSF e Horários de Pico) com gráficos
    analíticos criados em memória via matplotlib (backend Agg, 100% offline,
    sem salvar imagens temporárias em disco) e tabelas de resumo para
    apresentação à gestão e equipe do CRAS.

Autor: Juliano França da Mata
Unidade: CRAS Sul — Campo Belo/MG
Licença: Todos os direitos reservados (Copyright © 2026 Juliano França da Mata)
"""

import io
import os
from datetime import datetime

import matplotlib
matplotlib.use("Agg")  # Backend sem interface gráfica (seguro para threads/PyInstaller)
import matplotlib.pyplot as plt

from reportlab.lib.pagesizes import letter, landscape
from reportlab.lib import colors
from reportlab.lib.styles import ParagraphStyle
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image, PageBreak
)


def _gerar_grafico_psf(psf_dict: dict[str, int], top_n: int = 15) -> io.BytesIO:
    """Gera gráfico de barras horizontais com o volume de atendimentos por PSF."""
    buf = io.BytesIO()

    itens = list(psf_dict.items())[:top_n]
    itens.reverse()  # Maior no topo
    labels = [k for k, _ in itens]
    valores = [v for _, v in itens]
    total = sum(psf_dict.values()) or 1

    altura_fig = max(3.4, min(5.4, 0.34 * len(labels) + 1.0))
    fig, ax = plt.subplots(figsize=(9.6, altura_fig), dpi=200)

    barras = ax.barh(labels, valores, color="#1E3A8A", edgecolor="none", height=0.68)
    ax.set_title("Atendimentos por Unidade de Saúde (PSF)", fontsize=11, fontweight="bold", color="#1E293B", pad=10)
    ax.set_xlabel("Quantidade de Atendimentos", fontsize=9, color="#334155")
    ax.tick_params(axis="y", labelsize=8, colors="#1E293B")
    ax.tick_params(axis="x", labelsize=8, colors="#334155")
    ax.grid(axis="x", linestyle="--", alpha=0.35, color="#94A3B8")
    ax.set_axisbelow(True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    max_val = max(valores) if valores else 1
    ax.set_xlim(0, max_val * 1.18)

    for barra, val in zip(barras, valores):
        pct = (val / total) * 100
        ax.text(
            val + max_val * 0.015,
            barra.get_y() + barra.get_height() / 2,
            f"{val} ({pct:.1f}%)",
            va="center",
            ha="left",
            fontsize=7.5,
            color="#1E293B",
            fontweight="bold",
        )

    plt.tight_layout()
    fig.savefig(buf, format="png", dpi=200, bbox_inches="tight")
    plt.close(fig)
    buf.seek(0)
    return buf


def _gerar_grafico_horas(horas_dict: dict[int, int]) -> io.BytesIO:
    """Gera gráfico de barras verticais destacando os horários de pico."""
    buf = io.BytesIO()

    labels = [f"{h:02d}h" for h in horas_dict.keys()]
    valores = list(horas_dict.values())
    max_val = max(valores) if valores else 1

    # Destaca a faixa de pico em teal/âmbar e as demais em azul institucional
    cores_barras = ["#D97706" if v == max_val else "#0F766E" for v in valores]

    fig, ax = plt.subplots(figsize=(9.6, 3.6), dpi=200)
    barras = ax.bar(labels, valores, color=cores_barras, edgecolor="none", width=0.62)

    ax.set_title(
        "Distribuição de Atendimentos por Faixa Horária (Horários de Pico)",
        fontsize=11,
        fontweight="bold",
        color="#1E293B",
        pad=10,
    )
    ax.set_ylabel("Quantidade de Atendimentos", fontsize=9, color="#334155")
    ax.set_xlabel("Faixa Horária", fontsize=9, color="#334155")
    ax.tick_params(axis="both", labelsize=8.5, colors="#1E293B")
    ax.grid(axis="y", linestyle="--", alpha=0.35, color="#94A3B8")
    ax.set_axisbelow(True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_ylim(0, max_val * 1.18)

    for barra, val in zip(barras, valores):
        ax.text(
            barra.get_x() + barra.get_width() / 2,
            val + max_val * 0.02,
            str(val),
            va="bottom",
            ha="center",
            fontsize=8,
            color="#1E293B",
            fontweight="bold",
        )

    plt.tight_layout()
    fig.savefig(buf, format="png", dpi=200, bbox_inches="tight")
    plt.close(fig)
    buf.seek(0)
    return buf


def _cabecalho_rodape_painel(canvas, doc, meta_responsavel: dict | None = None):
    """Desenha o cabeçalho institucional e rodapé do Painel de Apoio."""
    meta = meta_responsavel or {}
    setor = meta.get("setor", "CRAS Sul")
    nome = meta.get("nome", "Não informado")
    cargo = meta.get("cargo", "Agente Administrativo")
    matricula = meta.get("matricula", "").strip()

    linha_servidor = f"Responsável: {nome} ({cargo})"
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
    canvas.drawString(24, altura - 36, f"{setor}  |  Painel de Apoio — Demanda por PSF e Horários de Pico")

    canvas.setFont("Helvetica-Bold", 9)
    canvas.drawRightString(largura - 24, altura - 22, "PAINEL DE APOIO — 2026")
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
        f"Emitido em: {data_emissao}  |  Dados agregados anonimizados (LGPD) — Processamento 100% offline"
    )
    canvas.drawRightString(largura - 24, 18, f"Página {canvas.getPageNumber()}")
    canvas.restoreState()


def gerar_pdf_painel(
    dados_painel: dict,
    caminho_saida: str,
    meta_responsavel: dict | None = None
) -> None:
    """Gera o PDF completo do Painel de Apoio com gráficos matplotlib e tabelas."""
    os.makedirs(os.path.dirname(caminho_saida) or ".", exist_ok=True)

    doc = SimpleDocTemplate(
        caminho_saida,
        pagesize=landscape(letter),
        leftMargin=24,
        rightMargin=24,
        topMargin=58,
        bottomMargin=38,
    )

    estilo_sub = ParagraphStyle(
        name="PainelSub",
        fontName="Helvetica-Bold",
        fontSize=9.5,
        leading=12,
        textColor=colors.HexColor("#1E293B"),
        spaceAfter=5,
    )

    psf_dict = dados_painel.get("PSF", {})
    horas_dict = dados_painel.get("HORAS", {})
    total_reg = dados_painel.get("TOTAL_REGISTROS", 0)
    meses = dados_painel.get("MESES_COM_DADOS", [])
    sem_psf = dados_painel.get("SEM_PSF", 0)
    sem_hora = dados_painel.get("SEM_HORA", 0)

    elementos = []

    # Indicadores resumidos no topo
    psf_lider = next(iter(psf_dict.keys()), "-")
    hora_pico = f"{max(horas_dict, key=horas_dict.get):02d}h" if horas_dict else "-"
    cards = [
        ["ATENDIMENTOS ANALISADOS", "MESES COM DADOS", "PSF COM MAIOR DEMANDA", "HORÁRIO DE PICO"],
        [str(total_reg), str(len(meses)), psf_lider, hora_pico],
    ]
    tabela_cards = Table(cards, colWidths=[186, 140, 278, 140])
    tabela_cards.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#334155")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.whitesmoke),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 7.5),
        ("BACKGROUND", (0, 1), (-1, 1), colors.HexColor("#F8FAFC")),
        ("FONTNAME", (0, 1), (-1, 1), "Helvetica-Bold"),
        ("FONTSIZE", (0, 1), (-1, 1), 10),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E1")),
    ]))
    elementos.append(tabela_cards)
    elementos.append(Spacer(1, 10))

    # Gráfico 1: PSF
    if psf_dict:
        img_psf_buf = _gerar_grafico_psf(psf_dict, top_n=15)
        elementos.append(Paragraph("1. DEMANDA POR UNIDADE DE SAÚDE (PSF) — GRÁFICO", estilo_sub))
        elementos.append(Image(img_psf_buf, width=720, height=280))
        if sem_psf > 0:
            elementos.append(Paragraph(
                f"<i>Nota: {sem_psf} registro(s) sem PSF preenchido ou não informado.</i>",
                ParagraphStyle(name="NotaPSF", fontName="Helvetica", fontSize=7.5, textColor=colors.HexColor("#475569")),
            ))
    else:
        elementos.append(Paragraph("1. Nenhum dado de PSF encontrado na planilha.", estilo_sub))

    elementos.append(PageBreak())

    # Gráfico 2: Horários de Pico
    if horas_dict:
        img_horas_buf = _gerar_grafico_horas(horas_dict)
        elementos.append(Paragraph("2. DISTRIBUIÇÃO POR FAIXA HORÁRIA (HORÁRIOS DE PICO)", estilo_sub))
        elementos.append(Image(img_horas_buf, width=720, height=255))
        if sem_hora > 0:
            elementos.append(Paragraph(
                f"<i>Nota: {sem_hora} registro(s) sem horário preenchido ou em formato não reconhecido.</i>",
                ParagraphStyle(name="NotaHora", fontName="Helvetica", fontSize=7.5, textColor=colors.HexColor("#475569")),
            ))
        elementos.append(Spacer(1, 12))
    else:
        elementos.append(Paragraph("2. Nenhum dado de HORAS encontrado na planilha.", estilo_sub))

    # Tabela resumo de PSF (todos os PSFs, sem corte do Top 15)
    if psf_dict:
        total_psf = sum(psf_dict.values()) or 1
        linhas_psf = [["UNIDADE DE SAÚDE (PSF)", "ATENDIMENTOS", "% DO TOTAL"]]
        for nome_psf, qtd in psf_dict.items():
            linhas_psf.append([nome_psf, str(qtd), f"{(qtd / total_psf) * 100:.1f}%"])
        linhas_psf.append(["TOTAL COM PSF INFORMADO", str(total_psf), "100,0%"])

        tabela_psf = Table(linhas_psf, colWidths=[460, 142, 142], repeatRows=1)
        tabela_psf.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1E3A8A")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.whitesmoke),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, 0), 7.8),
            ("ALIGN", (0, 0), (0, -1), "LEFT"),
            ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
            ("FONTSIZE", (0, 1), (-1, -1), 7.6),
            ("TOPPADDING", (0, 0), (-1, -1), 3.5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3.5),
            ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#CBD5E1")),
            ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, colors.HexColor("#F8FAFC")]),
            ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#E2E8F0")),
            ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
        ]))
        elementos.append(Paragraph("3. TABELA COMPLETA DE ATENDIMENTOS POR PSF", estilo_sub))
        elementos.append(tabela_psf)

    def ao_desenhar_pagina(canvas, doc):
        _cabecalho_rodape_painel(canvas, doc, meta_responsavel)

    doc.build(elementos, onFirstPage=ao_desenhar_pagina, onLaterPages=ao_desenhar_pagina)


if __name__ == "__main__":
    from src.processador import extrair_painel_apoio

    planilha = os.path.join("dados", "brutos", "CADASTRO_ATUALIZACAO_2026.xlsx")
    if not os.path.isfile(planilha):
        print(f"[AVISO] Planilha não encontrada em: {planilha}")
    else:
        dados_p = extrair_painel_apoio(planilha)
        saida = os.path.join("relatorios", f"PAINEL_APOIO_2026_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf")
        gerar_pdf_painel(dados_p, saida)
        print(f"[SUCESSO] Painel de Apoio gerado em: {os.path.abspath(saida)}")
        