"""
Módulo: src/gerador_pdf.py
Projeto: Gerador RMA Gestão — Cadastro Único & Frequência (CRAS Sul)

Descrição:
    Responsável pela diagramação e geração do Relatório Mensal de Atendimento
    (RMA) em PDF (paisagem, padrão institucional). Aceita opcionalmente os dados
    de ponto (bloco de produtividade), os dados agregados da planilha BPC-RMV
    (situação cadastral da aba escolhida) e os metadados do responsável/unidade.

Entradas:
    - dados_mensais (dict): métricas agregadas retornadas por processador.py.
    - dados_ponto (dict | None): opcional, métricas retornadas por ponto.py.
    - dados_bpc (dict | None): opcional, resumo agregado retornado por bpc_rmv.py.
    - meta_responsavel (dict | None): opcional, nome, cargo, matrícula e setor.

Saídas:
    - Arquivo PDF institucional contendo apenas dados estatísticos agregados.

Autor: Juliano França da Mata
Unidade: CRAS Sul — Campo Belo/MG
Licença: Todos os direitos reservados (Copyright © 2026 Juliano França da Mata)
"""

import os
from datetime import datetime
from reportlab.lib.pagesizes import letter, landscape
from reportlab.lib import colors
from reportlab.lib.styles import ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle


# Ordem fixa dos meses utilizada nas colunas da tabela anual
MESES_ORDEM = [
    "JANEIRO", "FEVEREIRO", "MARÇO", "ABRIL", "MAIO", "JUNHO",
    "JULHO", "AGOSTO", "SETEMBRO", "OUTUBRO", "NOVEMBRO", "DEZEMBRO"
]


def _desenhar_cabecalho_rodape(canvas, doc, meta_responsavel: dict | None = None):
    """
    Callback do ReportLab para desenhar o cabeçalho institucional (faixa azul)
    e o rodapé (data de emissão, contatos e paginação) em todas as páginas do PDF.
    """
    meta = meta_responsavel or {}
    setor = meta.get("setor", "CRAS Sul")
    nome = meta.get("nome", "Não informado")
    cargo = meta.get("cargo", "Agente Administrativo")
    matricula = meta.get("matricula", "").strip()

    linha_resp = f"Responsável: {nome} ({cargo})"
    if matricula:
        linha_resp += f"  |  Mat.: {matricula}"

    canvas.saveState()
    largura, altura = landscape(letter)

    # Faixa superior azul-marinho
    canvas.setFillColor(colors.HexColor("#1E3A8A"))
    canvas.rect(0, altura - 48, largura, 48, fill=1, stroke=0)

    # Identificação institucional (esquerda)
    canvas.setFillColor(colors.whitesmoke)
    canvas.setFont("Helvetica-Bold", 11)
    canvas.drawString(24, altura - 22, "PREFEITURA MUNICIPAL DE CAMPO BELO / MG — SMAS")
    canvas.setFont("Helvetica", 8.5)
    canvas.drawString(24, altura - 36, f"{setor}  |  Cadastro Único  |  Secretaria Municipal de Assistência Social")

    # Identificação do documento e responsável (direita)
    canvas.setFont("Helvetica-Bold", 9)
    canvas.drawRightString(largura - 24, altura - 22, "RMA GERENCIAL — 2026")
    canvas.setFont("Helvetica", 7.5)
    canvas.drawRightString(largura - 24, altura - 36, linha_resp)

    # Linha dourada de destaque
    canvas.setStrokeColor(colors.HexColor("#D97706"))
    canvas.setLineWidth(1.5)
    canvas.line(0, altura - 48, largura, altura - 48)

    # Rodapé com data de emissão, contatos, aviso LGPD e paginação
    canvas.setStrokeColor(colors.HexColor("#CBD5E1"))
    canvas.setLineWidth(0.6)
    canvas.line(24, 30, largura - 24, 30)

    data_emissao = datetime.now().strftime("%d/%m/%Y às %H:%M")
    canvas.setFillColor(colors.HexColor("#475569"))
    canvas.setFont("Helvetica", 7)
    canvas.drawString(24, 18, f"Emitido em: {data_emissao}  |  Unidade: {setor}  |  Dados agregados (LGPD)")
    canvas.drawRightString(largura - 24, 18, f"Página {canvas.getPageNumber()}")

    canvas.restoreState()


def criar_relatorio_pdf(
    dados_mensais: dict,
    caminho_saida: str,
    dados_ponto: dict | None = None,
    dados_bpc: dict | None = None,
    meta_responsavel: dict | None = None
) -> None:
    """
    Monta e salva o PDF institucional do RMA em formato paisagem.
    Quando `dados_ponto` é fornecido, adiciona a seção de produtividade cruzada
    (dias trabalhados, horas totais, horas extras e média de atendimentos/dia).
    Quando `dados_bpc` é fornecido, adiciona o quadro resumo da situação cadastral
    dos beneficiários BPC/RMV (somente leitura da planilha BPC-RMV.xls).

    Args:
        dados_mensais (dict): Métricas agregadas retornadas por processador.py.
        caminho_saida (str): Caminho completo onde o PDF será salvo.
        dados_ponto (dict | None): Opcional. Resumo anual retornado por ponto.py.
        dados_bpc (dict | None): Opcional. Totais agregados retornados por bpc_rmv.py.
        meta_responsavel (dict | None): Opcional. Dados do servidor e setor
            ({nome, cargo, matricula, setor}).
    """
    os.makedirs(os.path.dirname(caminho_saida) or ".", exist_ok=True)

    # Estrutura de linhas do relatório: ("Rótulo exibido", "CHAVE_METRICA" ou "SEC" para cabeçalho de seção)
    linhas_relatorio = [
        ("ATENDIMENTOS CADASTRAIS NA UNIDADE (CRAS)", "SEC"),
        ("INCLUSÃO CADASTRAL REALIZADAS NA UNIDADE", "INC_UNID"),
        ("ATUALIZAÇÃO CADASTRAL REALIZADAS NA UNIDADE", "ATU_UNID"),
        ("TOTAL DE ATENDIMENTOS NA UNIDADE", "TOT_UNID"),
        ("  • Destes, quantos eram de BPC?", "BPC_UNID"),
        ("  • Destes, quantos eram de PBF?", "PBF_UNID"),
        ("  • Destes, quantos eram Unipessoais?", "UNI_UNID"),

        ("ATENDIMENTOS CADASTRAIS IN LOCO (DOMICILIAR)", "SEC"),
        ("ATUALIZAÇÃO IN LOCO", "ATU_INLOCO"),
        ("INCLUSÃO IN LOCO", "INC_INLOCO"),
        ("TOTAL DE ATENDIMENTOS IN LOCO", "TOT_INLOCO"),
        ("  • Destes, quantos eram de BPC?", "BPC_INLOCO"),
        ("  • Destes, quantos eram de PBF?", "PBF_INLOCO"),
        ("  • Destes, quantos eram Unipessoais?", "UNI_INLOCO"),

        ("CONSULTAS, IMPRESSÕES, SIBEC E EXCLUSÕES", "SEC"),
        ("TOTAL DE CONSULTAS / ORIENTAÇÕES", "CONSULTAS_TOT"),
        ("  • Consulta Cadastro Único", "CONS_CAD_UNICO"),
        ("  • Consulta no SIBEC", "CONS_SIBEC"),
        ("  • Impressão / Comprovante / Folha Resumo", "CONS_IMPRESSAO"),
        ("  • Senha / Apps Gov.br", "CONS_GOV_APP"),
        ("  • Outras Consultas", "CONS_OUTROS"),
        ("EXCLUSÕES CADASTRAIS", "EXCLUSOES"),

        ("DETALHAMENTO BPC (GERAL DO PERÍODO)", "SEC"),
        ("  • BPC Pessoa Idosa", "BPC_IDOSO"),
        ("  • BPC Pessoa com Deficiência (PcD)", "BPC_DEF"),
        ("  • BPC Não Especificado (sem definição na planilha)", "BPC_NAO_DEF"),
        ("TOTAL CONSOLIDADO DE DEMANDAS BPC", "BPC_TOTAL"),

        ("DEMANDAS ESPECÍFICAS / PROGRAMAS ACESSADOS", "SEC"),
        ("  • Carteira da Pessoa Idosa", "CART_IDOSO"),
        ("  • Tarifa Social de Energia Elétrica (TSEE)", "TAR_SOCIAL"),
        ("  • Programa Pé-de-Meia", "PE_MEIA"),
        ("  • Auxílio Gás / Gás do Povo", "GAS_POVO"),
        ("  • Isenção Concurso Público", "CONCURSO"),
        ("  • Seguro Defeso / Pescador", "SEG_DEFESO"),
        ("  • ID Jovem", "ID_JOVEM"),
        ("  • ProUni", "PROUNI"),
        ("  • FIES", "FIES"),
        ("  • Oxigênio Domiciliar", "OXIGENIO"),
        ("  • INSS (Orientações / Baixa Renda)", "INSS"),
    ]

    # Monta o cabeçalho e a matriz de valores, guardando índices de seções e totais para estilização
    cabecalho = ["INDICADOR / PROGRAMA"] + [m[:3] for m in MESES_ORDEM] + ["TOTAL"]
    matriz = [cabecalho]
    idx_secoes = []
    idx_totais = []

    for idx, (rotulo, chave) in enumerate(linhas_relatorio, start=1):
        if chave == "SEC":
            matriz.append([rotulo] + [""] * (len(MESES_ORDEM) + 1))
            idx_secoes.append(idx)
            continue

        linha = [rotulo]
        total_ano = 0
        for mes in MESES_ORDEM:
            val = dados_mensais.get(mes, {}).get(chave, 0)
            linha.append(str(val) if val > 0 else "-")
            total_ano += val
        linha.append(str(total_ano) if total_ano > 0 else "-")
        matriz.append(linha)

        if chave in ("TOT_UNID", "TOT_INLOCO", "CONSULTAS_TOT", "BPC_TOTAL"):
            idx_totais.append(idx)

    # --- SEÇÃO OPCIONAL: CRUZAMENTO COM FOLHA DE PONTO ---
    if dados_ponto:
        idx_secoes.append(len(matriz))
        matriz.append(["FREQUÊNCIA E PRODUTIVIDADE (RMA × FOLHA DE PONTO)"] + [""] * (len(MESES_ORDEM) + 1))

        linha_dias = ["  • Dias Trabalhados (AtendeNet)"]
        linha_horas = ["  • Horas Totais Trabalhadas"]
        linha_extras = ["  • Horas Extras"]
        linha_media = ["  • Média de Atendimentos / Dia Trabalhado"]

        tot_dias = 0
        tot_horas = 0.0
        tot_extras = 0.0
        tot_atend = 0

        for mes in MESES_ORDEM:
            info_p = dados_ponto.get(mes, {})
            d = info_p.get("DIAS_TRAB", 0)
            h = info_p.get("HORAS_TRAB", 0.0)
            e = info_p.get("HORAS_EXTRAS", 0.0)

            # Soma total de atendimentos no mês (Unidade + In Loco + Consultas)
            info_r = dados_mensais.get(mes, {})
            atend_mes = (
                info_r.get("TOT_UNID", 0)
                + info_r.get("TOT_INLOCO", 0)
                + info_r.get("CONSULTAS_TOT", 0)
            )

            tot_dias += d
            tot_horas += h
            tot_extras += e
            tot_atend += atend_mes

            linha_dias.append(str(d) if d > 0 else "-")
            linha_horas.append(f"{h:.1f}h" if d > 0 else "-")
            linha_extras.append(f"{e:.1f}h" if e > 0 else "-")
            linha_media.append(f"{atend_mes / d:.1f}" if d > 0 else "-")

        linha_dias.append(str(tot_dias) if tot_dias > 0 else "-")
        linha_horas.append(f"{tot_horas:.1f}h" if tot_dias > 0 else "-")
        linha_extras.append(f"{tot_extras:.1f}h" if tot_extras > 0 else "-")
        linha_media.append(f"{tot_atend / tot_dias:.1f}" if tot_dias > 0 else "-")

        matriz.append(linha_dias)
        matriz.append(linha_horas)
        matriz.append(linha_extras)
        idx_totais.append(len(matriz))
        matriz.append(linha_media)

    # Configuração do documento em formato paisagem (letter landscape)
    doc = SimpleDocTemplate(
        caminho_saida,
        pagesize=landscape(letter),
        leftMargin=24,
        rightMargin=24,
        topMargin=56,
        bottomMargin=36
    )

    titulo_sub = (
        "CONSOLIDADO MENSAL INTEGRADO — RMA, CONSULTAS, PROGRAMAS E PRODUTIVIDADE (PONTO)"
        if dados_ponto
        else "CONSOLIDADO MENSAL — SERVIÇOS CADASTRAIS, CONSULTAS, BPC E PROGRAMAS INTERSETORIAIS"
    )
    estilo_sub = ParagraphStyle(
        name="RMASub",
        fontName="Helvetica-Bold",
        fontSize=8.6,
        leading=10.5,
        textColor=colors.HexColor("#1E293B"),
        spaceAfter=4
    )

    elementos = [
        Paragraph(titulo_sub, estilo_sub),
        Spacer(1, 2)
    ]

    # Ajuste dinâmico de fonte e espaçamento vertical para caber em 1 página
    larguras = [264] + [35.5] * 12 + [44]
    tabela = Table(matriz, colWidths=larguras, repeatRows=1)

    pad_v = 0.85 if dados_ponto else 1.1
    font_corpo = 5.7 if dados_ponto else 6.0

    estilos = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1E3A8A")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.whitesmoke),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 6.5),
        ("ALIGN", (0, 0), (0, -1), "LEFT"),
        ("ALIGN", (1, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("FONTNAME", (0, 1), (-1, -1), "Helvetica"),
        ("FONTSIZE", (0, 1), (-1, -1), font_corpo),
        ("TOPPADDING", (0, 0), (-1, -1), pad_v),
        ("BOTTOMPADDING", (0, 0), (-1, -1), pad_v),
        ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#CBD5E1")),
        ("BACKGROUND", (-1, 1), (-1, -1), colors.HexColor("#F1F5F9")),
        ("FONTNAME", (-1, 1), (-1, -1), "Helvetica-Bold"),
    ]

    # Destaca as linhas de cabeçalho de seção (mescladas de ponta a ponta)
    for idx in idx_secoes:
        estilos.append(("BACKGROUND", (0, idx), (-1, idx), colors.HexColor("#334155")))
        estilos.append(("TEXTCOLOR", (0, idx), (-1, idx), colors.whitesmoke))
        estilos.append(("FONTNAME", (0, idx), (-1, idx), "Helvetica-Bold"))
        estilos.append(("SPAN", (0, idx), (-1, idx)))

    # Destaca as linhas de totais consolidados e média de produtividade
    for idx in idx_totais:
        estilos.append(("BACKGROUND", (0, idx), (-1, idx), colors.HexColor("#E2E8F0")))
        estilos.append(("FONTNAME", (0, idx), (-1, idx), "Helvetica-Bold"))

    tabela.setStyle(TableStyle(estilos))
    elementos.append(tabela)

    # --- QUADRO OPCIONAL: SITUAÇÃO CADASTRAL BPC/RMV ---
    if dados_bpc:
        aba_nome = dados_bpc.get("ABA_ORIGEM", "SUL")
        elementos.append(Spacer(1, 10))
        elementos.append(
            Paragraph(
                f"PANORAMA BPC / RMV — SITUAÇÃO CADASTRAL (FONTE: BPC-RMV.xls | ABA {aba_nome} — SOMENTE LEITURA)",
                estilo_sub
            )
        )

        matriz_bpc = [
            [
                "TOTAL BPC / RMV",
                "ATUALIZADOS",
                "DESATUALIZADOS",
                "NÃO CADASTRADOS",
                "ÓBITOS REGISTRADOS"
            ],
            [
                str(dados_bpc.get("BPC_RMV_TOTAL", 0)),
                str(dados_bpc.get("BPC_RMV_ATUALIZADOS", 0)),
                str(dados_bpc.get("BPC_RMV_DESATUALIZADOS", 0)),
                str(dados_bpc.get("BPC_RMV_NAO_CADASTRADOS", 0)),
                str(dados_bpc.get("BPC_RMV_OBITOS", 0)),
            ]
        ]

        larguras_bpc = [146.8] * 5
        tabela_bpc = Table(matriz_bpc, colWidths=larguras_bpc)
        tabela_bpc.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#0F766E")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.whitesmoke),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, 0), 7.0),
            ("BACKGROUND", (0, 1), (-1, 1), colors.HexColor("#F8FAFC")),
            ("FONTNAME", (0, 1), (-1, 1), "Helvetica-Bold"),
            ("FONTSIZE", (0, 1), (-1, 1), 9.0),
            ("ALIGN", (0, 0), (-1, -1), "CENTER"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E1")),
        ]))
        elementos.append(tabela_bpc)

    def ao_desenhar_pagina(canvas, doc):
        """Encaminha os metadados do responsável ao callback de cabeçalho/rodapé."""
        _desenhar_cabecalho_rodape(canvas, doc, meta_responsavel)

    doc.build(elementos, onFirstPage=ao_desenhar_pagina, onLaterPages=ao_desenhar_pagina)
    