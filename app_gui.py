"""
Módulo: app_gui.py
Projeto: Gerador RMA Gestão — Cadastro Único, Frequência & Contracheques

Descrição:
    Interface gráfica desktop (CustomTkinter) para operação 100% offline.
    Inicia com todos os campos de identificação e caminhos em branco (com
    placeholders orientativos), mantendo apenas o quadro de Status e Log.
    Permite informar os dados do responsável e da unidade/setor, selecionar
    arquivos, escolher explicitamente a aba da planilha BPC-RMV.xls e gerar
    relatórios independentes (RMA, Painel de Apoio, Ponto, Contracheques)
    ou integrado (RMA × Ponto).
    Adiciona carimbo de data/hora aos PDFs gerados para evitar sobrescrita.
    Inclui alternância de tema (Claro/Escuro), guia rápido e créditos do autor.

Entradas:
    - Dados do responsável (nome, cargo, matrícula opcional e setor/unidade).
    - Planilha anual (.xlsx) do Cadastro Único selecionada pelo usuário.
    - Planilha BPC-RMV (.xls / .xlsx) opcional e aba/CRAS correspondente.
    - Pasta contendo os espelhos de ponto em PDF (AtendeNet).
    - Pasta contendo os contracheques em PDF (AtendeNet / IPM Sistemas).

Saídas:
    - Arquivos PDF personalizados com data e hora no nome na pasta de saída.

Autor: Juliano França da Mata
Unidade: CRAS Sul — Campo Belo/MG
Licença: Todos os direitos reservados (Copyright © 2026 Juliano França da Mata)
Privacidade: Processamento 100% local (offline), sem envio de dados à nuvem.
"""

import os
import subprocess
import sys
import threading
from datetime import datetime
import tkinter as tk
from tkinter import filedialog, messagebox
import customtkinter as ctk

from src.processador import extrair_dados_anuais, extrair_painel_apoio
from src.gerador_pdf import criar_relatorio_pdf
from src.ponto import extrair_pontos_anuais, gerar_pdf_ponto
from src.bpc_rmv import extrair_resumo_bpc
from src.contracheque import extrair_contracheques_anuais, gerar_pdf_contracheque
from src.painel import gerar_pdf_painel


# Configuração global inicial de aparência da biblioteca CustomTkinter
ctk.set_appearance_mode("Dark")  # Inicia no modo escuro (pode alternar no botão do topo)
ctk.set_default_color_theme("blue")

# Opções padronizadas de setor/unidade e abas válidas da planilha BPC-RMV
SETORES_UNIDADES = ["CRAS Sul", "CRAS Norte", "CRAS Leste", "CRAS Oeste", "CREAS", "SMAS"]
ABAS_BPC_VALIDAS = ["SUL", "NORTE", "LESTE", "ZONA RURAL", "GERAL"]
MAPA_SETOR_ABA_BPC = {
    "CRAS Sul": "SUL",
    "CRAS Norte": "NORTE",
    "CRAS Leste": "LESTE",
}


class AppGeradorRMA(ctk.CTk):
    """
    Janela principal da aplicação desktop (CustomTkinter).
    Organiza os fluxos em 4 abas (RMA/Painel, Folha de Ponto, Integrado e Contracheques)
    e executa o processamento em segundo plano (thread) para manter a interface responsiva.
    """

    def __init__(self):
        """Inicializa a janela e constrói a interface com campos em branco."""
        super().__init__()

        self.title("Gerador RMA Gestão — Cadastro Único, Ponto & Contracheques")
        self.geometry("840x740")
        self.minsize(780, 670)

        # Menus suspensos iniciam sem unidade pré-selecionada
        self.var_setor = tk.StringVar(value="Selecione o setor...")
        self.var_aba_bpc = tk.StringVar(value="Selecione o CRAS...")

        self._montar_interface()

    def _montar_interface(self):
        """Constrói o cabeçalho institucional, dados do responsável, as 4 abas, saída e log."""
        # --- Cabeçalho institucional ---
        header = ctk.CTkFrame(self, fg_color="#1E3A8A", corner_radius=0, height=76)
        header.pack(fill="x")
        header.pack_propagate(False)

        # Lado esquerdo do cabeçalho (título e subtítulo)
        titulos_frame = ctk.CTkFrame(header, fg_color="transparent")
        titulos_frame.pack(side="left", fill="both", expand=True, padx=20, pady=12)

        ctk.CTkLabel(
            titulos_frame,
            text="GERADOR RMA GESTÃO — CADASTRO ÚNICO & PONTO",
            font=ctk.CTkFont(size=16, weight="bold"),
            text_color="white",
        ).pack(anchor="w")

        ctk.CTkLabel(
            titulos_frame,
            text="Prefeitura de Campo Belo/MG  |  SMAS  |  Processamento 100% Offline (LGPD)",
            font=ctk.CTkFont(size=12),
            text_color="#CBD5E1",
        ).pack(anchor="w", pady=(2, 0))

        # Lado direito do cabeçalho (Tema, Como Usar e Autor)
        acoes_frame = ctk.CTkFrame(header, fg_color="transparent")
        acoes_frame.pack(side="right", padx=16, pady=18)

        self.btn_tema = ctk.CTkButton(
            acoes_frame,
            text="☀ Claro",
            width=74,
            height=28,
            font=ctk.CTkFont(size=11, weight="bold"),
            fg_color="#334155",
            hover_color="#475569",
            command=self._alternar_tema,
        )
        self.btn_tema.pack(side="left", padx=(0, 6))

        ctk.CTkButton(
            acoes_frame,
            text="Como Usar",
            width=84,
            height=28,
            font=ctk.CTkFont(size=11, weight="bold"),
            fg_color="#0F766E",
            hover_color="#115E59",
            command=self._abrir_janela_como_usar,
        ).pack(side="left", padx=(0, 6))

        ctk.CTkButton(
            acoes_frame,
            text="Sobre",
            width=64,
            height=28,
            font=ctk.CTkFont(size=11, weight="bold"),
            fg_color="#475569",
            hover_color="#64748B",
            command=self._abrir_janela_sobre,
        ).pack(side="left")

        # --- Bloco: Dados do Responsável / Unidade (em branco com placeholders) ---
        frame_resp = ctk.CTkFrame(self)
        frame_resp.pack(fill="x", padx=20, pady=(12, 6))

        ctk.CTkLabel(
            frame_resp,
            text="Responsável (PDF):",
            font=ctk.CTkFont(weight="bold", size=12),
        ).grid(row=0, column=0, padx=(12, 6), pady=(10, 4), sticky="w")
        self.entry_resp_nome = ctk.CTkEntry(
            frame_resp,
            placeholder_text="Digite seu nome completo",
            width=250,
        )
        self.entry_resp_nome.grid(row=0, column=1, padx=4, pady=(10, 4), sticky="ew")

        ctk.CTkLabel(
            frame_resp,
            text="Setor / Unidade:",
            font=ctk.CTkFont(weight="bold", size=12),
        ).grid(row=0, column=2, padx=(12, 6), pady=(10, 4), sticky="w")
        ctk.CTkOptionMenu(
            frame_resp,
            variable=self.var_setor,
            values=SETORES_UNIDADES,
            width=165,
            command=self._ao_trocar_setor,
        ).grid(row=0, column=3, padx=(4, 12), pady=(10, 4), sticky="ew")

        ctk.CTkLabel(
            frame_resp,
            text="Cargo:",
            font=ctk.CTkFont(weight="bold", size=12),
        ).grid(row=1, column=0, padx=(12, 6), pady=(4, 10), sticky="w")
        self.entry_resp_cargo = ctk.CTkEntry(
            frame_resp,
            placeholder_text="Digite seu cargo",
            width=250,
        )
        self.entry_resp_cargo.grid(row=1, column=1, padx=4, pady=(4, 10), sticky="ew")

        ctk.CTkLabel(
            frame_resp,
            text="Matrícula (opc.):",
            font=ctk.CTkFont(weight="bold", size=12),
        ).grid(row=1, column=2, padx=(12, 6), pady=(4, 10), sticky="w")
        self.entry_resp_matricula = ctk.CTkEntry(
            frame_resp,
            placeholder_text="Opcional (evite usar CPF)",
            width=165,
        )
        self.entry_resp_matricula.grid(row=1, column=3, padx=(4, 12), pady=(4, 10), sticky="ew")

        frame_resp.columnconfigure(1, weight=1)

        # --- Abas principais ---
        self.tabs = ctk.CTkTabview(self, height=320)
        self.tabs.pack(fill="x", padx=20, pady=(6, 10))

        tab_rma = self.tabs.add("1. RMA (Cadastro Único)")
        tab_ponto = self.tabs.add("2. Folha de Ponto (AtendeNet)")
        tab_int = self.tabs.add("3. Integrado (RMA × Ponto)")
        tab_cc = self.tabs.add("4. Contracheques (AtendeNet)")

        self._montar_aba_rma(tab_rma)
        self._montar_aba_ponto(tab_ponto)
        self._montar_aba_integrado(tab_int)
        self._montar_aba_contracheques(tab_cc)

        # --- Seletor de pasta de saída (comum às 4 abas, em branco) ---
        frame_saida = ctk.CTkFrame(self)
        frame_saida.pack(fill="x", padx=20, pady=(0, 10))

        ctk.CTkLabel(
            frame_saida,
            text="Pasta de saída dos PDFs:",
            font=ctk.CTkFont(weight="bold"),
        ).grid(row=0, column=0, padx=10, pady=10, sticky="w")

        self.entry_pasta_saida = ctk.CTkEntry(
            frame_saida,
            placeholder_text="Selecione a pasta onde os PDFs serão salvos",
            width=410,
        )
        self.entry_pasta_saida.grid(row=0, column=1, padx=5, pady=10, sticky="ew")

        ctk.CTkButton(
            frame_saida, text="Selecionar...", width=100, command=self._selecionar_saida
        ).grid(row=0, column=2, padx=(5, 10), pady=10)
        frame_saida.columnconfigure(1, weight=1)

        # --- Painel de Log / Status (único campo com texto inicial) ---
        frame_log = ctk.CTkFrame(self)
        frame_log.pack(fill="both", expand=True, padx=20, pady=(0, 15))

        top_log = ctk.CTkFrame(frame_log, fg_color="transparent")
        top_log.pack(fill="x", padx=10, pady=(8, 4))

        ctk.CTkLabel(top_log, text="Status e Log:", font=ctk.CTkFont(weight="bold")).pack(
            side="left"
        )
        ctk.CTkButton(
            top_log,
            text="Abrir Pasta de Relatórios",
            width=170,
            height=26,
            fg_color="#334155",
            hover_color="#1E293B",
            command=self._abrir_pasta_saida,
        ).pack(side="right")

        self.txt_log = ctk.CTkTextbox(frame_log, height=110, font=ctk.CTkFont(family="Consolas", size=11))
        self.txt_log.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        self._log("Pronto. Preencha seus dados, selecione os arquivos/pastas e clique em gerar.")

    # --- Utilitário para atualizar CTkEntry mantendo placeholder quando vazio ---
    def _definir_texto_entry(self, entry: ctk.CTkEntry, valor: str):
        """Substitui o conteúdo de um CTkEntry sem quebrar o placeholder_text."""
        entry.delete(0, "end")
        if valor:
            entry.insert(0, valor)

    # --- Ações auxiliares e botões do cabeçalho ---
    def _ao_trocar_setor(self, setor_escolhido: str):
        """Sincroniza a aba sugerida do BPC-RMV ao alterar o setor/unidade."""
        aba_sugerida = MAPA_SETOR_ABA_BPC.get(setor_escolhido)
        if aba_sugerida:
            self.var_aba_bpc.set(aba_sugerida)
        else:
            self.var_aba_bpc.set("Selecione o CRAS...")

    def _alternar_tema(self):
        """Alterna dinamicamente entre modo Escuro e modo Claro."""
        if ctk.get_appearance_mode() == "Dark":
            ctk.set_appearance_mode("Light")
            self.btn_tema.configure(text="🌙 Escuro")
        else:
            ctk.set_appearance_mode("Dark")
            self.btn_tema.configure(text="☀ Claro")

    def _abrir_janela_como_usar(self):
        """Abre uma janela modal com o guia rápido de utilização do aplicativo."""
        janela = ctk.CTkToplevel(self)
        janela.title("Como Usar — Gerador RMA Gestão")
        janela.geometry("590x500")
        janela.resizable(False, False)
        janela.transient(self)
        janela.grab_set()

        topo = ctk.CTkFrame(janela, fg_color="#0F766E", corner_radius=0, height=54)
        topo.pack(fill="x")
        topo.pack_propagate(False)
        ctk.CTkLabel(
            topo,
            text="Guia Rápido — Como Usar o Aplicativo",
            font=ctk.CTkFont(size=15, weight="bold"),
            text_color="white",
        ).pack(anchor="w", padx=18, pady=14)

        texto = (
            "1. Dados do Responsável e Unidade (topo da janela):\n"
            "   • Digite seu Nome completo, Cargo, Setor/Unidade e, se desejar,\n"
            "     sua Matrícula (recomendada no lugar do CPF — LGPD).\n"
            "   • Esses dados serão impressos automaticamente no cabeçalho dos PDFs.\n\n"
            "2. Aba 'RMA (Cadastro Único)':\n"
            "   • Selecione a planilha operacional anual (.xlsx ou .xlsm).\n"
            "   • (Opcional) Selecione a planilha BPC-RMV.xls e escolha explicitamente\n"
            "     a aba/unidade desejada (SUL, NORTE, LESTE, ZONA RURAL ou GERAL).\n"
            "     O arquivo original nunca é alterado ou mesclado.\n"
            "   • Clique em 'Gerar Relatório RMA' para o PDF consolidado ou em\n"
            "     'Gerar Painel de Apoio (Gráficos)' para a análise por PSF e horários.\n\n"
            "3. Aba 'Folha de Ponto (AtendeNet)':\n"
            "   • Selecione a pasta contendo os espelhos de ponto mensais em PDF.\n"
            "   • Clique em 'Gerar Resumo de Ponto'.\n\n"
            "4. Aba 'Integrado (RMA × Ponto)':\n"
            "   • Usa os arquivos das Abas 1 e 2 e gera os dois relatórios independentes\n"
            "     mais o PDF integrado com a média de atendimentos por dia trabalhado.\n\n"
            "5. Aba 'Contracheques (AtendeNet)':\n"
            "   • Selecione a pasta contendo seus contracheques em PDF (mensal, férias e 13º).\n"
            "   • Clique em 'Gerar Resumo de Contracheques'.\n\n"
            "6. Pasta de Saída e Histórico:\n"
            "   • Todos os PDFs são salvos com data e hora no nome, evitando erros de\n"
            "     arquivo aberto e mantendo histórico automático das versões.\n"
            "   • Todo o processamento ocorre 100% offline na máquina local (LGPD)."
        )

        box = ctk.CTkTextbox(janela, font=ctk.CTkFont(size=12), wrap="word")
        box.pack(fill="both", expand=True, padx=18, pady=(14, 10))
        box.insert("1.0", texto)
        box.configure(state="disabled")

        ctk.CTkButton(janela, text="Fechar", width=110, command=janela.destroy).pack(pady=(0, 14))

    def _abrir_janela_sobre(self):
        """Abre uma janela modal com informações institucionais, autoria e formações."""
        janela = ctk.CTkToplevel(self)
        janela.title("Sobre — Gerador RMA Gestão")
        janela.geometry("560x440")
        janela.resizable(False, False)
        janela.transient(self)
        janela.grab_set()

        topo = ctk.CTkFrame(janela, fg_color="#1E3A8A", corner_radius=0, height=58)
        topo.pack(fill="x")
        topo.pack_propagate(False)
        ctk.CTkLabel(
            topo,
            text="Sobre o Sistema",
            font=ctk.CTkFont(size=15, weight="bold"),
            text_color="white",
        ).pack(anchor="w", padx=18, pady=16)

        corpo = ctk.CTkFrame(janela)
        corpo.pack(fill="both", expand=True, padx=18, pady=14)

        info_linhas = [
            ("Sistema:", "Gerador RMA Gestão — CadÚnico, Ponto & Contracheques"),
            ("Versão:", "2026.1 (Desktop Offline)"),
            ("Autor:", "Juliano França da Mata"),
            ("Cargo / Unidade:", "Agente Administrativo — CRAS Sul (SMAS)"),
            ("Município:", "Campo Belo / MG"),
            (
                "Formações:",
                "• Bacharelado em Ciência de Dados e IA — UniDomBosco (2023–2026)\n"
                "• Tecnólogo em Gestão de TI — UniCesumar (2020–ago/2022)\n"
                "• Formação em Análise de Dados — Resília Educação (nov/2021–abr/2022)"
                "• Técnico em Informática / Sistemas — NET (2003–2004)\n",
            ),
            ("Licença:", "Todos os direitos reservados (Copyright © 2026 Juliano França da Mata)"),
            ("Privacidade:", "Processamento 100% local e offline (LGPD)"),
        ]

        for i, (rotulo, valor) in enumerate(info_linhas):
            ctk.CTkLabel(
                corpo,
                text=rotulo,
                font=ctk.CTkFont(size=12, weight="bold"),
                anchor="nw",
            ).grid(row=i, column=0, padx=(14, 10), pady=5, sticky="nw")
            ctk.CTkLabel(
                corpo,
                text=valor,
                font=ctk.CTkFont(size=12),
                justify="left",
                anchor="w",
                wraplength=360,
            ).grid(row=i, column=1, padx=(0, 14), pady=5, sticky="w")

        ctk.CTkButton(janela, text="Fechar", width=110, command=janela.destroy).pack(pady=(0, 14))

    def _montar_aba_rma(self, parent):
        """Monta os controles da Aba 1 (RMA + BPC-RMV opcional + Painel de Apoio)."""
        ctk.CTkLabel(
            parent,
            text="Planilha Operacional Anual (.xlsx):",
            font=ctk.CTkFont(weight="bold"),
        ).pack(anchor="w", padx=15, pady=(10, 4))

        row = ctk.CTkFrame(parent, fg_color="transparent")
        row.pack(fill="x", padx=15)
        self.entry_planilha = ctk.CTkEntry(
            row,
            placeholder_text="Selecione a planilha anual do Cadastro Único (.xlsx ou .xlsm)",
        )
        self.entry_planilha.pack(side="left", fill="x", expand=True, padx=(0, 8))
        ctk.CTkButton(row, text="Procurar...", width=100, command=self._selecionar_planilha).pack(side="right")

        # --- Campo opcional: Planilha BPC-RMV.xls (somente leitura) ---
        ctk.CTkLabel(
            parent,
            text="Planilha BPC-RMV (.xls) — Opcional (somente leitura):",
            font=ctk.CTkFont(weight="bold"),
        ).pack(anchor="w", padx=15, pady=(10, 4))

        row_bpc = ctk.CTkFrame(parent, fg_color="transparent")
        row_bpc.pack(fill="x", padx=15)
        self.entry_bpc = ctk.CTkEntry(
            row_bpc,
            placeholder_text="Opcional: selecione a planilha BPC-RMV (.xls ou .xlsx)",
        )
        self.entry_bpc.pack(side="left", fill="x", expand=True, padx=(0, 8))
        ctk.CTkButton(row_bpc, text="Procurar...", width=90, command=self._selecionar_bpc).pack(side="left", padx=(0, 6))
        ctk.CTkButton(
            row_bpc,
            text="Limpar",
            width=70,
            fg_color="#64748B",
            hover_color="#475569",
            command=self._limpar_bpc,
        ).pack(side="right")

        # --- Seletor obrigatório da aba/unidade na planilha BPC-RMV ---
        row_aba = ctk.CTkFrame(parent, fg_color="transparent")
        row_aba.pack(fill="x", padx=15, pady=(8, 0))
        ctk.CTkLabel(
            row_aba,
            text="Aba / Unidade na planilha BPC-RMV:",
            font=ctk.CTkFont(weight="bold"),
        ).pack(side="left", padx=(0, 8))
        self.menu_aba_bpc = ctk.CTkOptionMenu(
            row_aba,
            variable=self.var_aba_bpc,
            values=ABAS_BPC_VALIDAS,
            width=190,
        )
        self.menu_aba_bpc.pack(side="left")

        ctk.CTkLabel(
            parent,
            text="Gera RMA_CADASTRO_UNICO_2026 ou PAINEL_APOIO_2026 (gráficos de PSF e horários de pico).",
            text_color=("#334155", "#CBD5E1"),
            font=ctk.CTkFont(family="Segoe UI", size=12),
            justify="left",
            wraplength=740,
        ).pack(anchor="w", padx=15, pady=(10, 10))

        # --- Botões lado a lado: RMA e Painel de Apoio (Gráficos) ---
        row_botoes = ctk.CTkFrame(parent, fg_color="transparent")
        row_botoes.pack(pady=4)

        self.btn_rma = ctk.CTkButton(
            row_botoes,
            text="Gerar Relatório RMA",
            width=210,
            height=40,
            font=ctk.CTkFont(size=13, weight="bold"),
            command=self._iniciar_rma,
        )
        self.btn_rma.pack(side="left", padx=(0, 10))

        self.btn_painel = ctk.CTkButton(
            row_botoes,
            text="Gerar Painel de Apoio (Gráficos)",
            width=250,
            height=40,
            fg_color="#0F766E",
            hover_color="#115E59",
            font=ctk.CTkFont(size=13, weight="bold"),
            command=self._iniciar_painel,
        )
        self.btn_painel.pack(side="left")

    def _montar_aba_ponto(self, parent):
        """Monta os controles da Aba 2 (geração independente do Resumo de Ponto)."""
        ctk.CTkLabel(
            parent,
            text="Pasta com Espelhos de Ponto em PDF (AtendeNet):",
            font=ctk.CTkFont(weight="bold"),
        ).pack(anchor="w", padx=15, pady=(18, 5))

        row = ctk.CTkFrame(parent, fg_color="transparent")
        row.pack(fill="x", padx=15)
        self.entry_pasta_ponto = ctk.CTkEntry(
            row,
            placeholder_text="Selecione a pasta contendo os PDFs de ponto",
        )
        self.entry_pasta_ponto.pack(side="left", fill="x", expand=True, padx=(0, 8))
        ctk.CTkButton(row, text="Procurar...", width=100, command=self._selecionar_ponto).pack(side="right")

        ctk.CTkLabel(
            parent,
            text="Gera RESUMO_PONTO_2026_<DATA_HORA>.pdf com dias trabalhados, horas totais e horas extras.",
            text_color=("#334155", "#CBD5E1"),
            font=ctk.CTkFont(family="Segoe UI", size=12),
            justify="left",
            wraplength=740,
        ).pack(anchor="w", padx=15, pady=(14, 22))

        self.btn_ponto = ctk.CTkButton(
            parent,
            text="Gerar Resumo de Ponto",
            height=40,
            font=ctk.CTkFont(size=14, weight="bold"),
            command=self._iniciar_ponto,
        )
        self.btn_ponto.pack(padx=15, pady=5)

    def _montar_aba_integrado(self, parent):
        """Monta os controles da Aba 3 (geração dos dois PDFs + relatório cruzado)."""
        ctk.CTkLabel(
            parent,
            text="Consolidação Completa (Independentes + Cruzado)",
            font=ctk.CTkFont(size=14, weight="bold"),
        ).pack(anchor="w", padx=15, pady=(24, 10))

        ctk.CTkLabel(
            parent,
            text=(
                "Utiliza a planilha (e o BPC-RMV opcional + aba selecionada) da Aba 1 e os PDFs de ponto da Aba 2. "
                "Gera os dois relatórios independentes mais o RMA_INTEGRADO_2026_<DATA_HORA>.pdf "
                "(com média de atendimentos por dia trabalhado)."
            ),
            text_color=("#334155", "#CBD5E1"),
            font=ctk.CTkFont(family="Segoe UI", size=13),
            justify="left",
            wraplength=740,
        ).pack(anchor="w", padx=15, pady=(0, 26))

        self.btn_int = ctk.CTkButton(
            parent,
            text="Gerar Todos (RMA + Ponto + Integrado)",
            height=42,
            fg_color="#0F766E",
            hover_color="#115E59",
            font=ctk.CTkFont(size=14, weight="bold"),
            command=self._iniciar_todos,
        )
        self.btn_int.pack(padx=15, pady=5)

    def _montar_aba_contracheques(self, parent):
        """Monta os controles da Aba 4 (resumo anual de contracheques, férias e 13º)."""
        ctk.CTkLabel(
            parent,
            text="Pasta com Contracheques em PDF (AtendeNet / IPM Sistemas):",
            font=ctk.CTkFont(weight="bold"),
        ).pack(anchor="w", padx=15, pady=(18, 5))

        row = ctk.CTkFrame(parent, fg_color="transparent")
        row.pack(fill="x", padx=15)
        self.entry_pasta_cc = ctk.CTkEntry(
            row,
            placeholder_text="Selecione a pasta contendo os PDFs de contracheques",
        )
        self.entry_pasta_cc.pack(side="left", fill="x", expand=True, padx=(0, 8))
        ctk.CTkButton(row, text="Procurar...", width=100, command=self._selecionar_contracheque).pack(side="right")

        ctk.CTkLabel(
            parent,
            text=(
                "Gera RESUMO_CONTRACHEQUE_2026_<DATA_HORA>.pdf consolidando Folha Mensal, "
                "Horas Extras pagas, Férias (1/3 constitucional) e 13º Salário."
            ),
            text_color=("#334155", "#CBD5E1"),
            font=ctk.CTkFont(family="Segoe UI", size=12),
            justify="left",
            wraplength=740,
        ).pack(anchor="w", padx=15, pady=(14, 22))

        self.btn_cc = ctk.CTkButton(
            parent,
            text="Gerar Resumo de Contracheques",
            height=40,
            fg_color="#1D4ED8",
            hover_color="#1E40AF",
            font=ctk.CTkFont(size=14, weight="bold"),
            command=self._iniciar_contracheque,
        )
        self.btn_cc.pack(padx=15, pady=5)

    # --- Seletores e ações auxiliares dos botões ---
    def _limpar_bpc(self):
        """Limpa o caminho da planilha BPC-RMV e reseta a seleção de aba."""
        self._definir_texto_entry(self.entry_bpc, "")
        self.var_aba_bpc.set("Selecione o CRAS...")

    def _iniciar_rma(self):
        """Inicia a geração apenas do relatório RMA."""
        self._iniciar_tarefa("rma")

    def _iniciar_painel(self):
        """Inicia a geração do Painel de Apoio (gráficos de PSF e horários)."""
        self._iniciar_tarefa("painel")

    def _iniciar_ponto(self):
        """Inicia a geração apenas do resumo de folha de ponto."""
        self._iniciar_tarefa("ponto")

    def _iniciar_todos(self):
        """Inicia a geração dos relatórios RMA, Ponto e Integrado."""
        self._iniciar_tarefa("todos")

    def _iniciar_contracheque(self):
        """Inicia a geração apenas do resumo anual de contracheques."""
        self._iniciar_tarefa("contracheque")

    def _mostrar_sucesso(self):
        """Exibe diálogo de conclusão na thread principal."""
        messagebox.showinfo("Concluído", "Relatório(s) gerado(s) com sucesso!")

    def _mostrar_erro(self, erro: Exception):
        """Exibe diálogo de erro na thread principal."""
        messagebox.showerror("Erro", str(erro))

    def _selecionar_planilha(self):
        """Abre diálogo do sistema para selecionar a planilha Excel (.xlsx / .xlsm)."""
        caminho = filedialog.askopenfilename(
            title="Selecione a planilha do Cadastro Único",
            filetypes=[("Planilhas Excel", "*.xlsx *.xlsm")],
        )
        if caminho:
            self._definir_texto_entry(self.entry_planilha, caminho)

    def _selecionar_bpc(self):
        """Abre diálogo do sistema para selecionar a planilha BPC-RMV (.xls / .xlsx)."""
        caminho = filedialog.askopenfilename(
            title="Selecione a planilha BPC-RMV",
            filetypes=[("Planilhas Excel", "*.xls *.xlsx *.xlsm")],
        )
        if caminho:
            self._definir_texto_entry(self.entry_bpc, caminho)

    def _selecionar_ponto(self):
        """Abre diálogo do sistema para selecionar a pasta dos PDFs de ponto."""
        pasta = filedialog.askdirectory(title="Selecione a pasta com os PDFs do AtendeNet")
        if pasta:
            self._definir_texto_entry(self.entry_pasta_ponto, pasta)

    def _selecionar_contracheque(self):
        """Abre diálogo do sistema para selecionar a pasta dos PDFs de contracheques."""
        pasta = filedialog.askdirectory(title="Selecione a pasta com os PDFs de contracheques")
        if pasta:
            self._definir_texto_entry(self.entry_pasta_cc, pasta)

    def _selecionar_saida(self):
        """Abre diálogo do sistema para selecionar a pasta de destino dos PDFs."""
        pasta = filedialog.askdirectory(title="Selecione a pasta de saída dos relatórios")
        if pasta:
            self._definir_texto_entry(self.entry_pasta_saida, pasta)

    def _abrir_pasta_saida(self):
        """Abre a pasta onde os PDFs foram salvos diretamente no explorador de arquivos do SO."""
        pasta = self.entry_pasta_saida.get().strip()
        if not pasta:
            messagebox.showwarning("Pasta não informada", "Selecione primeiro a pasta de saída dos PDFs.")
            return
        os.makedirs(pasta, exist_ok=True)
        if sys.platform == "win32":
            os.startfile(pasta)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", pasta])
        else:
            subprocess.Popen(["xdg-open", pasta])

    # --- Controle de log e execução em segundo plano (thread-safe) ---
    def _log(self, msg: str):
        """Adiciona uma mensagem ao final da caixa de log e rola automaticamente."""
        self.txt_log.insert("end", f"{msg}\n")
        self.txt_log.see("end")

    def _set_botoes(self, estado: str):
        """Habilita ('normal') ou desabilita ('disabled') os botões de geração."""
        self.btn_rma.configure(state=estado)
        self.btn_painel.configure(state=estado)
        self.btn_ponto.configure(state=estado)
        self.btn_int.configure(state=estado)
        self.btn_cc.configure(state=estado)

    def _iniciar_tarefa(self, modo: str):
        """
        Desabilita os botões durante o processamento e dispara a execução em uma
        thread separada (daemon) para evitar travamento da janela principal.

        Args:
            modo (str): 'rma', 'painel', 'ponto', 'todos' ou 'contracheque'.
        """
        self._set_botoes("disabled")
        threading.Thread(target=self._executar, args=(modo,), daemon=True).start()

    def _executar(self, modo: str):
        """
        Executa o processamento conforme o modo escolhido e gera os PDFs
        personalizados com carimbo de data e hora no nome do arquivo.
        Todas as atualizações visuais são agendadas na thread principal via self.after().

        Args:
            modo (str): 'rma', 'painel', 'ponto', 'todos' ou 'contracheque'.
        """
        nome_resp = self.entry_resp_nome.get().strip()
        cargo_resp = self.entry_resp_cargo.get().strip()
        matricula_resp = self.entry_resp_matricula.get().strip()
        setor_resp = self.var_setor.get().strip()

        planilha = self.entry_planilha.get().strip()
        caminho_bpc = self.entry_bpc.get().strip()
        aba_bpc = self.var_aba_bpc.get().strip()
        pasta_ponto = self.entry_pasta_ponto.get().strip()
        pasta_cc = self.entry_pasta_cc.get().strip()
        pasta_saida = self.entry_pasta_saida.get().strip()

        try:
            if not pasta_saida:
                raise ValueError("Selecione a pasta de saída onde os PDFs serão salvos.")
            if setor_resp not in SETORES_UNIDADES:
                raise ValueError("Selecione o Setor / Unidade no topo da janela.")

            meta_responsavel = {
                "nome": nome_resp or "Não informado",
                "cargo": cargo_resp or "Não informado",
                "matricula": matricula_resp,
                "setor": setor_resp,
            }

            os.makedirs(pasta_saida, exist_ok=True)

            # Carimbo de data e hora para evitar sobrescrita / erro de arquivo em uso
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            saida_rma = os.path.join(pasta_saida, f"RMA_CADASTRO_UNICO_2026_{timestamp}.pdf")
            saida_painel = os.path.join(pasta_saida, f"PAINEL_APOIO_2026_{timestamp}.pdf")
            saida_ponto = os.path.join(pasta_saida, f"RESUMO_PONTO_2026_{timestamp}.pdf")
            saida_integrado = os.path.join(pasta_saida, f"RMA_INTEGRADO_2026_{timestamp}.pdf")
            saida_cc = os.path.join(pasta_saida, f"RESUMO_CONTRACHEQUE_2026_{timestamp}.pdf")

            dados_rma = None
            dados_ponto = None
            dados_bpc = None

            # Processa e gera o Painel de Apoio (Gráficos PSF e Horários de Pico)
            if modo == "painel":
                if not planilha:
                    raise ValueError("Selecione a Planilha Operacional Anual (.xlsx ou .xlsm).")
                if not os.path.isfile(planilha):
                    raise FileNotFoundError(f"Planilha não encontrada:\n{planilha}")
                self.after(0, self._log, f"[...] Gerando Painel de Apoio de: {os.path.basename(planilha)}")
                dados_painel = extrair_painel_apoio(planilha)
                gerar_pdf_painel(
                    dados_painel,
                    saida_painel,
                    meta_responsavel=meta_responsavel,
                )
                self.after(0, self._log, f"[OK] Painel de Apoio gerado: {saida_painel}")

            # Leitura opcional da planilha BPC-RMV.xls com validação explícita da aba
            if modo in ("rma", "todos") and caminho_bpc:
                if aba_bpc not in ABAS_BPC_VALIDAS:
                    raise ValueError(
                        "Selecione explicitamente a aba/unidade da planilha BPC-RMV "
                        "(SUL, NORTE, LESTE, ZONA RURAL ou GERAL) antes de gerar."
                    )
                if os.path.isfile(caminho_bpc):
                    self.after(0, self._log, f"[...] Lendo BPC-RMV (aba {aba_bpc}): {os.path.basename(caminho_bpc)}")
                    dados_bpc = extrair_resumo_bpc(caminho_bpc, aba=aba_bpc)
                    self.after(
                        0,
                        self._log,
                        f"[OK] BPC-RMV ({aba_bpc}) carregado: {dados_bpc.get('BPC_RMV_DESATUALIZADOS', 0)} desatualizados."
                    )
                else:
                    self.after(0, self._log, "[AVISO] Planilha BPC-RMV não encontrada; gerando sem esse quadro.")

            # Processa e gera o relatório RMA
            if modo in ("rma", "todos"):
                if not planilha:
                    raise ValueError("Selecione a Planilha Operacional Anual (.xlsx ou .xlsm).")
                if not os.path.isfile(planilha):
                    raise FileNotFoundError(f"Planilha não encontrada:\n{planilha}")
                self.after(0, self._log, f"[...] Lendo planilha: {os.path.basename(planilha)}")
                dados_rma = extrair_dados_anuais(planilha)
                criar_relatorio_pdf(
                    dados_rma,
                    saida_rma,
                    dados_bpc=dados_bpc,
                    meta_responsavel=meta_responsavel,
                )
                self.after(0, self._log, f"[OK] RMA gerado: {saida_rma}")

            # Processa e gera o resumo anual de ponto
            if modo in ("ponto", "todos"):
                if not pasta_ponto:
                    raise ValueError("Selecione a pasta com os espelhos de ponto em PDF.")
                if not os.path.isdir(pasta_ponto):
                    raise FileNotFoundError(f"Pasta de ponto não encontrada:\n{pasta_ponto}")
                self.after(0, self._log, f"[...] Lendo folhas de ponto em: {pasta_ponto}")
                dados_ponto = extrair_pontos_anuais(pasta_ponto)
                gerar_pdf_ponto(
                    dados_ponto,
                    saida_ponto,
                    meta_responsavel=meta_responsavel,
                )
                self.after(0, self._log, f"[OK] Resumo de Ponto gerado: {saida_ponto}")

            # Gera o relatório integrado (cruzando RMA x Ponto + BPC-RMV opcional)
            if modo == "todos" and dados_rma and dados_ponto:
                criar_relatorio_pdf(
                    dados_rma,
                    saida_integrado,
                    dados_ponto=dados_ponto,
                    dados_bpc=dados_bpc,
                    meta_responsavel=meta_responsavel,
                )
                self.after(0, self._log, f"[OK] RMA Integrado gerado: {saida_integrado}")

            # Processa e gera o resumo anual de contracheques (Mensal, Férias e 13º)
            if modo == "contracheque":
                if not pasta_cc:
                    raise ValueError("Selecione a pasta com os contracheques em PDF.")
                if not os.path.isdir(pasta_cc):
                    raise FileNotFoundError(f"Pasta de contracheques não encontrada:\n{pasta_cc}")
                self.after(0, self._log, f"[...] Lendo contracheques em: {pasta_cc}")
                dados_cc = extrair_contracheques_anuais(pasta_cc)
                gerar_pdf_contracheque(
                    dados_cc,
                    saida_cc,
                    meta_responsavel=meta_responsavel,
                )
                self.after(0, self._log, f"[OK] Resumo de Contracheques gerado: {saida_cc}")

            self.after(0, self._mostrar_sucesso)

        except Exception as erro:
            self.after(0, self._log, f"[ERRO] {erro}")
            self.after(0, self._mostrar_erro, erro)
        finally:
            self.after(0, self._set_botoes, "normal")


if __name__ == "__main__":
    app = AppGeradorRMA()
    app.mainloop()
    