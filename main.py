"""
Módulo: main.py
Projeto: Gerador RMA Gestão — Cadastro Único & Frequência (CRAS Sul)

Descrição:
    Orquestrador de linha de comando (CLI) do sistema. Oferece menu interativo
    para informar os dados do responsável/unidade, escolher explicitamente a
    aba da planilha BPC-RMV.xls e gerar os relatórios de forma independente
    (RMA ou Ponto) ou integrada (RMA x Ponto).
    Adiciona carimbo de data/hora aos PDFs gerados para evitar sobrescrita.

Entradas:
    - dados/brutos/CADASTRO_ATUALIZACAO_2026.xlsx
    - dados/brutos/BPC-RMV.xls (opcional)
    - dados/folha_de_ponto/*.pdf

Saídas:
    - relatorios/RMA_CADASTRO_UNICO_2026_<DATA_HORA>.pdf
    - relatorios/RESUMO_PONTO_2026_<DATA_HORA>.pdf
    - relatorios/RMA_INTEGRADO_2026_<DATA_HORA>.pdf

Autor: Juliano França da Mata
Unidade: CRAS Sul — Campo Belo/MG
Licença: Todos os direitos reservados (Copyright © 2026 Juliano França da Mata)
"""

import os
import sys
from datetime import datetime
from src.processador import extrair_dados_anuais
from src.gerador_pdf import criar_relatorio_pdf
from src.ponto import extrair_pontos_anuais, gerar_pdf_ponto
from src.bpc_rmv import extrair_resumo_bpc


SETORES_UNIDADES = ["CRAS Sul", "CRAS Norte", "CRAS Leste", "CRAS Oeste", "CREAS", "SMAS"]
ABAS_BPC_VALIDAS = ["SUL", "NORTE", "LESTE", "ZONA RURAL", "GERAL"]
MAPA_SETOR_ABA_BPC = {
    "CRAS Sul": "SUL",
    "CRAS Norte": "NORTE",
    "CRAS Leste": "LESTE",
}


def _coletar_meta_responsavel() -> dict:
    """Coleta via terminal os dados do responsável e setor para personalizar os PDFs."""
    print("-" * 60)
    print("Dados do Responsável / Unidade (pressione Enter para padrão):")
    nome = input("  Nome [Juliano França da Mata]: ").strip() or "Juliano França da Mata"
    cargo = input("  Cargo [Agente Administrativo]: ").strip() or "Agente Administrativo"
    matricula = input("  Matrícula (opcional — evite CPF): ").strip()

    print(f"  Setores disponíveis: {', '.join(SETORES_UNIDADES)}")
    setor = input("  Setor / Unidade [CRAS Sul]: ").strip() or "CRAS Sul"

    return {
        "nome": nome,
        "cargo": cargo,
        "matricula": matricula,
        "setor": setor,
    }


def main():
    """
    Ponto de entrada via terminal (CLI). Exibe o menu interativo para o usuário
    escolher entre gerar apenas o RMA, apenas o Resumo de Ponto, ou ambos
    acompanhados do relatório integrado (cruzado).
    """
    # Caminhos padrão de entrada
    caminho_dados = os.path.join("dados", "brutos", "CADASTRO_ATUALIZACAO_2026.xlsx")
    caminho_bpc = os.path.join("dados", "brutos", "BPC-RMV.xls")
    pasta_ponto = os.path.join("dados", "folha_de_ponto")

    # Carimbo de data e hora para evitar sobrescrita / erro de arquivo em uso
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

    # Caminhos padrão de saída
    saida_rma = os.path.join("relatorios", f"RMA_CADASTRO_UNICO_2026_{timestamp}.pdf")
    saida_ponto = os.path.join("relatorios", f"RESUMO_PONTO_2026_{timestamp}.pdf")
    saida_integrado = os.path.join("relatorios", f"RMA_INTEGRADO_2026_{timestamp}.pdf")

    # Exibição do menu principal
    print("=" * 60)
    print(" GERADOR RMA GESTÃO — CRAS SUL (CAMPO BELO/MG)")
    print("=" * 60)
    print("Escolha o que deseja gerar:")
    print("  [1] Apenas RMA (Cadastro Único)")
    print("  [2] Apenas Folha de Ponto (Resumo Anual)")
    print("  [3] Todos (Independentes + RMA Cruzado com Ponto)")
    print("-" * 60)

    # Lê a escolha do usuário (Enter assume a opção '3' como padrão)
    opcao = input("Opção (1, 2 ou 3) [padrão: 3]: ").strip() or "3"
    if opcao not in ("1", "2", "3"):
        print("[ERRO] Opção inválida. Digite 1, 2 ou 3.")
        sys.exit(1)

    meta_responsavel = _coletar_meta_responsavel()
    print("-" * 60)

    dados_rma = None
    dados_ponto = None
    dados_bpc = None

    # 1. Leitura opcional da planilha BPC-RMV.xls com escolha explícita da aba
    if opcao in ("1", "3"):
        if os.path.isfile(caminho_bpc):
            aba_sugerida = MAPA_SETOR_ABA_BPC.get(meta_responsavel["setor"], "")
            print(f"Planilha BPC-RMV encontrada: {caminho_bpc}")
            print(f"Abas disponíveis: {', '.join(ABAS_BPC_VALIDAS)}")
            prompt_aba = (
                f"Digite a aba/CRAS (ou 'N' para pular) [{aba_sugerida}]: "
                if aba_sugerida
                else "Digite a aba/CRAS (ou Enter para pular): "
            )
            aba_escolhida = input(prompt_aba).strip().upper()

            if not aba_escolhida and aba_sugerida:
                aba_escolhida = aba_sugerida

            if aba_escolhida in ABAS_BPC_VALIDAS:
                print(f"-> Lendo BPC-RMV (aba {aba_escolhida}): {caminho_bpc}")
                dados_bpc = extrair_resumo_bpc(caminho_bpc, aba=aba_escolhida)
                print(
                    f"[OK] BPC-RMV ({aba_escolhida}) carregado: "
                    f"{dados_bpc.get('BPC_RMV_DESATUALIZADOS', 0)} desatualizados."
                )
            elif aba_escolhida in ("", "N"):
                print("[INFO] Leitura da planilha BPC-RMV ignorada.")
            else:
                print(f"[ERRO] Aba inválida: '{aba_escolhida}'. Opções: {', '.join(ABAS_BPC_VALIDAS)}.")
                sys.exit(1)
        else:
            print(f"[AVISO] Planilha BPC-RMV não encontrada ({caminho_bpc}); gerando sem esse quadro.")

    # 2. Processa e gera o relatório RMA (opções 1 ou 3)
    if opcao in ("1", "3"):
        if not os.path.exists(caminho_dados):
            print(f"[ERRO] Planilha não encontrada: {caminho_dados}")
            sys.exit(1)
        print(f"-> Lendo planilha RMA: {caminho_dados}")
        dados_rma = extrair_dados_anuais(caminho_dados)
        criar_relatorio_pdf(
            dados_rma,
            saida_rma,
            dados_bpc=dados_bpc,
            meta_responsavel=meta_responsavel,
        )
        print(f"[OK] RMA gerado: {os.path.abspath(saida_rma)}")

    # 3. Processa e gera o resumo anual de ponto (opções 2 ou 3)
    if opcao in ("2", "3"):
        if not os.path.isdir(pasta_ponto):
            print(f"[ERRO] Pasta de ponto não encontrada: {pasta_ponto}")
            sys.exit(1)
        print(f"-> Lendo folhas de ponto: {pasta_ponto}")
        dados_ponto = extrair_pontos_anuais(pasta_ponto)
        gerar_pdf_ponto(
            dados_ponto,
            saida_ponto,
            meta_responsavel=meta_responsavel,
        )
        print(f"[OK] Resumo de Ponto gerado: {os.path.abspath(saida_ponto)}")

    # 4. Gera o relatório integrado cruzando RMA × Ponto (+ BPC-RMV opcional)
    if opcao == "3" and dados_rma and dados_ponto:
        criar_relatorio_pdf(
            dados_rma,
            saida_integrado,
            dados_ponto=dados_ponto,
            dados_bpc=dados_bpc,
            meta_responsavel=meta_responsavel,
        )
        print(f"[OK] RMA Integrado (cruzado) gerado: {os.path.abspath(saida_integrado)}")

    print("=" * 60)


if __name__ == "__main__":
    main()
    