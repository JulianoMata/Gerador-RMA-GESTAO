# 📊 Gerador RMA Gestão — Cadastro Único, Frequência & Contracheques (CRAS Sul)

Aplicação desktop em Python (**CustomTkinter**) para consolidação do **Relatório Mensal de Atendimento (RMA)**, geração de **Painéis de Apoio com gráficos** (demanda por `PSF` e horários de pico), monitoramento de demandas intersetoriais (BPC-RMV, PBF, Tarifa Social, Gás do Povo, Carteira do Idoso, Pé-de-Meia, ProUni, FIES, ID Jovem, Oxigênio, INSS, entre outros), integração com espelhos de ponto eletrônico (**AtendeNet**) e auditoria financeira anual de **Contracheques** (**AtendeNet / IPM Sistemas**) no **CRAS Sul — Campo Belo/MG**.

🔒 Todo o processamento é realizado **localmente (offline)**, garantindo conformidade com a **LGPD** sem envio de dados pessoais para servidores externos.

## 📁 Estrutura do Projeto

```text
Gerador_RMA_GESTAO/
├── .venv/                                  # Ambiente virtual Python (não versionado)
├── build/                                  # Arquivos temporários de build PyInstaller (não versionado)
├── dist/                                   # Executável compilado Gerador_RMA_Gestao.exe (não versionado)
├── dados/
│   ├── brutos/                             # Planilhas operacionais anuais e BPC-RMV (não versionadas - LGPD)
│   │   ├── CADASTRO_ATUALIZACAO_2026.xlsx
│   │   └── BPC-RMV.xls
│   ├── contra_cheque/                      # PDFs de contracheques mensais, férias e 13º (não versionados - LGPD)
│   └── folha_de_ponto/                     # PDFs mensais do AtendeNet (não versionados - LGPD)
├── imagens/                                # Capturas de tela das 4 abas da interface
│   ├── aba01.png
│   ├── aba02.png
│   ├── aba03.png
│   └── aba04.png
├── relatorios/                             # PDFs gerados pelo sistema (não versionados)
├── src/
│   ├── bpc_rmv.py                          # Leitura somente-leitura da planilha BPC-RMV.xls por aba/CRAS
│   ├── contracheque.py                   # Leitura de contracheques e auditoria completa de verbas
│   ├── gerador_pdf.py                    # Geração dos PDFs do RMA (independente e integrado)
│   ├── painel.py                           # Painel de Apoio com gráficos matplotlib (PSF e horários de pico)
│   ├── ponto.py                            # Leitura de PDFs AtendeNet e cálculo de horas/extras
│   └── processador.py                      # Normalização, múltiplos BPCs e categorização + PSF/HORAS
├── .gitattributes
├── .gitignore
├── app_gui.py                              # Interface gráfica desktop (CustomTkinter, 4 abas)
├── Gerador_RMA_Gestao.spec                 # Especificação PyInstaller (não versionado)
├── Guia Prático — Gerador RMA Gestão.pptx  # Apresentação/tutorial visual de uso
├── LICENSE                                 # Apache License 2.0
├── main.py                                 # Orquestrador em linha de comando (menu interativo)
├── README.md
└── requirements.txt
```

## 🛠️ Ferramentas de Desenvolvimento

Este projeto foi desenvolvido com o apoio das seguintes ferramentas (em ordem alfabética):

| Ferramenta | Função no Projeto |
| :--- | :--- |
| [![Gemini (Google)](https://img.shields.io/badge/Gemini%20(Google)-4285F4?style=for-the-badge&logo=googlegemini&logoColor=white)](https://gemini.google.com/) | Assistente de inteligência artificial utilizado como apoio na arquitetura, revisão de código, depuração e documentação. |
| [![Git](https://img.shields.io/badge/Git-F05032?style=for-the-badge&logo=git&logoColor=white)](https://git-scm.com/) | Controle de versão e histórico de alterações do código-fonte. |
| [![GitHub](https://img.shields.io/badge/GitHub-181717?style=for-the-badge&logo=github&logoColor=white)](https://github.com/) | Hospedagem do repositório remoto e distribuição do código. |
| [![Python](https://img.shields.io/badge/Python-3776AB?style=for-the-badge&logo=python&logoColor=FFD43B)](https://www.python.org/) | Linguagem principal do sistema, com bibliotecas como [CustomTkinter](https://customtkinter.tomschimansky.com/), [pandas](https://pandas.pydata.org/), [openpyxl](https://openpyxl.readthedocs.io/), [xlrd](https://xlrd.readthedocs.io/), [pypdf](https://pypdf.readthedocs.io/), [ReportLab](https://www.reportlab.com/), [Matplotlib](https://matplotlib.org/) e [PyInstaller](https://pyinstaller.org/). |
| [![VS Code](https://img.shields.io/badge/VS%20Code-007ACC?style=for-the-badge&logo=visual-studio-code&logoColor=white)](https://code.visualstudio.com/) | Ambiente de desenvolvimento (IDE) utilizado para escrita, depuração e organização do código. |

## 🖥️ Telas do Aplicativo

### Aba 1 — RMA (Cadastro Único) & Painel de Apoio

![Aba 1 - RMA e Painel de Apoio](imagens/aba01.png)

### Aba 2 — Folha de Ponto (AtendeNet)

![Aba 2 - Folha de Ponto](imagens/aba02.png)

### Aba 3 — Integrado (RMA × Ponto)

![Aba 3 - Integrado](imagens/aba03.png)

### Aba 4 — Contracheques (AtendeNet)

![Aba 4 - Contracheques](imagens/aba04.png)

## 🚀 Como Executar (Uso Autorizado)

> **🔒 Aviso de Licença:** este software é proprietário (**Todos os Direitos Reservados**). Os comandos abaixo destinam-se exclusivamente ao autor e a usos institucionais previamente autorizados. É proibida a execução, cópia, redistribuição ou compilação por terceiros sem autorização por escrito.

```powershell
# 1. Ativar o ambiente virtual
.\.venv\Scripts\Activate.ps1

# 2. Instalar dependências
pip install -r requirements.txt

# 3. Executar a interface gráfica desktop (recomendado)
python app_gui.py
```

### Interface Gráfica (`app_gui.py`)

* **Dados do Responsável:** preencha Nome, Cargo, Matrícula (opcional) e Setor/Unidade no topo para personalizar o cabeçalho de todos os PDFs gerados.
* **Tema adaptativo e utilitários:** alternância entre modo **Escuro** e **Claro**, guia rápido (**Como Usar**) e informações do sistema (**Sobre**) no cabeçalho.
* **Aba 1 — RMA (Cadastro Único):**
  * **Gerar Relatório RMA:** gera `RMA_CADASTRO_UNICO_2026_<DATA_HORA>.pdf` a partir da planilha `.xlsx`/`.xlsm` (com leitura opcional da planilha `BPC-RMV.xls` selecionando explicitamente a aba/unidade: `SUL`, `NORTE`, `LESTE`, `ZONA RURAL` ou `GERAL`).
  * **Gerar Painel de Apoio (Gráficos):** gera `PAINEL_APOIO_2026_<DATA_HORA>.pdf` com gráficos analíticos em alta resolução (`matplotlib`) de atendimentos por **PSF** (com normalização automática de nomes similares) e **horários de pico** (`HORAS`).
* **Aba 2 — Folha de Ponto (AtendeNet):** gera `RESUMO_PONTO_2026_<DATA_HORA>.pdf` com dias trabalhados, horas totais e horas extras.
* **Aba 3 — Integrado (RMA × Ponto):** gera os dois relatórios independentes mais o `RMA_INTEGRADO_2026_<DATA_HORA>.pdf` com **média de atendimentos por dia trabalhado**.
* **Aba 4 — Contracheques (AtendeNet):** gera `RESUMO_CONTRACHEQUE_2026_<DATA_HORA>.pdf` consolidando **Folha Mensal**, **Abono Estudantil**, **Horas Extras**, **Férias / 1/3**, **Outros Proventos** (Bônus, Diferenças), **13º Salário** e uma seção completa de **auditoria verba a verba** sem omissões.

### 📦 Compilação para Executável (`.exe`) — Somente Uso Autorizado

Com o `.venv` ativado:

```powershell
python -m PyInstaller --noconfirm --onefile --windowed --name "Gerador_RMA_Gestao" --collect-all customtkinter --hidden-import xlrd --hidden-import openpyxl --hidden-import pypdf --hidden-import reportlab --hidden-import matplotlib app_gui.py
```

O executável será gerado em `dist\Gerador_RMA_Gestao.exe`.

> **Execução via terminal (opcional):** você também pode rodar `python main.py` para o menu interativo, `python -m src.ponto` para testar o módulo de ponto, `python -m src.contracheque` para contracheques ou `python -m src.painel` para gerar o Painel de Apoio diretamente.

## 📋 Estrutura da Planilha de Entrada

A planilha anual (`dados/brutos/CADASTRO_ATUALIZACAO_2026.xlsx`) utiliza uma aba para cada mês (`JANEIRO` a `DEZEMBRO`) e é compatível com a **Suíte GESUAS**:

| Coluna | Descrição | Uso no Sistema |
| :--- | :--- | :--- |
| **`ID`** | Sequencial numérico mensal | Controle interno / auditoria |
| **`NOME`** | Nome completo do Responsável Familiar (RF) | Compatibilidade GESUAS |
| **`CPF`** | CPF do usuário (com ou sem máscara) | Chave principal GESUAS |
| **`COD FAMILIAR`** | Código familiar no Cadastro Único | Compatibilidade GESUAS |
| **`PSF`** | Unidade de Saúde de referência | Painel de Apoio (gráfico e tabela por território) |
| **`SERVICO`** | `INCLUSAO`, `ATUALIZACAO`, `CONSULTA`, `EXCLUSAO` | Classificação principal do RMA |
| **`DATA`** | Data do atendimento (`DD/MM/AAAA`) | Controle temporal |
| **`HORAS`** | Horário do atendimento | Painel de Apoio (gráfico de horários de pico) |
| **`GESUAS`** | Status de lançamento na Suíte GESUAS | Auditoria operacional |
| **`OBS`** | Modalidade, perfil e detalhes (`IN LOCO`, `UNIPESSOAL`, `SIBEC`, etc.) | Motor do RMA |
| **`INTENCAO`** | Programa/benefício (`PBF`, `BPC IDOSO`, `BPC DEFICIENTE`, `GAS DO POVO`, `TAR SOCIAL`, `PROUNI`, `FIES`, `IDJOVEM`, etc.) | Motor do RMA |
| **`CONTATO`** | Celular / Telefone / WhatsApp | Busca ativa (não afeta o RMA) |
| **`UNIAO`** | Concatenação de `OBS` + `INTENCAO` | Apoio visual na planilha |

### ⚙️ Regras de Classificação do Motor (`src/processador.py`)

* **In Loco (Domiciliar):** registros cuja coluna `OBS` contenha `DOMICILIAR`, `IN LOCO` ou `VISITA`.
* **Na Unidade (CRAS):** todos os demais registros (incluindo `UNIPESSOAL CRAS`).
* **Família unipessoal (`OBS`):** `UNIPESSOAL CRAS` ou `UNIPESSOAL ENTREVISTA DOMICILIAR`.
* **Múltiplos BPCs por família (`_contar_bpc_linha`):** contabiliza corretamente 2, 3 ou mais benefícios na mesma casa em formatos como `"2 BPC"`, `"3X BPC"`, `"2 BPC IDOSO"`, `"BPC IDOSO / BPC DEFICIENTE"` e `"2 BPC IDOSO / 1 BPC DEFICIENTE"`.
* **Tipos de consulta (`OBS` / `INTENCAO`):** `SIBEC`, `IMPRESSAO` / `COMPROVANTE` / `FOLHA RESUMO`, `CADASTRO UNICO`, `GOV.BR` / `APP`.
* **Tolerância cruzada:** a busca por benefícios e programas (`BPC`, `PBF`, `GOV.BR`, `GAS DO POVO`, `IDJOVEM`, `PROUNI`, `FIES`, `OXIGENIO`, `INSS`, `CONCURSO`, `SEG DEFESO`, etc.) verifica tanto `INTENCAO` quanto `OBS`.
* **Normalização de PSF (`extrair_painel_apoio`):** unifica variações de digitação conhecidas (ex.: `VILA ESOLASTICA` → `VILA ESCOLASTICA`, `VILA ETINA` → `VILA ETNA`, `VILA SAO FRANCISCO` → `SAO FRANCISCO`, `RURAL` → `ZONA RURAL`) sem alterar a planilha original.
* **Compatibilidade com novas colunas:** o código lê as colunas pelo **nome**, e não pela posição, garantindo estabilidade mesmo com adições ao final da tabela.

## 📈 Painel de Apoio (`src/painel.py`)

* **Gráficos em memória (`matplotlib` / backend `Agg`):** gera as imagens via `io.BytesIO`, sem criar arquivos `.png` temporários em disco.
* **Demanda por Unidade de Saúde (PSF):** gráfico de barras horizontais (Top 15) com quantidade e percentual do total, seguido de tabela completa com todos os PSFs registrados.
* **Horários de Pico (`HORAS`):** gráfico de barras verticais por faixa horária destacando automaticamente o horário de maior fluxo.

## 🕒 Regras da Folha de Ponto (`src/ponto.py`)

* **Batida única (esquecimento de entrada ou saída):** considera a jornada padrão (**06:00h** de segunda a quinta-feira; **05:00h** na sexta-feira).
* **Duas batidas reais:** calcula o tempo efetivo entre entrada e saída, incluindo chegadas antecipadas.
* **Horas Extras:** todo tempo excedente à jornada padrão é contabilizado como hora extra.
* **Folgas, feriados e dispensas sem batida:** não são contabilizados.

## 💰 Regras de Contracheques (`src/contracheque.py`)

* **Formato suportado:** recibos em PDF do sistema **Atende.Net / IPM Sistemas** (Prefeitura Municipal de Campo Belo/MG).
* **Classificação na tabela consolidada (Página 1):**
  * **Abono Estudantil:** código `367` (`ABONO FAMILIA-ESTUDANTE`).
  * **Horas Extras:** códigos `126`, `1037` e `1109` (`MEDIAS 1/3 HORAS EXTRAS 1/3`).
  * **Férias / 1/3:** código `144` (`1/3 DE FERIAS NO MES`).
  * **Outros (Bônus/Dif.):** demais proventos que não sejam o vencimento base (`100`).
  * **Recibos separados:** `13º Salário / Adiantamento` e recibos avulsos de férias exibidos em quadro próprio.
* **Auditoria completa (Página 2+):** discrimina **todas as verbas** de cada mês/recibo (código, descrição, referência, natureza, provento e desconto), com repetição automática do cabeçalho em quebras de página.

## 🔒 Privacidade e LGPD

* Nenhum dado pessoal (nomes, CPFs, telefones, espelhos de ponto ou holerites) é versionado no GitHub.
* O `.gitignore` bloqueia `dados/brutos/`, `dados/folha_de_ponto/`, `dados/contra_cheque/`, `relatorios/`, `build/`, `dist/`, `*.spec`, `*.xls`, `*.xlsx`, `*.xlsm`, `*.csv` e `*.pdf`.
* O processamento ocorre integralmente na máquina local do usuário, sem envio de dados para a nuvem.

## 🗺️ Roadmap

* [x] **Interface Desktop Local (`app_gui.py`):** aplicação CustomTkinter offline com alternância Claro/Escuro e janela **Sobre**.
* [x] **Módulo Servidor (Offline):** leitura de espelhos de ponto do AtendeNet.
* [x] **Consolidação de Holerites (`src/contracheque.py`):** leitura local de contracheques mensais, férias e 13º com auditoria completa de verbas.
* [x] **Painéis de Apoio (`src/painel.py`):** gráficos e tabelas de demanda por `PSF` (com normalização de nomes) e análise de horários de pico (`HORAS`).
* [x] **Múltiplos BPCs (`src/processador.py`):** suporte à contagem de 2, 3 ou mais benefícios BPC na mesma família.

## 👤 Autor

**Juliano França da Mata**  
Agente Administrativo — CRAS Sul | Secretaria Municipal de Assistência Social (SMAS)  
Prefeitura Municipal de Campo Belo / MG

**🎓 Formação Acadêmica e Técnica:**

* Bacharelado em Ciência de Dados e Inteligência Artificial — **UniDomBosco** (2023–2026)
* Tecnólogo em Gestão de Tecnologia da Informação — **UniCesumar** (2020–ago/2022)
* Formação em Análise de Dados — **Resília Educação** (nov/2021–abr/2022)
* Técnico em Informática / Sistemas de Informação — **NET** (2003–2004)

**🔗 Contato:**

[![Contato](https://img.shields.io/badge/Contato-jfmatta%40gmail.com-D14836?style=flat&logo=gmail&logoColor=white)](mailto:jfmatta@gmail.com)
[![GitHub](https://img.shields.io/badge/GitHub-JulianoMata-181717?style=flat&logo=github&logoColor=white)](https://github.com/JulianoMata)
[![LinkedIn](https://img.shields.io/badge/LinkedIn-julianomata-0A66C2?style=flat&logo=linkedin&logoColor=white)](https://www.linkedin.com/in/julianomata/)

## 📄 Licença

**Copyright © 2026 Juliano França da Mata. Todos os direitos reservados.**

Este projeto é um **software proprietário** e seu código-fonte é de propriedade exclusiva do autor. A visualização deste repositório no GitHub é permitida exclusivamente para fins de portfólio e avaliação técnica. É proibida a cópia, modificação, distribuição ou uso comercial sem autorização prévia e por escrito. Consulte o arquivo [LICENSE](LICENSE) para mais detalhes.
