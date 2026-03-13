# 📊 SEFAZ — Dashboard: Quadro de Pessoal por Setor

Dashboard interativo de visualização do efetivo de servidores da **Secretaria de Estado da Fazenda (SEFAZ)**, com dados organizados por Subsecretaria, Superintendência e Gerência.

---

## 🚀 Como usar

Basta abrir o arquivo **`quadro_pessoal_sefaz.html`** diretamente no navegador.
Nenhuma instalação, servidor ou dependência externa necessária — tudo roda localmente, em um único arquivo.

> Os arquivos `logo_sefaz_novo_selo.png` e `quadro_pessoal_sefaz.html` devem estar na **mesma pasta**.

---

## 🗂️ Estrutura dos Dados

| Nível | Campo | Exemplo |
|---|---|---|
| 1 | Subsecretaria / Gabinete | SRE — Subsecretaria da Receita Estadual |
| 2 | Superintendência / Assessoria | SUREM – Superintendência da Receita Municipal |
| 3 | Gerência / CEAC | GEFIS – Gerência Fiscal |

**Total mapeado:** 668 servidores · 5 Subsecretarias · 33 Superintendências

---

## ✨ Funcionalidades

### 📊 Visualizações
| # | Funcionalidade | Descrição |
|---|---|---|
| 01 | **Treemap Hierárquico** | Mapa de áreas proporcional ao efetivo, clicável por setor |
| 02 | **Barras Empilhadas** | Composição de pessoal por Subsecretaria e Superintendência |
| 03 | **Ranking Dinâmico Animado** | Classificação das Superintendências com ordenação por efetivo, nome ou setor |
| 04 | **Funil Hierárquico** | Visualização estrutural dos 3 níveis organizacionais |
| 05 | **Mapa de Calor** | Intensidade de concentração de efetivo por célula/superintendência |
| 06 | **Gráfico de Rosca (Doughnut)** | Distribuição percentual por Subsecretaria com drill-down |
| 07 | **Gráfico de Barras Horizontal** | Top superintendências por efetivo com filtro por subsecretaria |
| 08 | **KPIs / Cards Executivos** | Totais e percentuais por subsecretaria com animação de contador |

### 🖥️ UX / Interface
| # | Funcionalidade | Descrição |
|---|---|---|
| 09 | **Drill-down com Breadcrumb** | Clique no gráfico de pizza para filtrar toda a página por subsecretaria |
| 10 | **Cards Expansíveis** | KPI cards com gaveta que exibe mini-bars de cada superintendência |
| 11 | **Tooltips Ricos** | Hover na tabela exibe painel flutuante com dados completos e gerências |
| 12 | **Animação de Transição** | Linhas entram e saem com animação suave ao filtrar a tabela |

### 📈 Filtros nos Gráficos
| Filtro | Descrição |
|---|---|
| 🏢 Subsecretaria / Gabinete | Filtra gráfico de barras e tabela por subsecretaria |
| 🏛 Superintendência / Assessoria | Filtra tabela pela superintendência selecionada |
| 📂 Gerência / CEAC | Seleciona gerências específicas dentro de uma superintendência |
| 📊 Painel de Percentual | Mostra automaticamente o `%` e quantidade de servidores da seleção |

### 📄 Exportação
| # | Funcionalidade | Descrição |
|---|---|---|
| 13 | **Exportar CSV** | Planilha CSV com BOM UTF-8, compatível com Excel |
| 13 | **Exportar Excel (.xlsx)** | Arquivo Excel com duas abas: Resumo e Detalhamento |
| 14 | **PDF por Setor** | Gera PDF com uma página por Subsecretaria selecionada |
| 15 | **Modo Impressão A4** | Layout otimizado para impressão via `Ctrl+P` |
| 16 | **Compartilhar via Link** | Serializa filtros ativos na URL (`#s=SRE&q=texto`) para compartilhamento |
| — | **PDF Completo** | Exporta toda a página como PDF multipágina com cabeçalho e rodapé |

### ⚡ Funcionalidades Avançadas
| # | Funcionalidade | Descrição |
|---|---|---|
| 17 | **Upload de Nova Planilha** | Carrega `.xlsx` e reconstrói todos os gráficos automaticamente |
| 18 | **Histórico de Versões** | Salva até 10 versões no `localStorage`; permite comparar e restaurar |
| 19 | **Mapa de Calor por Gerência** | Células coloridas por intensidade de efetivo com legenda de gradiente |
| 20 | **Busca com Destaque** | Marca o texto encontrado na tabela com `<mark>` amarelo em tempo real |

### 🔍 Pesquisa e Filtros da Tabela
- Campo de busca livre por Subsecretaria, Superintendência ou Gerência
- Dropdown de filtragem por Subsecretaria
- Linhas com barra de progresso e percentual do total
- Estado de "sem resultados" com animação

---

## 🛠️ Tecnologias Utilizadas

| Biblioteca | Versão | Uso |
|---|---|---|
| [Chart.js](https://www.chartjs.org/) | 4.4.0 | Gráficos (pizza, barras, empilhado) |
| [html2canvas](https://html2canvas.hertzen.com/) | 1.4.1 | Captura de tela para PDF |
| [jsPDF](https://github.com/parallax/jsPDF) | 2.5.1 | Geração de arquivos PDF |
| [SheetJS (xlsx)](https://sheetjs.com/) | 0.18.5 | Leitura/escrita de planilhas Excel |

> Todas as dependências são carregadas via CDN — sem `npm install`, sem build.

---

## 📁 Arquivos

```
📂 SEFAZ_dados/
├── quadro_pessoal_sefaz.html     # Dashboard completo (arquivo único)
├── logo_sefaz_novo_selo.png      # Logo oficial da SEFAZ
├── dados.xlsx                    # Planilha de origem dos dados
└── README.md
```

---

## 🎨 Identidade Visual

Desenvolvido seguindo as cores institucionais da SEFAZ:

- **Azul marinho:** `#0C266A`
- **Azul:** `#1B4FC4`
- **Dourado:** `#F5A623`
- Tipografia: Segoe UI (Windows nativa)

---

*Dashboard desenvolvido para visualização interna do efetivo de servidores da SEFAZ.*
