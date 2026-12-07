# Pesquisa de Doadores por Estado do Brasil (Excel + VBA)

Solução desenvolvida em Microsoft Excel (`.xlsm`) para organização, consulta, segmentação e análise de registros de doadores por estado, capital e região do Brasil, aliando filtragem dinâmica (`slicers`) e rotinas automatizadas em VBA.

## 📋 Visão Geral

O projeto centraliza informações cadastrais, características físicas, tipagem sanguínea e localização geográfica dos doadores, permitindo consultas rápidas por unidade federativa ou região brasileira e automatizando tarefas recorrentes na planilha por meio de macros.

## 🗂️ Estrutura dos Dados

A base de dados da pasta de trabalho contempla os seguintes atributos principais:

| Categoria | Campos | Descrição |
| :--- | :--- | :--- |
| **Identificação** | `Nome`, `CPF`, `Data_nasc`, `Sexo` | Dados cadastrais e demográficos do doador |
| **Saúde e Biometria** | `Altura`, `Peso`, `Tipo_sanguineo` | Indicadores físicos e tipagem sanguínea |
| **Localização** | `Sigla_Estado_Doador`, `Estado_Nome_Doador`, `Capital_Nome_Doador`, `Região_Nome_Doador` | Cruzamento geográfico por UF, estado, capital e região |

## ⚙️ Recursos Técnicos Utilizados

* **Pasta de Trabalho Habilitada para Macro (`.xlsm`):** Armazenamento e execução de rotinas automatizadas em VBA (`vbaProject`).
* **Segmentação de Dados (`Slicers`):** Controles visuais interativos para filtragem dinâmica por estado, região e demais critérios.
* **Tabelas Estruturadas e Elementos Visuais:** Organização tabular dos registros com apoio de recursos gráficos para leitura rápida dos indicadores.
* **Cruzamento de Dados Geográficos:** Associação automática entre sigla do estado, nome da UF, capital e região do Brasil.

## 🚀 Como Utilizar

1. Faça o download do arquivo `.xlsm` neste repositório.
2. Abra o arquivo no **Microsoft Excel** (versão desktop).
3. Caso o Excel exiba o aviso de segurança, clique em **Habilitar Conteúdo / Macros** para ativar as rotinas VBA.
4. Utilize os botões de **Segmentação de Dados** e os filtros das tabelas para explorar os registros por estado ou região.

## ⚠️ Observação sobre Visualização no GitHub

O GitHub não executa código VBA nem renderiza planilhas `.xlsm` interativas diretamente pelo navegador. Para testar as macros e os filtros dinâmicos, é necessário baixar o arquivo e abri-lo localmente no Microsoft Excel.
