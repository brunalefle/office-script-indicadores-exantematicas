# 🧪 Script de Cálculo de Indicadores Epidemiológicos (`INDICADORES.ts`)

## 📌 Descrição

Este script em **Office Script para Excel Online** automatiza o processamento de dados epidemiológicos relacionados a doenças exantemáticas e cobertura vacinal. Ele integra múltiplas fontes de dados e aplica filtros dinâmicos para gerar indicadores consolidados diretamente na planilha `Indicadores`.

---

## 🔧 Funcionalidades

- **Integração de dados**:
  - Leitura das planilhas `SINAN`, `GAL`, `procv` e `COBERTURA VACINAL`.
  - Preenchimento automático de datas de coleta ausentes no `SINAN` com base na planilha `GAL`.

- **Filtros dinâmicos**:
  - Filtro por **intervalo de datas** ou **ano** (configurado na planilha `Indicadores`).
  - Filtro horizontal por **CRS** (linhas `R2:AI3` da planilha `Indicadores`).

- **Cálculo de indicadores exantemáticos**:
  - Total de notificações válidas.
  - Casos investigados em até 48h.
  - Coletas realizadas em até 30 dias após início dos sintomas.
  - Casos encerrados laboratorialmente.
  - Investigações consideradas adequadas com base em 9 critérios clínicos e laboratoriais.

- **Cálculo de cobertura vacinal**:
  - Média de cobertura vacinal por município.
  - Total de municípios com cobertura ≥ 95%.
  - Resultados escritos nas células `D6` e `E6` da planilha `Indicadores`.

---

## 📊 Saídas

Os resultados são escritos diretamente na planilha `Indicadores`:

| Célula | Indicador |
|--------|-----------|
| `D4`   | Total de notificações válidas |
| `D6`   | Municípios com cobertura vacinal ≥ 95% |
| `E6`   | Total de municípios com dados de cobertura |
| `D8`   | Investigados em até 48h |
| `D10`  | Coleta em até 30 dias |
| `D16`  | Encerrados laboratorialmente |
| `D20`  | Investigações adequadas |

---

## 🧠 Requisitos Técnicos

- Excel Online com suporte a **Office Scripts**.
- Estrutura de planilhas esperada:
  - `Indicadores`: contém filtros, parâmetros e células de saída.
  - `SINAN`: base de notificações exantemáticas.
  - `GAL`: dados laboratoriais complementares.
  - `procv`: mapeamento de municípios para CRS.
  - `COBERTURA VACINAL`: dados mensais de cobertura por município.
- Cabeçalhos das planilhas devem estar corretamente nomeados conforme esperado pelo script.
- Os dados devem estar organizados com cabeçalhos na primeira linha e valores a partir da segunda.

---

## 🚀 Execução

Este script deve ser colado e executado no editor de Office Scripts do Excel Online, com todas as planilhas mencionadas presentes e corretamente nomeadas.

