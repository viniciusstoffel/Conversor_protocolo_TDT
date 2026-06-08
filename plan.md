# Projeto: Conversor Bidirecional de TDTs IEC104 ↔ DNP3

## Objetivo

Desenvolver uma aplicação desktop em Python capaz de converter automaticamente planilhas TDT (Telecontrol Data Table) entre os protocolos IEC 60870-5-104 (IEC104) e DNP3.

A aplicação deverá ser capaz de analisar a estrutura de ambas as planilhas de referência e converter os dados entre os dois formatos sem depender de templates pré-carregados.

O sistema deve suportar:

* IEC104 → DNP3
* DNP3 → IEC104

mantendo o máximo possível das informações existentes.

---

# Tecnologias

## Linguagem

Python 3.12+

## Interface Gráfica

PySide6

## Manipulação de Excel

openpyxl

## Logs

logging

## Arquivos de Configuração

JSON

---

# Interface Gráfica

A interface deve ser simples.

Campos:

* Tipo de conversão

  * Converter para IEC104
  * Converter para DNP3

* Arquivo de entrada

  * Selecionar arquivo XLSX

* Local de saída

  * Selecionar onde salvar

* Botão Converter

* Área de status

Exemplo:

Conversor IEC104 ↔ DNP3

( ) Converter para IEC104
( ) Converter para DNP3

Arquivo origem:
[_________________] [Selecionar]

Arquivo destino:
[_________________] [Salvar Como]

[ Converter ]

Status:
Pronto

---

# Estrutura das Planilhas

As planilhas possuem diversas sheets.

As mais importantes são:

## IEC104

* IEC104_RTUs
* IEC104_DiscreteSignals
* IEC104_AnalogSignals
* IEC104_DiscreteAnalog

## DNP3

* DNP3_RTUs
* DNP3_DiscreteSignals
* DNP3_AnalogSignals
* DNP3_DiscreteAnalog

Outras sheets podem existir e devem ser preservadas.

---

# Regras Importantes

## Cabeçalhos

Os cabeçalhos NÃO estão necessariamente na primeira linha.

O sistema deve localizar os cabeçalhos pelo nome da coluna.

A posição física dos cabeçalhos pode variar.

Pode haver múltiplos blocos de tabelas dentro da mesma sheet.

O sistema não deve depender de índices fixos de linha.

---

# Mapeamento

O mapeamento NÃO deve ficar codificado no código.

Criar arquivos JSON para cada conversão.

Exemplo:

mapping/
├── iec104_to_dnp3.json
└── dnp3_to_iec104.json

Exemplo de estrutura:

{
"Signal Name": "Point Name",
"Description": "Comment",
"Address": "Index"
}

Isso permitirá manutenção futura sem alterar o código.

---

# Engine de Conversão

Criar uma engine genérica que:

1. Detecta a sheet.
2. Localiza o cabeçalho.
3. Identifica as colunas.
4. Carrega o JSON correspondente.
5. Reorganiza os dados.
6. Escreve o resultado.

A engine deve funcionar para:

* RTUs
* Discrete Signals
* Analog Signals
* Discrete Analog

---

# Conversão de Campos Especiais

Existem campos que possuem significado diferente entre os protocolos.

## Input Data Type

Os tipos disponíveis em IEC104 e DNP3 são diferentes.

Durante a conversão:

* Não tentar traduzir automaticamente.
* Deixar em branco.
* Registrar no log.

---

## Input Coordinates

Durante a conversão:

* Limpar valor.
* Registrar no log.

---

## Output Coordinates

Durante a conversão:

* Limpar valor.
* Registrar no log.

---

## Custom IDs

Durante a conversão:

* Limpar valor.
* Registrar no log.

---

# Preservação de Formatação

O arquivo gerado deve preservar:

* Cores
* Bordas
* Fontes
* Mesclagens
* Fórmulas
* Comentários
* Validações de dados
* Largura das colunas
* Altura das linhas
* Formatação condicional

A conversão deve alterar apenas os dados necessários.

Todo o restante deve ser preservado.

---

# Preservação de Metadados

Preservar:

* Fórmulas
* Comentários
* Hidden sheets
* Named ranges
* Data validations

Sempre que possível.

---

# Estrutura do Projeto

src/

├── gui/
│   ├── main_window.py
│
├── converters/
│   ├── converter_engine.py
│   ├── iec104_converter.py
│   ├── dnp3_converter.py
│
├── mappings/
│   ├── iec104_to_dnp3.json
│   ├── dnp3_to_iec104.json
│
├── excel/
│   ├── workbook_reader.py
│   ├── workbook_writer.py
│
├── logs/
│
├── config/
│
├── main.py

---

# Sistema de Logs

Criar logs automáticos.

Exemplo:

logs/
├── conversion_2026_06_08_15_30.log

Exemplo de conteúdo:

Conversão iniciada

Origem:
IEC104

Destino:
DNP3

Sheets processadas:

* RTUs
* Discrete Signals
* Analog Signals
* Discrete Analog

Campos zerados:

* Input Coordinates
* Output Coordinates
* Custom IDs
* Input Data Type

Avisos:
Linha 42:
Campo "Input Data Type" não possui equivalente.

Linha 87:
Campo "Custom ID" removido.

Conversão concluída.

---

# Tratamento de Erros

Implementar tratamento para:

* Arquivo inexistente
* XLSX inválido
* Sheet ausente
* Cabeçalho não encontrado
* Coluna obrigatória ausente
* Arquivo bloqueado por outro programa

Mostrar erro amigável ao usuário.

Registrar detalhes no log.

---

# Objetivo Final

O resultado deve ser uma aplicação desktop profissional capaz de:

* Ler uma TDT IEC104.
* Gerar uma TDT DNP3 equivalente.

e também:

* Ler uma TDT DNP3.
* Gerar uma TDT IEC104 equivalente.

mantendo a estrutura visual da planilha original, preservando metadados e registrando todas as alterações realizadas durante a conversão.
