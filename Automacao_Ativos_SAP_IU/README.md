# Automação Patrimonial SAP via Excel VBA

## Visão Geral

Este projeto consiste em uma solução de automação desenvolvida em VBA para Microsoft Excel com foco em operações patrimoniais no SAP GUI.

A aplicação foi criada inicialmente para automatizar tarefas operacionais recorrentes relacionadas a cadastro, alteração e manutenção de ativos patrimoniais, reduzindo atividades manuais repetitivas e aumentando produtividade, padronização e confiabilidade dos dados processados.

Embora tenha surgido como uma ferramenta de uso pessoal/produtivo, o projeto evoluiu para uma solução relativamente completa de automação corporativa baseada em Excel + SAP GUI Scripting.

---

# Principais Funcionalidades

- Automação de transações SAP
- Criação automatizada de ativos patrimoniais
- Alteração massiva de registros
- Processamento em lote
- Automação operacional da interface SAP sem dependência de SAP GUI Scripting
- Tratamento e normalização textual
- Geração automática de códigos patrimoniais
- Regras de negócio patrimoniais
- Compatibilidade com múltiplas resoluções
- Manipulação automática de anexos/documentos
- Funções auxiliares para produtividade operacional
- Compatibilidade com Office 32/64 bits

---

# Transações SAP Automatizadas

A automação foi desenvolvida principalmente para operações do módulo de Ativos Imobilizados (AA) do SAP IU, contemplando especialmente as seguintes transações:

| Transação | Descrição |
|---|---|
| `AS01` | Criação de ativos imobilizados |
| `AS02` | Modificação/alteração de ativos |
| Serviços de anexação | Inclusão automatizada de documentos, arquivos e fotografias vinculadas aos ativos |

As rotinas realizam preenchimento automatizado de campos, tratamento de dados, execução em lote e integração operacional entre Excel e SAP GUI.

O sistema também contempla automações auxiliares relacionadas a:

- navegação SAP;
- controle de sessões;
- tratamento textual;
- geração de códigos patrimoniais;
- padronização de informações;
- processamento massivo de registros.

---

# Tecnologias Utilizadas

## Plataforma

- Microsoft Excel VBA
- SAP GUI Scripting
- Windows API
- Microsoft Office

## Linguagem

- VBA (Visual Basic for Applications)

---

# Estrutura Geral do Projeto

## Principais Módulos

| Módulo | Responsabilidade |
|---|---|
| `Automacao.bas` | Núcleo principal da automação SAP |
| `Preencher_Campos.bas` | Manipulação de dados da planilha |
| `Parametros_SAP_IU.bas` | Regras de negócio patrimoniais |
| `Utilitarios.bas` | Funções auxiliares |
| `Clipboard.bas` | Manipulação da área de transferência |
| `AbrirTelaLogonSAP.bas` | Inicialização de sessões SAP |
| `E_Mail.bas` | Rotinas de envio de e-mail |
| `HashCode.bas` | Funções de hash/base64 |
| `Resolucao_*.bas` | Ajustes para diferentes resoluções |

---

# Arquitetura

A solução utiliza o Excel como:

- Interface operacional
- Controle de execução
- Estrutura temporária de dados
- Motor de processamento em lote
- Interface de parametrização

O SAP é automatizado através da interação direta com a interface gráfica do usuário, simulando operações manuais via teclado, foco de janela, clipboard e rotinas auxiliares baseadas em WinAPI.

A solução não depende de SAP GUI Scripting habilitado no ambiente.

---

# Compatibilidade

## Office

- Office 2010+
- Compatível com VBA6/VBA7
- Compatível com 32 bits e 64 bits

## SAP

- SAP GUI for Windows com scripting habilitado

---

# Objetivos do Projeto

O projeto foi desenvolvido com foco em:

- redução de esforço operacional;
- automação de tarefas repetitivas;
- aumento de produtividade;
- padronização de cadastros;
- redução de erros humanos;
- processamento em massa;
- apoio às rotinas patrimoniais.

---

# Características Técnicas

## Destaques

- Modularização do código
- Reaproveitamento de funções utilitárias
- Compatibilidade com diferentes ambientes Office
- Separação entre regras de negócio e automação
- Tratamento textual e padronização de dados
- Adaptação a múltiplas resoluções
- Automação orientada a produtividade operacional

---

# Observações

Este projeto foi desenvolvido originalmente para uso operacional interno e automação pessoal de tarefas recorrentes.

Com o tempo, novas funcionalidades, validações e regras de negócio foram incorporadas progressivamente conforme necessidades operacionais reais.

---

# Aviso

Este projeto depende fortemente de:

- Layout do SAP GUI
- Resolução de tela
- Configurações locais do ambiente
- Permissões de scripting SAP

Alterações nesses elementos podem exigir ajustes nas rotinas de automação.

---

# Autor

Desenvolvido por Hebervaldo Paula Carvalhedo.
