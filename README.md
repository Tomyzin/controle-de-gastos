# Gestao de Gastos Empresariais

Projeto web simples para automatizar o controle de receitas e despesas de uma empresa, com login e banco de dados SQLite.

## Objetivo

Muitas empresas ainda somam gastos manualmente em papel ou planilhas soltas. Este sistema centraliza os lancamentos financeiros, calcula totais automaticamente e ajuda a entender onde a empresa esta gastando mais.

## Funcionalidades

- Cadastro de receitas e despesas
- Categorias como salarios, impostos, fornecedores, marketing e operacional
- Departamentos como administrativo, financeiro, comercial, operacoes e tecnologia
- Resumo mensal com receitas, despesas, saldo e maior categoria de gasto
- Grafico simples de despesas por categoria
- Grafico de despesas por departamento
- Filtro por mes, tipo e departamento
- Exclusao de lancamentos
- Exportacao dos dados para CSV
- Relatorio mensal para salvar em PDF
- Cadastro de empresa e usuario
- Login com sessao por cookie
- Dados salvos no banco SQLite

## Como executar

Rode o servidor Python:

```bash
python server.py
```

Depois acesse:

```text
http://127.0.0.1:8000
```

Na primeira vez, clique em **Criar conta** para cadastrar a empresa e o usuario administrador.

O banco sera criado automaticamente no arquivo `gestao_gastos.db`.

## Como gerar PDF

Entre no sistema, escolha o mes e o tipo de lancamento nos filtros e clique em **Relatorio PDF**.

Uma nova pagina sera aberta com o relatorio. Clique em **Salvar como PDF** e, na janela de impressao do navegador, selecione a opcao de salvar em PDF.

## Proximos passos

- Permitir mais usuarios por empresa
- Permitir importacao de notas fiscais ou planilhas
- Adicionar metas de gasto por categoria

## Arquivos principais:

- index.html: tela principal do sistema
- style.css: estilos da interface
- script.js: regras de login, cadastro, filtros, calculos e exportacao
- server.py: servidor, APIs, autenticacao e banco de dados
- README.md: explicacao completa do projeto
