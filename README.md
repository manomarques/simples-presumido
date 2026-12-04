# Simples / Presumido

Aplicativo web em Google Apps Script sobre uma planilha de controle fiscal/contábil.

- **Tela Geral:** lista as empresas (uma aba por empresa), com código, nome, CNPJ e situação de PGDAS e Sintegra do mês selecionado; filtro "Não concluídos" e contadores.
- **Tela Empresa:** tabela mês a mês (jan–dez) com NF-e entradas/saídas, NFC-e, CTE/Recibo, alíquotas, NFS-e tomador/prestador, Simples Nacional calculado, REINF, PGDAS e Sintegra; formulário de lançamento mensal com salvamento automático e cálculo do Simples em tempo real; observações editáveis.
- **Nova empresa:** copia a aba `MODELO`, preenche nome/código/CNPJ e oculta as colunas dos tipos de nota que a empresa não emite.

## Arquivos

- `codigo.gs` — backend (Apps Script): `doGet`, `getGeral`, `getEmpresa`, `salvarMes`, `salvarObs`, `criarEmpresa`, abas auxiliares `NFCe` e `Obs`.
- `index.html` — frontend (HTML/CSS/JS).

## Como usar no Apps Script

1. Abra a planilha certa e vá em **Extensões > Apps Script**.
2. Cole o conteúdo de `codigo.gs` no arquivo `Código.gs`.
3. Crie um arquivo HTML chamado `index` (minúsculo — o `doGet` busca `createHtmlOutputFromFile('index')`) e cole o conteúdo de `index.html`.
4. Teste: abrir o app, ver a lista de empresas, abrir uma empresa, lançar um valor e criar uma empresa-teste a partir do `MODELO`.

## Pressupostos de layout da planilha

Nome em A1, código em A3, CNPJ em A17, janeiro na linha 5, cabeçalhos nas linhas 3–4, abas `MODELO`, `NFCe` e `Obs`, e detecção de colunas por cabeçalho.

## Histórico

Versão inicial feita com o Claude; revisada e corrigida pelo Muse em 2026-12-04 — as aspas tipográficas curvas (`‘ ’ “ ”`) que quebravam o JavaScript foram trocadas por aspas retas, e corrigido o salvamento automático quando a empresa não exige PGDAS nem Sintegra.
