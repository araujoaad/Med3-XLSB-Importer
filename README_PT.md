# Med3 → XLSB Importer (protótipo inicial)

Aplicação Windows, offline, para ler um ficheiro Med3 `.xls` e preparar a importação para um modelo `.xlsb` através do Microsoft Excel instalado.

## Estado desta versão

**Versão 0.1 — leitura e preparação de importação.**

Esta versão:
- lê o ficheiro `.xls` e identifica as 12 secções do levantamento dimensional;
- apresenta a quantidade de registos encontrados;
- permite exportar a leitura para JSON para auditoria;
- contém um motor de automação COM para Excel, com escrita célula a célula;
- exige um perfil de mapeamento validado antes de escrever no XLSB;
- nunca altera o ficheiro base: trabalha numa cópia.

**Importante:** ainda não é seguro ativar a escrita de todas as secções. O XLSB é dependente de dados introduzidos antes da linha 143 e contém lógica VBA. A posição e o comportamento das tabelas podem mudar com esses dados. O mapeamento completo tem de ser validado com vários casos reais antes de se autorizar a importação automática.

## Requisitos

- Windows 10/11
- Microsoft Excel instalado (a automação COM utiliza o Excel verdadeiro)
- Para executar a partir do código: Python 3.11 ou superior

Não é necessária Internet durante a utilização. A Internet só é necessária para descarregar o pack/dependências ou publicar o projeto no GitHub.

## Utilização (modo de análise)

1. Descompacte o pack.
2. Execute `INICIAR_WINDOWS.bat`.
3. Escolha o ficheiro Med3 `.xls`.
4. Escolha o ficheiro base `.xlsb`.
5. Carregue em **Analisar ficheiro Med3**.
6. Consulte as secções e exporte o relatório JSON.

Nesta versão, a escrita no XLSB fica bloqueada até existir um perfil completo e validado.

## Porque não escrevemos já em todas as células?

O XLSB tem macros, células protegidas e tabelas cuja estrutura depende de dados anteriores à linha 143. Copiar intervalos ou escrever em células adivinhadas pode danificar cálculos, acionar eventos VBA em ordem errada ou preencher o campo errado.

O motor futuro deverá:
1. abrir uma cópia do XLSB no Excel;
2. identificar a versão/estrutura do modelo e as linhas reais das tabelas;
3. resolver a proteção de forma autorizada;
4. introduzir cada valor individualmente;
5. aguardar o processamento do Excel entre operações;
6. verificar os valores e guardar uma nova cópia.

Não se tenta remover nem contornar palavras-passe. Se uma célula estiver protegida, será necessário que o utilizador forneça a palavra-passe ou que o próprio modelo disponibilize uma rotina autorizada de introdução.

## Estrutura do projeto

- `src/main.py` — interface gráfica.
- `src/med3_reader.py` — leitura das secções do ficheiro de origem.
- `src/excel_com.py` — automação Excel célula a célula (base técnica).
- `config/mapping.json` — perfil de mapeamento, deliberadamente desativado até validação.
- `docs/PLANO_DE_VALIDACAO.md` — o que falta validar.

## Criar o executável

Num PC Windows com Python instalado:
1. Execute `INSTALAR_E_CRIAR_EXE.bat`.
2. O executável será criado em `dist/Med3Importer.exe`.

O executável não inclui o Microsoft Excel: o Excel tem de estar instalado no computador.

## GitHub para utilizador sem conhecimentos técnicos

O caminho mais simples:
1. Criar uma conta em https://github.com
2. Criar um repositório chamado `Med3-XLSB-Importer`.
3. Carregar os ficheiros desta pasta (botão **Add file → Upload files**).
4. Para disponibilizar o programa, abrir **Releases → Create a new release** e anexar `Med3Importer.exe` ou um ZIP.

Não publique ficheiros reais de clientes nem o XLSB original num repositório público.
