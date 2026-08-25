# Auditoria de campos customizados no SQL Server

Este script conecta em um banco SQL Server, identifica campos customizados ativos no cadastro de metadados (SX3), verifica quais desses campos estão com valores nulos ou preenchidos apenas com "lixo" textual e exporta o resultado em um arquivo Excel.

Ele é útil para auditorias de qualidade de dados, limpeza de registros e identificação de colunas que provavelmente não estão sendo utilizadas no sistema.

## O que o script faz

- Conecta ao banco SQL Server usando autenticação do Windows ou usuário/senha.
- Lê os campos customizados ativos do SX3 (ou tabela configurada em `SX3_TABLE`).
- Cria um mapa dos campos customizados encontrados nas tabelas físicas do banco.
- Analisa cada tabela, coluna por coluna, contando:
  - valores nulos;
  - strings com espaços em branco;
  - tipos de dados ignorados;
  - dados textuais considerados "lixo".
- Salva o resultado em um arquivo Excel: `data/colunas_nao_utilizadas.xlsx`.

## Requisitos

- Python 3.x
- Acesso ao SQL Server
- Driver ODBC do SQL Server instalado no ambiente
- Bibliotecas:
  - `pyodbc`
  - `openpyxl`

Instale as dependências com:

```bash
pip install pyodbc openpyxl
```

## Estrutura do script

O arquivo principal é:

- `script.py`

Ele possui uma seção de configuração no topo onde são definidos:

- servidor;
- banco;
- driver ODBC;
- credenciais;
- tabela de metadados SX3;
- definição de tabelas a analisar;
- comportamento de leitura (`NOLOCK`);
- intervalo entre tabelas.

## Configuração

No início do script, há a seção:

```python
SERVER = os.getenv("SQLSERVER_SERVER", "XXXXX")
DATABASE = os.getenv("SQLSERVER_DATABASE", "XXXXX")
ODBC_DRIVER = os.getenv("SQLSERVER_ODBC_DRIVER", "SQL Server")
USERNAME = os.getenv("SQLSERVER_USERNAME", "XXXXX")
PASSWORD = os.getenv("SQLSERVER_PASSWORD", "XXXXX")
WINDOWS_AUTH = True

TABELAS = []
SX3_TABLE = os.getenv("SQLSERVER_METADATA_TABLE", "XXXXX")
OUTPUT_FILE = Path("data") / "colunas_nao_utilizadas.xlsx"

USE_NOLOCK = True
SLEEP_BETWEEN_TABLES = 0
```

### Ajustes importantes

#### 1. Autenticação

Se o banco estiver em um ambiente Windows/Active Directory, normalmente basta manter:

```python
WINDOWS_AUTH = True
```

Se quiser usar usuário e senha:

```python
WINDOWS_AUTH = False
```

#### 2. Tabelas alvo

Se quiser analisar somente algumas tabelas, preencha a lista `TABELAS`:

```python
TABELAS = ["dbo.CLIENTE", "dbo.PRODUTO"]
```

Se deixar vazia (`[]`), o script tenta analisar todas as tabelas que tenham campos customizados relevantes.

#### 3. Tabela de metadados SX3

Configure o nome da tabela que armazena os campos customizados, por exemplo:

```python
SX3_TABLE = "SX3000"
```

ou via variável de ambiente:

```bash
SQLSERVER_METADATA_TABLE=SX3000
```

## Como executar

Na raiz do projeto, rode:

```bash
python script.py
```

O script irá:

1. conectar ao banco;
2. verificar campos customizados ativos;
3. analisar as tabelas;
4. gerar o arquivo Excel com os resultados.

## Saída gerada

Ao final da execução, o script salva o relatório em:

```text
data/colunas_nao_utilizadas.xlsx
```

O arquivo Excel contém colunas como:

- Tabela
- Campo
- Título SX3
- Tipo SX3
- Tipo SQL
- Linhas inúteis
- Linhas totais
- % do total
- Tipo
- Tamanho do lixo

## Como interpretar o relatório

Os registros podem aparecer com os tipos:

- `NULL`: coluna com valores nulos em grande parte ou totalmente vazios.
- `LIXO`: coluna com valores em branco, espaços ou dados textuais irrelevantes.

Esses campos costumam indicar que a coluna customizada:

- não está sendo populada;
- foi usada de forma inconsistência;
- pode ser eliminada sem prejuízo funcional.

## Observações importantes

- O uso de `NOLOCK` reduz bloqueios durante a leitura, mas pode apresentar leituras não totalmente consistentes em ambientes com transações ativas.
- O script considera somente campos customizados ativos no SX3 e tabelas que não são do sistema.
- O processo pode demorar conforme a quantidade de tabelas e dados.
- O arquivo Excel é gerado automaticamente na pasta `data`, que será criada caso não exista.

## Exemplos de variáveis de ambiente

No Windows PowerShell:

```powershell
$env:SQLSERVER_SERVER = "SERVIDOR\INSTANCIA"
$env:SQLSERVER_DATABASE = "NOME_BANCO"
$env:SQLSERVER_ODBC_DRIVER = "SQL Server"
$env:SQLSERVER_USERNAME = "usuario"
$env:SQLSERVER_PASSWORD = "senha"
$env:SQLSERVER_METADATA_TABLE = "SX3000"
```

Depois rode:

```powershell
python .\script.py
```

## Observação final

Este script foi pensado para auditorias de dados e limpeza operacional em sistemas baseados em SQL Server, com foco em campos customizados e indicadores de inutilização.

Se você quiser, também posso criar uma versão do README com:

- foco em execução em Windows;
- explicação técnica mais detalhada;
- seção de troubleshooting;
- ou uma versão mais profissional para publicar em repositório.
