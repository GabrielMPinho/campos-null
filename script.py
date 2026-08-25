import os
import time
from collections import defaultdict
from pathlib import Path

import openpyxl
import pyodbc
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ============================================================
# CONFIGURACAO - EDITE AQUI
# ============================================================
SERVER = os.getenv("SQLSERVER_SERVER", "XXXXX")
DATABASE = os.getenv("SQLSERVER_DATABASE", "XXXXX")
ODBC_DRIVER = os.getenv("SQLSERVER_ODBC_DRIVER", "SQL Server")
USERNAME = os.getenv("SQLSERVER_USERNAME", "XXXXX")
PASSWORD = os.getenv("SQLSERVER_PASSWORD", "XXXXX")
WINDOWS_AUTH = True

# Deixe vazio para analisar todas as tabelas que tenham campos customizados.
# Exemplo: ["XXXXX"]
TABELAS = []

SX3_TABLE = os.getenv("SQLSERVER_METADATA_TABLE", "XXXXX")
OUTPUT_FILE = Path("data") / "colunas_nao_utilizadas.xlsx"

# Reduz bloqueios durante a auditoria. As contagens podem variar se houver
# transacoes em andamento no momento da leitura.
USE_NOLOCK = True
SLEEP_BETWEEN_TABLES = 0
# ============================================================

TIPOS_NUMERICOS = (
    "int",
    "bigint",
    "smallint",
    "tinyint",
    "bit",
    "float",
    "real",
    "decimal",
    "numeric",
    "money",
    "smallmoney",
    "datetime",
    "datetime2",
    "date",
    "time",
    "smalldatetime",
    "datetimeoffset",
    "uniqueidentifier",
)

TIPOS_TEXTO = ("char", "nchar", "varchar", "nvarchar")
TIPOS_IGNORAR = ("image", "text", "ntext")


def quote_sql_identifier(value):
    return f"[{str(value).replace(']', ']]')}]"


def quote_table(schema, table):
    return f"{quote_sql_identifier(schema)}.{quote_sql_identifier(table)}"


def quote_configured_table(table_name):
    parts = table_name.split(".", 1)
    if len(parts) == 2:
        return quote_table(parts[0], parts[1])
    return quote_sql_identifier(table_name)


def get_connection():
    if WINDOWS_AUTH:
        conn_str = (
            f"DRIVER={{{ODBC_DRIVER}}};"
            f"SERVER={SERVER};DATABASE={DATABASE};Trusted_Connection=yes;"
        )
    else:
        conn_str = (
            f"DRIVER={{{ODBC_DRIVER}}};"
            f"SERVER={SERVER};DATABASE={DATABASE};"
            f"UID={USERNAME};PWD={PASSWORD};"
        )
    return pyodbc.connect(conn_str)


def get_requested_tables():
    requested = set()
    for tabela_full in TABELAS:
        parts = tabela_full.split(".", 1)
        schema = parts[0] if len(parts) == 2 else "dbo"
        table = parts[1] if len(parts) == 2 else parts[0]
        requested.add((schema.lower(), table.lower()))
    return requested


def get_custom_field_count(cursor):
    sx3_table = quote_configured_table(SX3_TABLE)
    sx3_hint = " WITH (NOLOCK)" if USE_NOLOCK else ""

    cursor.execute(
        f"""
        SELECT COUNT(DISTINCT LTRIM(RTRIM(X3_CAMPO)))
        FROM {sx3_table}{sx3_hint}
        WHERE X3_PROPRI = 'U'
          AND D_E_L_E_T_ = ' '
          AND LTRIM(RTRIM(X3_CAMPO)) <> ''
        """
    )
    return cursor.fetchone()[0]


def get_custom_field_targets(cursor):
    """
    Busca somente campos customizados ativos no SX3000 e cruza com as colunas
    existentes no banco. Tabelas sem campos customizados nao sao varridas.
    """
    sx3_table = quote_configured_table(SX3_TABLE)
    sx3_hint = " WITH (NOLOCK)" if USE_NOLOCK else ""

    cursor.execute(
        f"""
        WITH campos_custom AS (
            SELECT
                LTRIM(RTRIM(X3_CAMPO)) AS X3_CAMPO,
                MAX(LTRIM(RTRIM(X3_TITULO))) AS X3_TITULO,
                MAX(LTRIM(RTRIM(X3_TIPO))) AS X3_TIPO,
                MAX(LTRIM(RTRIM(X3_PROPRI))) AS X3_PROPRI
            FROM {sx3_table}{sx3_hint}
            WHERE X3_PROPRI = 'U'
              AND D_E_L_E_T_ = ' '
              AND LTRIM(RTRIM(X3_CAMPO)) <> ''
            GROUP BY LTRIM(RTRIM(X3_CAMPO))
        ),
        row_counts AS (
            SELECT object_id, SUM(rows) AS row_count
            FROM sys.partitions
            WHERE index_id IN (0, 1)
            GROUP BY object_id
        )
        SELECT
            s.name AS table_schema,
            t.name AS table_name,
            c.name AS column_name,
            LOWER(TYPE_NAME(c.system_type_id)) AS data_type,
            cc.X3_TITULO,
            cc.X3_TIPO,
            cc.X3_PROPRI,
            ISNULL(rc.row_count, 0) AS row_count
        FROM campos_custom cc
        INNER JOIN sys.columns c
            ON c.name COLLATE DATABASE_DEFAULT = cc.X3_CAMPO COLLATE DATABASE_DEFAULT
        INNER JOIN sys.tables t
            ON t.object_id = c.object_id
        INNER JOIN sys.schemas s
            ON s.schema_id = t.schema_id
        LEFT JOIN row_counts rc
            ON rc.object_id = t.object_id
        WHERE t.is_ms_shipped = 0
          AND c.is_computed = 0
        ORDER BY s.name, t.name, c.column_id
        """
    )

    requested_tables = get_requested_tables()
    targets = []

    for row in cursor.fetchall():
        target = {
            "schema": row[0],
            "table": row[1],
            "column": row[2],
            "data_type": (row[3] or "").lower(),
            "x3_titulo": row[4],
            "x3_tipo": row[5],
            "x3_propri": row[6],
            "row_count": int(row[7] or 0),
        }

        table_key = (target["schema"].lower(), target["table"].lower())
        if requested_tables and table_key not in requested_tables:
            continue

        targets.append(target)

    return targets


def group_targets_by_table(targets):
    grouped = defaultdict(lambda: {"row_count": 0, "columns": []})

    for target in targets:
        key = (target["schema"], target["table"])
        grouped[key]["row_count"] = max(grouped[key]["row_count"], target["row_count"])
        grouped[key]["columns"].append(target)

    return grouped


def analyze_table(cursor, schema, table, columns_with_types, total_rows):
    """
    Faz uma unica query por tabela, mas somente para campos customizados.
    Retorna lista com colunas que possuem NULL ou lixo textual.
    """
    select_parts = []

    cols_texto = []
    cols_numerico = []
    cols_ignorar = []

    for column_info in columns_with_types:
        col_name = column_info["column"]
        col_type = column_info["data_type"]
        col_ref = quote_sql_identifier(col_name)

        if col_type in TIPOS_IGNORAR:
            cols_ignorar.append(column_info)
            select_parts.append(
                "COUNT_BIG(CASE WHEN "
                f"{col_ref} IS NOT NULL THEN 1 END) AS "
                f"{quote_sql_identifier(col_name + '__nao_null')}"
            )
        elif col_type in TIPOS_TEXTO:
            cols_texto.append(column_info)
            select_parts.append(
                "COUNT_BIG(CASE WHEN "
                f"{col_ref} IS NULL THEN 1 END) AS "
                f"{quote_sql_identifier(col_name + '__null')}"
            )
            select_parts.append(
                "COUNT_BIG(CASE WHEN "
                f"{col_ref} IS NOT NULL AND LTRIM(RTRIM({col_ref})) = '' THEN 1 END) AS "
                f"{quote_sql_identifier(col_name + '__espacos')}"
            )
            select_parts.append(
                "ISNULL(SUM(CASE WHEN "
                f"{col_ref} IS NOT NULL AND LTRIM(RTRIM({col_ref})) = '' "
                f"THEN CAST(DATALENGTH({col_ref}) AS BIGINT) "
                "ELSE CAST(0 AS BIGINT) END), CAST(0 AS BIGINT)) AS "
                f"{quote_sql_identifier(col_name + '__bytes')}"
            )
        else:
            cols_numerico.append(column_info)
            select_parts.append(
                "COUNT_BIG(CASE WHEN "
                f"{col_ref} IS NULL THEN 1 END) AS "
                f"{quote_sql_identifier(col_name + '__null')}"
            )

    if not select_parts:
        return total_rows, []

    table_hint = " WITH (NOLOCK)" if USE_NOLOCK else ""
    query = f"SELECT {', '.join(select_parts)} FROM {quote_table(schema, table)}{table_hint}"
    cursor.execute(query)

    row = cursor.fetchone()
    cols_db = [desc[0] for desc in cursor.description]
    data = dict(zip(cols_db, row))

    results = []

    for column_info in cols_ignorar:
        col_name = column_info["column"]
        nao_null = data[f"{col_name}__nao_null"]
        if nao_null == 0:
            results.append(
                {
                    **column_info,
                    "linhas_inuteis": total_rows,
                    "tipo_resultado": "NULL",
                    "bytes_lixo": 0,
                }
            )

    for column_info in cols_numerico:
        col_name = column_info["column"]
        qtd_null = data[f"{col_name}__null"]
        if qtd_null > 0:
            results.append(
                {
                    **column_info,
                    "linhas_inuteis": qtd_null,
                    "tipo_resultado": "NULL",
                    "bytes_lixo": 0,
                }
            )

    for column_info in cols_texto:
        col_name = column_info["column"]
        qtd_null = data[f"{col_name}__null"]
        qtd_esp = data[f"{col_name}__espacos"]
        bytes_lixo = data[f"{col_name}__bytes"]
        total_lixo = qtd_null + qtd_esp

        if total_lixo == 0:
            continue

        if qtd_esp == 0:
            results.append(
                {
                    **column_info,
                    "linhas_inuteis": qtd_null,
                    "tipo_resultado": "NULL",
                    "bytes_lixo": 0,
                }
            )
        else:
            results.append(
                {
                    **column_info,
                    "linhas_inuteis": total_lixo,
                    "tipo_resultado": "LIXO",
                    "bytes_lixo": bytes_lixo,
                }
            )

    return total_rows, results


def create_excel(results):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Colunas Inutilizadas"

    header_font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill("solid", start_color="2F4F8F")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    null_fill = PatternFill("solid", start_color="FFD7D7")
    lixo_fill = PatternFill("solid", start_color="E8D7FF")

    thin = Side(style="thin", color="AAAAAA")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")
    left = Alignment(horizontal="left", vertical="center")

    headers = [
        "Tabela",
        "Campo",
        "Titulo SX3",
        "Tipo SX3",
        "Tipo SQL",
        "Linhas Inuteis",
        "Linhas Totais",
        "% do Total",
        "Tipo",
        "Tamanho do Lixo",
    ]
    col_widths = [35, 30, 35, 10, 12, 18, 16, 12, 10, 20]

    for col_idx, (header, width) in enumerate(zip(headers, col_widths), start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = border
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.row_dimensions[1].height = 30
    ws.freeze_panes = "A2"

    for row_idx, result in enumerate(results, start=2):
        (
            tabela,
            coluna,
            titulo,
            tipo_sx3,
            tipo_sql,
            linhas_inuteis,
            linhas_totais,
            pct,
            tipo,
            tamanho,
        ) = result

        fill = null_fill if tipo == "NULL" else lixo_fill
        values = [
            tabela,
            coluna,
            titulo,
            tipo_sx3,
            tipo_sql,
            f"{linhas_inuteis:,}".replace(",", "."),
            f"{linhas_totais:,}".replace(",", "."),
            pct,
            tipo,
            tamanho,
        ]

        for col_idx, value in enumerate(values, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.fill = fill
            cell.border = border
            cell.font = Font(name="Arial", size=10)
            cell.alignment = left if col_idx in (1, 2, 3) else center

    ws.auto_filter.ref = ws.dimensions
    OUTPUT_FILE.parent.mkdir(exist_ok=True)
    wb.save(OUTPUT_FILE)
    print(f"\nExcel salvo em: {OUTPUT_FILE}")


def main():
    print("Conectando ao SQL Server...")
    conn = get_connection()
    cursor = conn.cursor()

    if USE_NOLOCK:
        cursor.execute("SET TRANSACTION ISOLATION LEVEL READ UNCOMMITTED")

    total_custom_fields = get_custom_field_count(cursor)
    targets = get_custom_field_targets(cursor)
    grouped_targets = group_targets_by_table(targets)
    tabelas = list(grouped_targets.items())

    print(f"Campos customizados ativos no SX3000: {total_custom_fields}")
    print(f"Campos customizados encontrados em tabelas fisicas: {len(targets)}")
    print(f"Verificando {len(tabelas)} tabela(s) com campos customizados...\n")

    if not tabelas:
        print("Nenhum campo customizado encontrado nas tabelas fisicas.")
        return

    all_results = []

    for i, ((schema, table), table_info) in enumerate(tabelas):
        tabela_full = f"{schema}.{table}"
        columns_with_types = table_info["columns"]
        total_rows = table_info["row_count"]

        print(
            f"  [{i + 1}/{len(tabelas)}] -> {tabela_full} "
            f"({len(columns_with_types)} campo(s) customizado(s))"
        )

        if total_rows == 0:
            print("     Tabela vazia. Pulando varredura.")
            continue

        tentativas = 0
        while tentativas < 5:
            try:
                total_rows, col_results = analyze_table(
                    cursor,
                    schema,
                    table,
                    columns_with_types,
                    total_rows,
                )

                for col_result in col_results:
                    coluna = col_result["column"]
                    titulo = col_result["x3_titulo"]
                    tipo_sx3 = col_result["x3_tipo"]
                    tipo_sql = col_result["data_type"]
                    linhas_inuteis = col_result["linhas_inuteis"]
                    tipo = col_result["tipo_resultado"]
                    bytes_lixo = col_result["bytes_lixo"]
                    pct = f"{linhas_inuteis / total_rows * 100:.1f}%" if total_rows > 0 else "0%"
                    tamanho = f"{bytes_lixo} B"

                    all_results.append(
                        (
                            tabela_full,
                            coluna,
                            titulo,
                            tipo_sx3,
                            tipo_sql,
                            linhas_inuteis,
                            total_rows,
                            pct,
                            tipo,
                            tamanho,
                        )
                    )

                if SLEEP_BETWEEN_TABLES > 0:
                    time.sleep(SLEEP_BETWEEN_TABLES)
                break

            except Exception as e:
                tentativas += 1
                print(f"     Erro (tentativa {tentativas}/5): {e}")

                espera = min(5 * (2 ** (tentativas - 1)), 60)
                print(f"     Aguardando {espera}s antes de reconectar...")
                time.sleep(espera)

                try:
                    conn.close()
                except Exception:
                    pass

                try:
                    conn = get_connection()
                    cursor = conn.cursor()
                    if USE_NOLOCK:
                        cursor.execute("SET TRANSACTION ISOLATION LEVEL READ UNCOMMITTED")
                    print("     Reconectado. Repetindo tabela...")
                except Exception as e2:
                    print(f"     Falha ao reconectar: {e2}")

        else:
            print(f"     Pulando {tabela_full} apos 5 tentativas.")

        if len(all_results) > 0 and (i + 1) % 1000 == 0:
            print(f"\n  Salvando parcial com {len(all_results)} colunas encontradas...")
            create_excel(all_results)
            print("  Parcial salvo. Continuando...\n")

    try:
        conn.close()
    except Exception:
        pass

    if not all_results:
        print("Nenhuma coluna inutilizada encontrada nos campos customizados.")
        return

    print(f"\nColunas inutilizadas encontradas: {len(all_results)}")
    create_excel(all_results)


if __name__ == "__main__":
    main()