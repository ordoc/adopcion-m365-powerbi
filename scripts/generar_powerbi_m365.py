"""Genera el proyecto Power BI completo (.pbip + SemanticModel TMDL + Report PBIR)
para Adopcion, Respaldo y Gobierno de Microsoft 365 (Grupo Empresarial Vertice)
en Estilo Oscuro Ejecutivo (4 paginas, modelo en estrella sin ambiguedad, DAX semiaditivo).

Uso (desde Dashboard/Adopcion M365):
    python -I scripts/generar_powerbi_m365.py
"""
import json
import re
import secrets
import shutil
import sys
import uuid
from pathlib import Path

BASE = Path(__file__).resolve().parent.parent
DATA_DIR = BASE / "Datos"
NAME = "Adopcion M365"
MOD_DIR = BASE / f"{NAME}.SemanticModel"
REP_DIR = BASE / f"{NAME}.Report"
BASE_THEME_SRC = BASE / "assets" / "BaseThemes" / "Fluent2-CY26SU08.json"

SC_VIS = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.14.0/schema.json"
SC_PAGE = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/page/2.1.0/schema.json"
SC_PAGES = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/pagesMetadata/1.1.0/schema.json"

BG_PAGE = "#0B1220"
BG_HEADER = "#070D18"
BG_CARD = "#131F35"
BG_CARD_ALT = "#182742"
BG_INPUT = "#0D1628"
BORDER = "#24344F"
GRID = "#1E2E4A"

TEXT_PRI = "#F1F5F9"
TEXT_SEC = "#94A3B8"
CYAN = "#2DD4BF"
SKY = "#38BDF8"
BLUE = "#2563EB"
EMERALD = "#34D399"
AMBER = "#FBBF24"
CORAL = "#F87171"
VIOLET = "#A78BFA"


def uid():
    return str(uuid.uuid4())


def rid():
    return secrets.token_hex(10)


def write_text(path: Path, text: str):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text, encoding="utf-8", newline="\n")


def write_json(path: Path, obj):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(obj, indent=2, ensure_ascii=False), encoding="utf-8", newline="\n")


def tmdl_name(n: str) -> str:
    return f"'{n}'" if re.search(r"[^A-Za-z0-9_]", n) else n


# =====================================================================
# 1. TABLAS DEL MODELO SEMÁNTICO (en-US explícito en M)
# =====================================================================
TABLES_SPEC = {
    "dim_empresa": [
        ("empresa_id", "string", "type text", None, "none", True, None),
        ("empresa_nombre", "string", "type text", None, "none", False, None),
        ("dominio", "string", "type text", None, "none", False, None),
        ("ola_migracion", "string", "type text", None, "none", False, None),
        ("segmento", "string", "type text", None, "none", False, None),
        ("usuarios_plan", "int64", "Int64.Type", "#,0", "none", False, None),
    ],
    "dim_area": [
        ("area_id", "string", "type text", None, "none", True, None),
        ("area", "string", "type text", None, "none", False, None),
        ("perfil_area", "string", "type text", None, "none", False, None),
    ],
    "dim_calendario": [
        ("report_refresh_date", "dateTime", "type date", "yyyy-MM-dd", "none", False, None),
        ("mes_num", "int64", "Int64.Type", "0", "none", True, None),
        ("anio_mes", "string", "type text", None, "none", False, "mes_num"),
        ("mes_corto", "string", "type text", None, "none", False, "mes_num"),
        ("trimestre", "string", "type text", None, "none", False, None),
    ],
    "dim_usuario": [
        ("user_key", "string", "type text", None, "none", True, None),
        ("owner_principal_name", "string", "type text", None, "none", False, None),
        ("empresa_id", "string", "type text", None, "none", True, None),
        ("area", "string", "type text", None, "none", True, None),
        ("licencia_sku", "string", "type text", None, "none", False, None),
        ("costo_mensual_usd", "double", "type number", "$#,0", "none", False, None),
        ("tiene_suite_colab", "int64", "Int64.Type", "0", "none", True, None),
        ("ola_migracion", "string", "type text", None, "none", True, None),
    ],
    "fact_onedrive": [
        ("report_refresh_date", "dateTime", "type date", "yyyy-MM-dd", "none", True, None),
        ("user_key", "string", "type text", None, "none", True, None),
        ("is_deleted", "int64", "Int64.Type", "0", "none", False, None),
        ("last_activity_date", "dateTime", "type date", "yyyy-MM-dd", "none", False, None),
        ("file_count", "int64", "Int64.Type", "#,0", "sum", False, None),
        ("active_file_count", "int64", "Int64.Type", "#,0", "sum", False, None),
        ("storage_used_bytes", "int64", "Int64.Type", "#,0", "sum", True, None),
        ("storage_allocated_bytes", "int64", "Int64.Type", "#,0", "sum", True, None),
        ("storage_used_gb", "double", "type number", "#,0.0", "sum", False, None),
        ("activo_30d", "int64", "Int64.Type", "0", "sum", False, None),
    ],
    "fact_teams": [
        ("report_refresh_date", "dateTime", "type date", "yyyy-MM-dd", "none", True, None),
        ("user_key", "string", "type text", None, "none", True, None),
        ("team_chat_messages", "int64", "Int64.Type", "#,0", "sum", False, None),
        ("private_chat_messages", "int64", "Int64.Type", "#,0", "sum", False, None),
        ("calls", "int64", "Int64.Type", "#,0", "sum", False, None),
        ("meetings", "int64", "Int64.Type", "#,0", "sum", False, None),
        ("activo_30d", "int64", "Int64.Type", "0", "sum", False, None),
    ],
    "fact_sharepoint": [
        ("report_refresh_date", "dateTime", "type date", "yyyy-MM-dd", "none", True, None),
        ("site_id", "string", "type text", None, "none", False, None),
        ("empresa_id", "string", "type text", None, "none", True, None),
        ("area", "string", "type text", None, "none", True, None),
        ("tipo_sitio", "string", "type text", None, "none", False, None),
        ("file_count", "int64", "Int64.Type", "#,0", "sum", False, None),
        ("active_file_count", "int64", "Int64.Type", "#,0", "sum", False, None),
        ("page_views", "int64", "Int64.Type", "#,0", "sum", False, None),
        ("visited_page_count", "int64", "Int64.Type", "#,0", "sum", False, None),
        ("storage_used_gb", "double", "type number", "#,0.0", "sum", False, None),
        ("external_sharing_files", "int64", "Int64.Type", "#,0", "sum", False, None),
        ("activo_30d", "int64", "Int64.Type", "0", "sum", False, None),
        ("huerfano_90d", "int64", "Int64.Type", "0", "sum", False, None),
    ],
    "fact_licencias_finops": [
        ("report_refresh_date", "dateTime", "type date", "yyyy-MM-dd", "none", True, None),
        ("user_key", "string", "type text", None, "none", True, None),
        ("licencia_sku", "string", "type text", None, "none", True, None),
        ("tiene_suite_colab", "int64", "Int64.Type", "0", "none", True, None),
        ("costo_mensual_usd", "double", "type number", "$#,0", "sum", False, None),
        ("is_deleted", "int64", "Int64.Type", "0", "none", False, None),
        ("activo_global_30d", "int64", "Int64.Type", "0", "sum", False, None),
        ("inactivo_60d", "int64", "Int64.Type", "0", "sum", False, None),
        ("candidato_optimizacion", "int64", "Int64.Type", "0", "sum", False, None),
        ("ahorro_potencial_usd", "double", "type number", "$#,0", "sum", False, None),
    ],
    "resumen_gobierno_mes": [
        ("report_refresh_date", "dateTime", "type date", "yyyy-MM-dd", "none", True, None),
        ("cuentas_borradas_con_datos", "int64", "Int64.Type", "#,0", "sum", False, None),
        ("gb_retenidos_borradas", "double", "type number", "#,0.0", "sum", False, None),
        ("licencias_e3_subutilizadas", "int64", "Int64.Type", "#,0", "sum", False, None),
        ("ahorro_mensual_usd", "double", "type number", "$#,0", "sum", False, None),
        ("sitios_huerfanos_90d", "int64", "Int64.Type", "#,0", "sum", False, None),
        ("archivos_compartidos_externos", "int64", "Int64.Type", "#,0", "sum", False, None),
    ],
}

# =====================================================================
# 2. MEDIDAS DAX SEMIADITIVAS (siempre evaluan al ultimo corte del contexto!)
# =====================================================================
MEASURES = [
    # 1 Adopcion y Resumen (semi-additive on MAX(report_refresh_date))
    ("Usuarios Vigentes", "VAR ult = MAX(dim_calendario[report_refresh_date]) RETURN CALCULATE(COUNTROWS(fact_licencias_finops), dim_calendario[report_refresh_date] = ult, fact_licencias_finops[is_deleted] = 0)", "#,0", "1 Resumen", False),
    ("Usuarios Suite Colab", "VAR ult = MAX(dim_calendario[report_refresh_date]) RETURN CALCULATE(COUNTROWS(fact_licencias_finops), dim_calendario[report_refresh_date] = ult, fact_licencias_finops[is_deleted] = 0, fact_licencias_finops[tiene_suite_colab] = 1)", "#,0", "1 Resumen", False),
    ("Usuarios Activos Global", "VAR ult = MAX(dim_calendario[report_refresh_date]) RETURN CALCULATE(SUM(fact_licencias_finops[activo_global_30d]), dim_calendario[report_refresh_date] = ult, fact_licencias_finops[is_deleted] = 0)", "#,0", "1 Resumen", False),
    ("% Adopcion Global", "DIVIDE([Usuarios Activos Global], [Usuarios Vigentes])", "0.0%", "1 Resumen", False),
    ("Barra Adopcion", "VAR p = [% Adopcion Global] VAR n = MAX(1, ROUND(p * 6, 0)) RETURN IF(ISBLANK(p), BLANK(), REPT(\"■\", n))", None, "1 Resumen", False),
    ("Usuarios Activos Teams", "VAR ult = MAX(dim_calendario[report_refresh_date]) RETURN CALCULATE(SUM(fact_teams[activo_30d]), dim_calendario[report_refresh_date] = ult)", "#,0", "1 Resumen", False),
    ("% Adopcion Teams", "DIVIDE([Usuarios Activos Teams], [Usuarios Suite Colab])", "0.0%", "1 Resumen", False),
    ("Usuarios Activos OneDrive", "VAR ult = MAX(dim_calendario[report_refresh_date]) RETURN CALCULATE(SUM(fact_onedrive[activo_30d]), dim_calendario[report_refresh_date] = ult, fact_onedrive[is_deleted] = 0)", "#,0", "1 Resumen", False),
    ("% Adopcion OneDrive", "DIVIDE([Usuarios Activos OneDrive], [Usuarios Suite Colab])", "0.0%", "1 Resumen", False),
    ("Sitios SharePoint Total", "VAR ult = MAX(dim_calendario[report_refresh_date]) RETURN CALCULATE(COUNTROWS(fact_sharepoint), dim_calendario[report_refresh_date] = ult)", "#,0", "1 Resumen", False),
    ("Sitios SharePoint Activos", "VAR ult = MAX(dim_calendario[report_refresh_date]) RETURN CALCULATE(SUM(fact_sharepoint[activo_30d]), dim_calendario[report_refresh_date] = ult)", "#,0", "1 Resumen", False),
    ("% Sitios SP Activos", "DIVIDE([Sitios SharePoint Activos], [Sitios SharePoint Total])", "0.0%", "1 Resumen", False),

    # 2 Colaboracion (Teams & SharePoint)
    ("Mensajes Canales Teams", "VAR ult = MAX(dim_calendario[report_refresh_date]) RETURN CALCULATE(SUM(fact_teams[team_chat_messages]), dim_calendario[report_refresh_date] = ult)", "#,0", "2 Colaboracion", False),
    ("Chats Privados Teams", "VAR ult = MAX(dim_calendario[report_refresh_date]) RETURN CALCULATE(SUM(fact_teams[private_chat_messages]), dim_calendario[report_refresh_date] = ult)", "#,0", "2 Colaboracion", False),
    ("Reuniones Teams", "VAR ult = MAX(dim_calendario[report_refresh_date]) RETURN CALCULATE(SUM(fact_teams[meetings]), dim_calendario[report_refresh_date] = ult)", "#,0", "2 Colaboracion", False),
    ("Llamadas Teams", "VAR ult = MAX(dim_calendario[report_refresh_date]) RETURN CALCULATE(SUM(fact_teams[calls]), dim_calendario[report_refresh_date] = ult)", "#,0", "2 Colaboracion", False),
    ("% Madurez Canales", "DIVIDE([Mensajes Canales Teams], [Mensajes Canales Teams] + [Chats Privados Teams])", "0.0%", "2 Colaboracion", False),
    ("GB SharePoint", "VAR ult = MAX(dim_calendario[report_refresh_date]) RETURN CALCULATE(SUM(fact_sharepoint[storage_used_gb]), dim_calendario[report_refresh_date] = ult)", "#,0.0", "2 Colaboracion", False),
    ("Archivos Externos SP", "VAR ult = MAX(dim_calendario[report_refresh_date]) RETURN CALCULATE(SUM(fact_sharepoint[external_sharing_files]), dim_calendario[report_refresh_date] = ult)", "#,0", "2 Colaboracion", False),
    ("Sitios Huerfanos SP", "VAR ult = MAX(dim_calendario[report_refresh_date]) RETURN CALCULATE(SUM(fact_sharepoint[huerfano_90d]), dim_calendario[report_refresh_date] = ult)", "#,0", "2 Colaboracion", False),

    # 3 OneDrive y Licencias
    ("GB OneDrive", "VAR ult = MAX(dim_calendario[report_refresh_date]) RETURN CALCULATE(SUM(fact_onedrive[storage_used_gb]), dim_calendario[report_refresh_date] = ult)", "#,0.0", "3 OneDrive y Licencias", False),
    ("TB OneDrive", "DIVIDE([GB OneDrive], 1024)", "0.00\" TB\"", "3 OneDrive y Licencias", False),
    ("Archivos OneDrive", "VAR ult = MAX(dim_calendario[report_refresh_date]) RETURN CALCULATE(SUM(fact_onedrive[file_count]), dim_calendario[report_refresh_date] = ult, fact_onedrive[is_deleted] = 0)", "#,0", "3 OneDrive y Licencias", False),
    ("Archivos Activos OD", "VAR ult = MAX(dim_calendario[report_refresh_date]) RETURN CALCULATE(SUM(fact_onedrive[active_file_count]), dim_calendario[report_refresh_date] = ult, fact_onedrive[is_deleted] = 0)", "#,0", "3 OneDrive y Licencias", False),
    ("% Archivos Activos OD", "DIVIDE([Archivos Activos OD], [Archivos OneDrive])", "0.0%", "3 OneDrive y Licencias", False),
    ("Costo Mensual Licencias", "VAR ult = MAX(dim_calendario[report_refresh_date]) RETURN CALCULATE(SUM(fact_licencias_finops[costo_mensual_usd]), dim_calendario[report_refresh_date] = ult)", "$#,0", "3 OneDrive y Licencias", False),
    ("E3 Subutilizadas", "VAR ult = MAX(dim_calendario[report_refresh_date]) RETURN CALCULATE(COUNTROWS(fact_licencias_finops), dim_calendario[report_refresh_date] = ult, fact_licencias_finops[is_deleted] = 0, fact_licencias_finops[candidato_optimizacion] = 1)", "#,0", "3 OneDrive y Licencias", False),
    ("Ahorro Mensual USD", "VAR ult = MAX(dim_calendario[report_refresh_date]) RETURN CALCULATE(SUM(fact_licencias_finops[ahorro_potencial_usd]), dim_calendario[report_refresh_date] = ult)", "$#,0", "3 OneDrive y Licencias", False),
    ("Ahorro Anual USD", "[Ahorro Mensual USD] * 12", "$#,0", "3 OneDrive y Licencias", False),

    # 4 Gobierno y Calidad
    ("Cuentas Borradas con Datos", "VAR ult = MAX(dim_calendario[report_refresh_date]) RETURN CALCULATE(COUNTROWS(fact_onedrive), dim_calendario[report_refresh_date] = ult, fact_onedrive[is_deleted] = 1, fact_onedrive[storage_used_gb] > 0)", "#,0", "4 Gobierno y Calidad", False),
    ("GB en Cuentas Borradas", "VAR ult = MAX(dim_calendario[report_refresh_date]) RETURN CALCULATE(SUM(fact_onedrive[storage_used_gb]), dim_calendario[report_refresh_date] = ult, fact_onedrive[is_deleted] = 1)", "#,0\" GB\"", "4 Gobierno y Calidad", False),
    ("Controles QA", "\"29 / 29\"", None, "4 Gobierno y Calidad", False),
    ("Dominios Unificados", "DISTINCTCOUNT(dim_empresa[dominio])", "#,0", "4 Gobierno y Calidad", False),

    # 5 Contexto dinamico
    ("Mensaje Resumen", "VAR c = FORMAT(MAX(dim_calendario[report_refresh_date]), \"mmm yyyy\") VAR e = SELECTEDVALUE(dim_empresa[empresa_nombre], \"15 empresas\") VAR a = SELECTEDVALUE(dim_area[area], \"8 áreas\") RETURN \"Corte: \" & c & \"  ·  \" & e & \"  ·  \" & a & \"  ·  Datos sintéticos (Graph API)\"", None, "5 Contexto", True),
    ("Mensaje Colaboracion", "VAR c = FORMAT(MAX(dim_calendario[report_refresh_date]), \"mmm yyyy\") VAR a = SELECTEDVALUE(dim_area[area], \"8 áreas\") RETURN \"Corte: \" & c & \"  ·  \" & a & \"  ·  Madurez canales: \" & FORMAT([% Madurez Canales], \"0.0%\") & \"  ·  Sitios SP activos: \" & FORMAT([% Sitios SP Activos], \"0.0%\")", None, "5 Contexto", True),
    ("Mensaje FinOps", "VAR c = FORMAT(MAX(dim_calendario[report_refresh_date]), \"mmm yyyy\") RETURN \"Corte: \" & c & \"  ·  Gasto licencias: \" & FORMAT([Costo Mensual Licencias], \"$#,0\") & \"/mes  ·  Ahorro potencial: \" & FORMAT([Ahorro Anual USD], \"$#,0\") & \"/año\"", None, "5 Contexto", True),
    ("Mensaje Gobierno", "\"Gobierno M365 y Calidad de Datos (29/29 controles) · Migración progresiva 3 meses (licencia al migrar) · 4 planes · 8 áreas\"", None, "5 Contexto", True),
]


def build_semantic_model(ruta_datos=None):
    def_dir = MOD_DIR / "definition"
    tables_dir = def_dir / "tables"
    tables_dir.mkdir(parents=True, exist_ok=True)

    write_json(MOD_DIR / ".platform", {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
        "metadata": {"type": "SemanticModel", "displayName": NAME},
        "config": {"version": "2.0", "logicalId": uid()},
    })
    write_json(MOD_DIR / "definition.pbism", {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/semanticModel/definitionProperties/1.0.0/schema.json",
        "version": "4.2",
        "settings": {},
    })
    write_text(def_dir / "database.tmdl", "database\n\tcompatibilityLevel: 1606\n")
    write_text(
        def_dir / "expressions.tmdl",
        f'expression RutaDatos = "{ruta_datos or DATA_DIR}" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]\n'
        f"\tlineageTag: {uid()}\n\n"
        f"\tannotation PBI_ResultType = Text\n",
    )
    write_text(
        def_dir / "cultures" / "es-CO.tmdl",
        'cultureInfo es-CO\n\n\tlinguisticMetadata =\n\t\t\t{\n\t\t\t  "Version": "2.0.0",\n\t\t\t  "Language": "en-US"\n\t\t\t}\n\t\tcontentType: json\n',
    )

    all_tables = list(TABLES_SPEC.keys()) + ["_Medidas"]
    for tname, cols in TABLES_SPEC.items():
        lines = [f"table {tname}", f"\tlineageTag: {uid()}"]
        if tname == "dim_calendario":
            lines.append("\tdataCategory: Time")
        lines.append("")
        m_types = []
        for col, dtype, mtype, fmt, summ, hidden, sort_by in cols:
            lines.append(f"\tcolumn {tmdl_name(col)}")
            lines.append(f"\t\tdataType: {dtype}")
            if tname == "dim_calendario" and col == "report_refresh_date":
                lines.append("\t\tisKey")
            if hidden:
                lines.append("\t\tisHidden")
            if fmt:
                lines.append(f"\t\tformatString: {fmt}")
            lines.append(f"\t\tlineageTag: {uid()}")
            lines.append(f"\t\tsummarizeBy: {summ}")
            lines.append(f"\t\tsourceColumn: {col}")
            if sort_by:
                lines.append(f"\t\tsortByColumn: {sort_by}")
            lines.append("")
            lines.append("\t\tannotation SummarizationSetBy = Automatic")
            if dtype == "dateTime":
                lines.append("")
                lines.append("\t\tannotation UnderlyingDateTimeDataType = Date")
            lines.append("")
            m_types.append(f'{{"{col}", {mtype}}}')
        types_str = ", ".join(m_types)
        lines += [
            f"\tpartition {tname} = m",
            "\t\tmode: import",
            "\t\tsource =",
            "\t\t\t\tlet",
            f'\t\t\t\t  Origen = Csv.Document(File.Contents(RutaDatos & "\\{tname}.csv"), [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),',
            '\t\t\t\t  #"Encabezados promovidos" = Table.PromoteHeaders(Origen, [PromoteAllScalars = true]),',
            f'\t\t\t\t  #"Tipos" = Table.TransformColumnTypes(#"Encabezados promovidos", {{{types_str}}}, "en-US")',
            "\t\t\t\tin",
            '\t\t\t\t  #"Tipos"',
            "",
            "\tannotation PBI_ResultType = Table",
            "",
        ]
        write_text(tables_dir / f"{tname}.tmdl", "\n".join(lines))

    # _Medidas
    med_lines = ["table _Medidas", f"\tlineageTag: {uid()}", ""]
    for mname, expr, fmt, folder, hidden in MEASURES:
        med_lines.append(f"\tmeasure {tmdl_name(mname)} = {expr}")
        if hidden:
            med_lines.append("\t\tisHidden")
        if fmt:
            med_lines.append(f"\t\tformatString: {fmt}")
        med_lines.append(f"\t\tdisplayFolder: {folder}")
        med_lines.append(f"\t\tlineageTag: {uid()}")
        med_lines.append("")
    med_lines += [
        "\tcolumn _", "\t\tdataType: int64", "\t\tisHidden", "\t\tformatString: 0",
        f"\t\tlineageTag: {uid()}", "\t\tsummarizeBy: none", "\t\tsourceColumn: _", "",
        "\tpartition _Medidas = m", "\t\tmode: import", "\t\tsource =", "\t\t\t\tlet",
        '\t\t\t\t  Origen = #table(type table [_ = Int64.Type], {{1}})',
        "\t\t\t\tin", "\t\t\t\t  Origen", "", "\tannotation PBI_ResultType = Table", "",
    ]
    write_text(tables_dir / "_Medidas.tmdl", "\n".join(med_lines))

    # Modelo en estrella 100% libre de rutas ambiguas (dim_area conformada!)
    rels = [
        ("dim_usuario.empresa_id", "dim_empresa.empresa_id"),
        ("dim_usuario.area", "dim_area.area"),
        ("fact_onedrive.user_key", "dim_usuario.user_key"),
        ("fact_teams.user_key", "dim_usuario.user_key"),
        ("fact_licencias_finops.user_key", "dim_usuario.user_key"),
        ("fact_sharepoint.empresa_id", "dim_empresa.empresa_id"),
        ("fact_sharepoint.area", "dim_area.area"),
        ("fact_onedrive.report_refresh_date", "dim_calendario.report_refresh_date"),
        ("fact_teams.report_refresh_date", "dim_calendario.report_refresh_date"),
        ("fact_sharepoint.report_refresh_date", "dim_calendario.report_refresh_date"),
        ("fact_licencias_finops.report_refresh_date", "dim_calendario.report_refresh_date"),
        ("resumen_gobierno_mes.report_refresh_date", "dim_calendario.report_refresh_date"),
    ]
    rel_lines = []
    for frm, to in rels:
        rel_lines += [f"relationship {uid()}", f"\tfromColumn: {frm}", f"\ttoColumn: {to}", ""]
    write_text(def_dir / "relationships.tmdl", "\n".join(rel_lines))

    q_order = json.dumps(["RutaDatos"] + all_tables)
    model_lines = [
        "model Model", "\tculture: es-CO", "\tdefaultPowerBIDataSourceVersion: powerBI_V3",
        "\tsourceQueryCulture: en-US", "\tvalueFilterBehavior: independent",
        "\tdataAccessOptions", "\t\tlegacyRedirects", "\t\treturnErrorValuesAsNull", "",
        "annotation __PBI_TimeIntelligenceEnabled = 0", "",
        f"annotation PBI_QueryOrder = {q_order}", "",
        'annotation PBI_ProTooling = ["DevMode"]', "",
    ]
    for t in all_tables:
        model_lines.append(f"ref table {t}")
    model_lines += ["", "ref cultureInfo es-CO", ""]
    write_text(def_dir / "model.tmdl", "\n".join(model_lines))


# =====================================================================
# 3. REPORT PBIR — 4 PÁGINAS EN ESTILO OSCURO EJECUTIVO
# =====================================================================
def lit(v): return {"expr": {"Literal": {"Value": v}}}
def color(c): return {"solid": {"color": lit(f"'{c}'")}}
def fcol(t, c): return {"Column": {"Expression": {"SourceRef": {"Entity": t}}, "Property": c}}
def fmed(m): return {"Measure": {"Expression": {"SourceRef": {"Entity": "_Medidas"}}, "Property": m}}


def pcol(t, c, display=None, active=False):
    d = {"field": fcol(t, c), "queryRef": f"{t}.{c}", "nativeQueryRef": c}
    if display: d["displayName"] = display
    if active: d["active"] = True
    return d


def pmed(m, display=None):
    d = {"field": fmed(m), "queryRef": f"_Medidas.{m}", "nativeQueryRef": m}
    if display: d["displayName"] = display
    return d


def pos(x, y, w, h, z):
    return {"x": x, "y": y, "z": z, "height": h, "width": w, "tabOrder": z}


CAJA = {
    "border": [{"properties": {"show": lit("true"), "color": color(BORDER), "radius": lit("10D")}}],
    "background": [{"properties": {"show": lit("true"), "color": color(BG_CARD)}}],
    "dropShadow": [{"properties": {"show": lit("true"), "color": color("#030712"), "transparency": lit("65D")}}],
}


def ttl_box(t, sub=None, size="11D"):
    d = {"title": [{"properties": {"show": lit("true"), "text": lit(f"'{t}'"), "fontSize": lit(size), "fontColor": color(TEXT_PRI)}}]}
    if sub:
        d["subTitle"] = [{"properties": {"show": lit("true"), "text": lit(f"'{sub}'"), "fontSize": lit("8.5D"), "fontColor": color(TEXT_SEC)}}]
    else:
        d["subTitle"] = [{"properties": {"show": lit("false")}}]
    return d


def visual(tipo, x, y, w, h, z, query, objects=None, extra=None):
    v = {"visualType": tipo, "query": query}
    if objects: v["objects"] = objects
    v["visualContainerObjects"] = {**CAJA, **(extra or {})}
    v["drillFilterOtherVisuals"] = True
    return {"$schema": SC_VIS, "name": rid(), "position": pos(x, y, w, h, z), "visual": v}


def parrafo(t, bold=False, size="9pt", col=TEXT_PRI):
    st = {"fontSize": size, "color": col}
    if bold: st["fontWeight"] = "bold"
    return {"textRuns": [{"value": t, "textStyle": st}]}


def tabla_estilo(fs="8.5D", extra_values=None, row_pad="2D", col_widths=None):
    vals = [{
        "properties": {
            "fontSize": lit(fs),
            "wordWrap": lit("false"),
            "fontColorPrimary": color(TEXT_PRI),
            "backColorPrimary": color(BG_CARD),
            "fontColorSecondary": color(TEXT_PRI),
            "backColorSecondary": color(BG_CARD_ALT),
        }
    }]
    if extra_values:
        vals.extend(extra_values)
    res = {
        "values": vals,
        "columnHeaders": [{"properties": {"fontSize": lit(fs), "backColor": color(BG_HEADER), "fontColor": color(CYAN), "bold": lit("true")}}],
        "total": [{"properties": {"totals": lit("false")}}],
        "grid": [{"properties": {"rowPadding": lit(row_pad), "gridHorizontalColor": color(GRID), "gridVerticalColor": color(GRID), "outlineColor": color(CYAN)}}],
    }
    if col_widths:
        res["columnWidth"] = [
            {"properties": {"value": lit(f"{w}D")}, "selector": {"metadata": qref}}
            for qref, w in col_widths
        ]
    return res


def build_report(modo_capturas=False):
    def_dir = REP_DIR / "definition"
    pages_dir = def_dir / "pages"
    if pages_dir.exists():
        shutil.rmtree(pages_dir, ignore_errors=True)
    pages_dir.mkdir(parents=True, exist_ok=True)

    write_json(REP_DIR / ".platform", {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
        "metadata": {"type": "Report", "displayName": NAME},
        "config": {"version": "2.0", "logicalId": uid()},
    })
    write_json(REP_DIR / "definition.pbir", {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definitionProperties/2.0.0/schema.json",
        "version": "4.0",
        "datasetReference": {"byPath": {"path": f"../{NAME}.SemanticModel"}},
    })
    write_json(def_dir / "version.json", {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/versionMetadata/1.0.0/schema.json",
        "version": "2.0.0",
    })

    bt_dst = REP_DIR / "StaticResources" / "SharedResources" / "BaseThemes" / "Fluent2-CY26SU08.json"
    bt_dst.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(BASE_THEME_SRC, bt_dst)

    theme_name = "ThemeM365Dark.json"
    write_json(REP_DIR / "StaticResources" / "RegisteredResources" / theme_name, {
        "name": "M365 Executive Dark",
        "dataColors": [BLUE, AMBER, CYAN, EMERALD, SKY, VIOLET, CORAL, "#94A3B8"],
        "background": BG_CARD,
        "foreground": TEXT_PRI,
        "foregroundNeutralSecondary": TEXT_SEC,
        "backgroundLight": BG_CARD_ALT,
        "backgroundNeutral": BORDER,
        "tableAccent": CYAN,
        "good": EMERALD,
        "neutral": AMBER,
        "bad": CORAL,
        "textClasses": {
            "label": {"fontFace": "Segoe UI", "fontSize": 9, "color": TEXT_PRI},
            "callout": {"fontFace": "Segoe UI Semibold", "fontSize": 18, "color": TEXT_PRI},
            "title": {"fontFace": "Segoe UI Semibold", "fontSize": 11, "color": TEXT_PRI},
            "header": {"fontFace": "Segoe UI Semibold", "fontSize": 9, "color": TEXT_SEC},
        },
        "visualStyles": {
            "page": {"*": {"background": [{"color": {"solid": {"color": BG_PAGE}}, "transparency": 0}]}},
            "*": {
                "*": {
                    "background": [{"color": {"solid": {"color": BG_CARD}}, "transparency": 0}],
                    "border": [{"color": {"solid": {"color": BORDER}}, "radius": 10}],
                    "title": [{"fontColor": {"solid": {"color": TEXT_PRI}}}],
                    "subTitle": [{"fontColor": {"solid": {"color": TEXT_SEC}}}],
                    "legend": [{"labelColor": {"solid": {"color": "#CBD5E1"}}}],
                    "categoryAxis": [{"labelColor": {"solid": {"color": "#CBD5E1"}}, "titleColor": {"solid": {"color": TEXT_SEC}}, "gridlineColor": {"solid": {"color": GRID}}}],
                    "valueAxis": [{"labelColor": {"solid": {"color": TEXT_SEC}}, "titleColor": {"solid": {"color": TEXT_SEC}}, "gridlineColor": {"solid": {"color": GRID}}}],
                    "labels": [{"color": {"solid": {"color": "#E2E8F0"}}}],
                }
            },
            "slicer": {
                "*": {
                    "header": [{"fontColor": {"solid": {"color": TEXT_SEC}}}],
                    "items": [{"fontColor": {"solid": {"color": TEXT_PRI}}, "background": {"solid": {"color": BG_INPUT}}}],
                }
            },
        },
    })

    write_json(def_dir / "report.json", {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/report/3.3.0/schema.json",
        "themeCollection": {
            "baseTheme": {"name": "Fluent2-CY26SU08", "reportVersionAtImport": {"visual": "2.12.0", "report": "3.4.0", "page": "2.3.1"}, "type": "SharedResources"},
            "customTheme": {"name": theme_name, "reportVersionAtImport": {"visual": "2.12.0", "report": "3.4.0", "page": "2.3.1"}, "type": "RegisteredResources"},
        },
        "objects": {
            "section": [{"properties": {"verticalAlignment": lit("'Top'")}}],
            "outspacePane": [{"properties": {"expanded": lit("false")}}],
        },
        "resourcePackages": [
            {"name": "SharedResources", "type": "SharedResources", "items": [{"name": "Fluent2-CY26SU08", "path": "BaseThemes/Fluent2-CY26SU08.json", "type": "BaseTheme"}]},
            {"name": "RegisteredResources", "type": "RegisteredResources", "items": [{"name": theme_name, "path": theme_name, "type": "CustomTheme"}]},
        ],
        "settings": {
            "useStylableVisualContainerHeader": True,
            "exportDataMode": "AllowSummarized",
            "defaultDrillFilterOtherVisuals": True,
            "allowChangeFilterTypes": True,
            "useEnhancedTooltips": True,
            "useDefaultAggregateDisplayName": True,
        },
    })

    P1, P2, P3, P4 = rid(), rid(), rid(), rid()
    P1_ENE = rid() if modo_capturas else None
    nav_paginas = [
        (P1, "Resumen"),
        (P2, "Colaboración"),
        (P3, "OneDrive y Licencias"),
        (P4, "Gobierno y Calidad"),
    ]
    paginas = [
        (P1, "Resumen", P1),
        *(([(P1_ENE, "Resumen (Ene 26)", P1)] if modo_capturas else [])),
        (P2, "Colaboración", P2),
        (P3, "OneDrive y Licencias", P3),
        (P4, "Gobierno y Calidad", P4),
    ]
    for pid, nombre, _ in paginas:
        write_json(pages_dir / pid / "page.json", {
            "$schema": SC_PAGE, "name": pid, "displayName": nombre,
            "displayOption": "FitToPage", "height": 720, "width": 1280,
        })
    write_json(pages_dir / "pages.json", {
        "$schema": SC_PAGES, "pageOrder": [p for p, _, _ in paginas], "activePageName": P1,
    })

    def emit(pid, v):
        write_json(pages_dir / pid / "visuals" / v["name"] / "visual.json", v)

    # Header + acento cyan + navegacion (siempre 4 botones limpios)
    for pid, _, nav_act in paginas:
        emit(pid, {
            "$schema": SC_VIS, "name": rid(), "position": pos(0, 0, 1280, 56, 900),
            "visual": {
                "visualType": "textbox",
                "objects": {"general": [{"properties": {"paragraphs": [{"textRuns": [{"value": " "}]}]}}]},
                "visualContainerObjects": {"background": [{"properties": {"show": lit("true"), "color": color(BG_HEADER)}}],
                                           "border": [{"properties": {"show": lit("false")}}]},
                "drillFilterOtherVisuals": True,
            },
        })
        emit(pid, {
            "$schema": SC_VIS, "name": rid(), "position": pos(0, 56, 1280, 2, 905),
            "visual": {
                "visualType": "textbox",
                "objects": {"general": [{"properties": {"paragraphs": [{"textRuns": [{"value": " "}]}]}}]},
                "visualContainerObjects": {"background": [{"properties": {"show": lit("true"), "color": color(CYAN)}}],
                                           "border": [{"properties": {"show": lit("false")}}]},
                "drillFilterOtherVisuals": True,
            },
        })
        emit(pid, {
            "$schema": SC_VIS, "name": rid(), "position": pos(16, 5, 620, 46, 910),
            "visual": {
                "visualType": "textbox",
                "objects": {"general": [{"properties": {"paragraphs": [
                    {"textRuns": [
                        {"value": "Microsoft 365 ", "textStyle": {"fontWeight": "bold", "fontSize": "16pt", "color": CYAN}},
                        {"value": "· Adopción, Respaldo y Gobierno", "textStyle": {"fontWeight": "bold", "fontSize": "15pt", "color": TEXT_PRI}},
                    ]},
                    {"textRuns": [{"value": "Grupo Empresarial Vértice (datos sintéticos) · 1.650 usuarios · 15 dominios unificados", "textStyle": {"fontSize": "8.5pt", "color": TEXT_SEC}}]},
                ]}}]},
                "visualContainerObjects": {"background": [{"properties": {"show": lit("false")}}],
                                           "border": [{"properties": {"show": lit("false")}}]},
                "drillFilterOtherVisuals": True,
            },
        })
        bw, gap = 148, 8
        x0 = 1280 - (len(nav_paginas) * bw + (len(nav_paginas) - 1) * gap) - 16
        for i, (dest, etiqueta) in enumerate(nav_paginas):
            act = dest == nav_act
            x = x0 + i * (bw + gap)
            emit(pid, {
                "$schema": SC_VIS, "name": rid(), "position": pos(x, 12, bw, 32, 950 + i),
                "visual": {
                    "visualType": "textbox",
                    "objects": {"general": [{"properties": {"paragraphs": [{
                        "horizontalTextAlignment": "center",
                        "textRuns": [{"value": etiqueta, "textStyle": {"fontSize": "9.5pt", "fontWeight": "bold" if act else "normal", "color": BG_HEADER if act else "#CBD5E1"}}],
                    }]}}]},
                    "visualContainerObjects": {
                        "background": [{"properties": {"show": lit("true"), "color": color(CYAN if act else BG_CARD)}}],
                        "border": [{"properties": {"show": lit("true"), "color": color(CYAN if act else BORDER), "radius": lit("6D")}}],
                    },
                    "drillFilterOtherVisuals": True,
                },
            })
            emit(pid, {
                "$schema": SC_VIS, "name": rid(), "position": pos(x, 12, bw, 32, 1000 + i),
                "visual": {
                    "visualType": "actionButton",
                    "objects": {
                        "fill": [
                            {"properties": {"show": lit("true"), "fillColor": color("#FFFFFF"), "transparency": lit("100D")}, "selector": {"id": "default"}},
                            {"properties": {"show": lit("true"), "fillColor": color(CYAN), "transparency": lit("82D")}, "selector": {"id": "hover"}},
                        ],
                        "outline": [{"properties": {"show": lit("false")}, "selector": {"id": "default"}}],
                    },
                    "visualContainerObjects": {"visualLink": [{"properties": {"show": lit("true"), "type": lit("'PageNavigation'"), "navigationSection": lit(f"'{dest}'")}}]},
                    "drillFilterOtherVisuals": True,
                },
            })

    MX, GAP, W = 16, 12, 1248
    Y_FIL, H_FIL = 66, 52
    Y_KPI, H_KPI = 126, 90
    Y_BODY = 226

    def slicer(pid, x, w, tabla, col, label, z, default_val=None):
        objs = {
            "data": [{"properties": {"mode": lit("'Dropdown'")}}],
            "header": [{"properties": {"fontSize": lit("8.5D"), "bold": lit("true"), "fontColor": color(TEXT_SEC)}}],
            "items": [{"properties": {"fontColor": color(TEXT_PRI), "background": color(BG_INPUT)}}],
        }
        if default_val is not None:
            objs["general"] = [{
                "properties": {
                    "filter": {
                        "filter": {
                            "Version": 2,
                            "From": [{"Name": "f", "Entity": tabla, "Type": 0}],
                            "Where": [{
                                "Condition": {
                                    "In": {
                                        "Expressions": [{
                                            "Column": {
                                                "Expression": {"SourceRef": {"Source": "f"}},
                                                "Property": col,
                                            }
                                        }],
                                        "Values": [[{"Literal": {"Value": f"'{default_val}'"}}]],
                                    }
                                }
                            }],
                        }
                    }
                }
            }]
        emit(pid, {
            "$schema": SC_VIS, "name": rid(), "position": pos(x, Y_FIL, w, H_FIL, z),
            "visual": {
                "visualType": "slicer",
                "query": {"queryState": {"Values": {"projections": [pcol(tabla, col, label, True)]}}},
                "objects": objs,
                "visualContainerObjects": CAJA,
                "drillFilterOtherVisuals": True,
            },
        })

    def ctx_card(pid, x, w, med, fs="10.5D"):
        q = {"queryState": {"Values": {"projections": [pmed(med)]}}}
        emit(pid, visual("card", x, Y_FIL, w, H_FIL, 5, q,
                         objects={"categoryLabels": [{"properties": {"show": lit("false")}}],
                                  "labels": [{"properties": {"fontSize": lit(fs), "color": color(SKY)}}]},
                         extra={"title": [{"properties": {"show": lit("false")}}]}))

    def kpi_row(pid, items):
        n = len(items)
        kw = (W - (n - 1) * GAP) // n
        for i, it in enumerate(items):
            med, title = it[0], it[1]
            accent = it[2] if len(it) > 2 else CYAN
            disp_units = it[3] if len(it) > 3 else None
            x = MX + i * (kw + GAP)
            lbl_props = {"fontSize": lit("16D"), "color": color(accent)}
            if disp_units:
                lbl_props["labelDisplayUnits"] = lit(disp_units)
            q = {"queryState": {"Values": {"projections": [pmed(med)]}}}
            emit(pid, visual("card", x, Y_KPI, kw, H_KPI, 10 + i, q,
                             objects={"categoryLabels": [{"properties": {"show": lit("false")}}],
                                      "labels": [{"properties": lbl_props}]},
                             extra=ttl_box(title, size="8.5D")))
            emit(pid, {
                "$schema": SC_VIS, "name": rid(), "position": pos(x + 8, Y_KPI + 1, kw - 16, 3, 50 + i),
                "visual": {
                    "visualType": "textbox",
                    "objects": {"general": [{"properties": {"paragraphs": [{"textRuns": [{"value": " "}]}]}}]},
                    "visualContainerObjects": {"background": [{"properties": {"show": lit("true"), "color": color(accent)}}],
                                               "border": [{"properties": {"show": lit("false")}}]},
                    "drillFilterOtherVisuals": True,
                },
            })

    # =================================================================
    # PÁGINA 1: RESUMEN EJECUTIVO DE ADOPCIÓN (y duplicado prefiltrado Ene 26 en --modo-capturas)
    # =================================================================
    resumen_targets = [(P1, None)] + ([(P1_ENE, "Ene 26")] if modo_capturas else [])
    for target_pid, mes_def in resumen_targets:
        slicer(target_pid, MX, 152, "dim_empresa", "ola_migracion", "Etapa migración", 1)
        slicer(target_pid, MX + 162, 178, "dim_empresa", "empresa_nombre", "Empresa / Dominio", 2)
        slicer(target_pid, MX + 350, 140, "dim_area", "area", "Área", 3)
        slicer(target_pid, MX + 500, 122, "dim_calendario", "mes_corto", "Mes de corte", 4, default_val=mes_def)
        ctx_card(target_pid, MX + 632, W - 632, "Mensaje Resumen", "10D")

        kpi_row(target_pid, [
            ("Usuarios Vigentes", "Usuarios vigentes", TEXT_PRI),
            ("% Adopcion Global", "Adopción global (vigentes)", CYAN),
            ("% Adopcion Teams", "Adopción Teams (suite)", SKY),
            ("% Adopcion OneDrive", "Adopción OneDrive (suite)", VIOLET),
            ("% Sitios SP Activos", "Sitios SharePoint activos", AMBER),
            ("Ahorro Anual USD", "Ahorro anual en licencias", EMERALD, "1D"),
        ])

        # Izquierda: Curva de adopcion de 12 meses (Teams, OneDrive, SharePoint, Global)
        q = {
            "queryState": {
                "Category": {"projections": [pcol("dim_calendario", "mes_corto", "Mes", True)]},
                "Y": {"projections": [
                    pmed("% Adopcion Global", "Global (vigentes)"),
                    pmed("% Adopcion Teams", "Teams (suite)"),
                    pmed("% Adopcion OneDrive", "OneDrive (suite)"),
                    pmed("% Sitios SP Activos", "SharePoint (sitios)"),
                ]},
            },
            "sortDefinition": {"sort": [{"field": fcol("dim_calendario", "mes_num"), "direction": "Ascending"}]},
        }
        emit(target_pid, visual("lineChart", MX, Y_BODY, 646, 450, 20, q,
                        objects={
                            "legend": [{"properties": {"show": lit("true"), "position": lit("'Top'"), "labelColor": color("#CBD5E1")}}],
                            "categoryAxis": [{"properties": {"fontSize": lit("8.5D"), "labelColor": color("#CBD5E1")}}],
                            "valueAxis": [{"properties": {"labelColor": color(TEXT_SEC), "gridlineColor": color(GRID)}}],
                            "lineStyles": [{"properties": {"strokeWidth": lit("3D")}}],
                            "dataPoint": [
                                {"properties": {"fill": color(CYAN)}, "selector": {"metadata": "_Medidas.% Adopcion Global"}},
                                {"properties": {"fill": color(SKY)}, "selector": {"metadata": "_Medidas.% Adopcion Teams"}},
                                {"properties": {"fill": color(VIOLET)}, "selector": {"metadata": "_Medidas.% Adopcion OneDrive"}},
                                {"properties": {"fill": color(AMBER)}, "selector": {"metadata": "_Medidas.% Sitios SP Activos"}},
                            ],
                        },
                        extra=ttl_box("Curva de adopción post-migración (12 meses · 3 etapas)",
                                      "Progreso tras unificar 15 dominios en un solo tenant · Base justa por tipo de plan")))

        # Derecha: Ranking de las 15 empresas / dominios (15 filas exactas, cero scroll vertical ni horizontal)
        q = {
            "queryState": {"Values": {"projections": [
                pcol("dim_empresa", "empresa_nombre", "Empresa"),
                pcol("dim_empresa", "ola_migracion", "Etapa"),
                pmed("Usuarios Vigentes", "Vig."),
                pmed("% Adopcion Global", "Adop."),
                pmed("Barra Adopcion", "Nivel"),
                pmed("% Adopcion Teams", "Teams"),
                pmed("% Adopcion OneDrive", "OneDrive"),
            ]}},
            "sortDefinition": {"sort": [{"field": fmed("% Adopcion Global"), "direction": "Descending"}]},
        }
        t_emp = tabla_estilo(
            "8.5D",
            extra_values=[{"properties": {"fontColor": color(CYAN)}, "selector": {"metadata": "_Medidas.Barra Adopcion"}}],
            row_pad="2.5D",
            col_widths=[
                ("dim_empresa.empresa_nombre", 136),
                ("dim_empresa.ola_migracion", 60),
                ("_Medidas.Usuarios Vigentes", 52),
                ("_Medidas.% Adopcion Global", 62),
                ("_Medidas.Barra Adopcion", 88),
                ("_Medidas.% Adopcion Teams", 70),
                ("_Medidas.% Adopcion OneDrive", 74),
            ],
        )
        emit(target_pid, visual("tableEx", MX + 658, Y_BODY, W - 658, 450, 21, q, objects=t_emp,
                        extra=ttl_box("Adopción por empresa / dominio (último corte)",
                                      "Ordenado de mayor a menor · Identifica empresas del grupo para capacitación")))

        emit(target_pid, {
            "$schema": SC_VIS, "name": rid(), "position": pos(MX, 684, W, 28, 30),
            "visual": {
                "visualType": "textbox",
                "objects": {"general": [{"properties": {"paragraphs": [
                    parrafo("Nota: Las tarjetas y tablas muestran la foto del último corte seleccionado (sin sumar usuarios repetidos entre meses). Teams y OneDrive se miden sobre usuarios con suite colaborativa (excluye Solo correo web).", False, "8pt", TEXT_SEC),
                ]}}]},
                "visualContainerObjects": {"background": [{"properties": {"show": lit("false")}}], "border": [{"properties": {"show": lit("false")}}]},
                "drillFilterOtherVisuals": True,
            },
        })

    # =================================================================
    # PÁGINA 2: COLABORACIÓN (TEAMS Y SHAREPOINT POR ÁREA)
    # =================================================================
    slicer(P2, MX, 152, "dim_empresa", "ola_migracion", "Etapa migración", 1)
    slicer(P2, MX + 162, 178, "dim_empresa", "empresa_nombre", "Empresa / Dominio", 2)
    slicer(P2, MX + 350, 140, "dim_area", "area", "Área", 3)
    slicer(P2, MX + 500, 122, "dim_calendario", "mes_corto", "Mes de corte", 4)
    ctx_card(P2, MX + 632, W - 632, "Mensaje Colaboracion", "10D")

    kpi_row(P2, [
        ("Usuarios Activos Teams", "Activos Teams (corte)", SKY),
        ("Mensajes Canales Teams", "Mensajes en canales", BLUE),
        ("Chats Privados Teams", "Chats privados 1-a-1", TEXT_PRI),
        ("% Madurez Canales", "% Madurez en canales", AMBER),
        ("Sitios SharePoint Activos", "Sitios SharePoint activos", CYAN),
    ])

    # Top-Left: Combo madurez colaborativa en Teams (Columnas = Canales, Linea = % Madurez)
    q = {
        "queryState": {
            "Category": {"projections": [pcol("dim_calendario", "mes_corto", "Mes", True)]},
            "Y": {"projections": [pmed("Mensajes Canales Teams", "Mensajes en canales")]},
            "Y2": {"projections": [pmed("% Madurez Canales", "% Madurez canales")]},
        },
        "sortDefinition": {"sort": [{"field": fcol("dim_calendario", "mes_num"), "direction": "Ascending"}]},
    }
    emit(P2, visual("lineClusteredColumnComboChart", MX, Y_BODY, 618, 232, 20, q,
                    objects={
                        "legend": [{"properties": {"show": lit("true"), "position": lit("'Top'"), "labelColor": color("#CBD5E1")}}],
                        "categoryAxis": [{"properties": {"fontSize": lit("8D"), "labelColor": color("#CBD5E1")}}],
                        "valueAxis": [{"properties": {"labelColor": color(TEXT_SEC), "gridlineColor": color(GRID)}}],
                        "lineStyles": [{"properties": {"strokeWidth": lit("3D")}}],
                    },
                    extra=ttl_box("Madurez colaborativa en Teams (12 meses)",
                                  "Columnas azules = mensajes en canales · Línea ámbar = % sobre total de mensajes")))

    # Top-Right: Tabla actividad Teams por empresa
    q = {
        "queryState": {"Values": {"projections": [
            pcol("dim_empresa", "empresa_nombre", "Empresa"),
            pmed("Usuarios Activos Teams", "Activos"),
            pmed("% Adopcion Teams", "% Teams"),
            pmed("Mensajes Canales Teams", "Canales"),
            pmed("% Madurez Canales", "% Madurez"),
            pmed("Reuniones Teams", "Reuniones"),
            pmed("Llamadas Teams", "Llamadas"),
        ]}},
        "sortDefinition": {"sort": [{"field": fmed("Mensajes Canales Teams"), "direction": "Descending"}]},
    }
    t_teams = tabla_estilo(
        "8.5D",
        row_pad="2.5D",
        col_widths=[
            ("dim_empresa.empresa_nombre", 134),
            ("_Medidas.Usuarios Activos Teams", 64),
            ("_Medidas.% Adopcion Teams", 68),
            ("_Medidas.Mensajes Canales Teams", 74),
            ("_Medidas.% Madurez Canales", 82),
            ("_Medidas.Reuniones Teams", 76),
            ("_Medidas.Llamadas Teams", 70),
        ],
    )
    emit(P2, visual("tableEx", MX + 630, Y_BODY, 618, 232, 21, q, objects=t_teams,
                    extra=ttl_box("Actividad en Microsoft Teams por empresa (corte)",
                                  "Ordenado por volumen de mensajes en canales colaborativos")))

    # Bottom-Left: Almacenamiento SharePoint (GB) por area (Canales de Teams vs. Proyectos)
    def pt_tipo_sitio(val, col_hex):
        return {
            "properties": {"fill": color(col_hex)},
            "selector": {"data": [{"scopeId": {"Comparison": {
                "ComparisonKind": 0,
                "Left": fcol("fact_sharepoint", "tipo_sitio"),
                "Right": {"Literal": {"Value": f"'{val}'"}},
            }}}]},
        }

    q = {
        "queryState": {
            "Category": {"projections": [pcol("dim_area", "area", "Área", True)]},
            "Series": {"projections": [pcol("fact_sharepoint", "tipo_sitio", "Tipo de espacio")]},
            "Y": {"projections": [pmed("GB SharePoint", "GB usados")]},
            "Tooltips": {"projections": [
                pmed("Sitios SharePoint Total", "Sitios totales"),
                pmed("Sitios SharePoint Activos", "Sitios activos"),
                pmed("% Sitios SP Activos", "% Sitios activos"),
            ]},
        },
        "sortDefinition": {"sort": [{"field": fmed("GB SharePoint"), "direction": "Descending"}]},
    }
    emit(P2, visual("barChart", MX, Y_BODY + 244, 618, 240, 22, q,
                    objects={
                        "legend": [{"properties": {"show": lit("true"), "position": lit("'Top'"), "labelColor": color("#CBD5E1"), "fontSize": lit("8D")}}],
                        "dataPoint": [pt_tipo_sitio("Canal de Área (Teams)", SKY), pt_tipo_sitio("Proyecto", VIOLET)],
                        "labels": [{"properties": {"show": lit("true"), "fontSize": lit("8D"), "color": color("#FFFFFF")}}],
                        "valueAxis": [{"properties": {"show": lit("true"), "fontSize": lit("8D"), "labelColor": color(TEXT_SEC), "gridlineColor": color(GRID)}}],
                        "categoryAxis": [{"properties": {"fontSize": lit("8D"), "labelColor": color("#CBD5E1")}}],
                    },
                    extra=ttl_box("SharePoint (GB) por área: Canales Teams vs. Proyectos",
                                  "Espacios documentales de áreas en Teams y sitios dedicados a proyectos (escala en GB)")))

    # Bottom-Right: Alerta de comparticion externa en SharePoint por empresa
    q = {
        "queryState": {
            "Category": {"projections": [pcol("dim_empresa", "empresa_nombre", "Empresa", True)]},
            "Y": {"projections": [pmed("Archivos Externos SP", "Archivos externos")]},
        },
        "sortDefinition": {"sort": [{"field": fmed("Archivos Externos SP"), "direction": "Descending"}]},
    }
    emit(P2, visual("clusteredBarChart", MX + 630, Y_BODY + 244, 618, 240, 23, q,
                    objects={
                        "dataPoint": [{"properties": {"fill": color(AMBER)}}],
                        "labels": [{"properties": {"show": lit("true"), "fontSize": lit("8D"), "color": color("#E2E8F0")}}],
                        "valueAxis": [{"properties": {"show": lit("false")}}],
                        "categoryAxis": [{"properties": {"fontSize": lit("8D"), "labelColor": color("#CBD5E1")}}],
                    },
                    extra=ttl_box("Gobierno SharePoint: archivos compartidos externamente",
                                  "Foco de revisión de permisos para seguridad de la información")))

    # =================================================================
    # PÁGINA 3: RESPALDO EN NUBE (ONEDRIVE) Y CONTROL DE LICENCIAS
    # =================================================================
    slicer(P3, MX, 152, "dim_empresa", "ola_migracion", "Etapa migración", 1)
    slicer(P3, MX + 162, 178, "dim_empresa", "empresa_nombre", "Empresa / Dominio", 2)
    slicer(P3, MX + 350, 135, "dim_area", "area", "Área", 3)
    slicer(P3, MX + 495, 195, "dim_usuario", "licencia_sku", "Tipo de licencia", 4)
    ctx_card(P3, MX + 700, W - 700, "Mensaje FinOps", "10D")

    kpi_row(P3, [
        ("TB OneDrive", "Almacenamiento OneDrive", SKY),
        ("% Archivos Activos OD", "% Archivos activos (30d)", CYAN),
        ("E3 Subutilizadas", "Licencias E5/E3 subutil. (>60d)", AMBER),
        ("Ahorro Mensual USD", "Ahorro potencial / mes", EMERALD),
        ("Ahorro Anual USD", "Ahorro potencial / año", EMERALD, "1D"),
    ])

    # Top-Left: Matriz de respaldo OneDrive por Etapa (Scatter Plot)
    def pt_etapa(val, col_hex):
        return {
            "properties": {"fill": color(col_hex)},
            "selector": {"data": [{"scopeId": {"Comparison": {
                "ComparisonKind": 0,
                "Left": fcol("dim_empresa", "ola_migracion"),
                "Right": {"Literal": {"Value": f"'{val}'"}},
            }}}]},
        }

    q = {
        "queryState": {
            "Category": {"projections": [pcol("dim_empresa", "empresa_nombre", "Empresa", True)]},
            "Series": {"projections": [pcol("dim_empresa", "ola_migracion", "Etapa")]},
            "X": {"projections": [pmed("% Adopcion OneDrive", "% Adopción OneDrive")]},
            "Y": {"projections": [pmed("GB OneDrive", "GB usados")]},
            "Tooltips": {"projections": [pmed("Usuarios Suite Colab", "Con suite"), pmed("% Archivos Activos OD", "% Activos")]},
        }
    }
    emit(P3, visual("scatterChart", MX, Y_BODY, 640, 232, 20, q,
                    objects={
                        "legend": [{"properties": {"show": lit("true"), "position": lit("'Top'"), "labelColor": color("#CBD5E1"), "fontSize": lit("8D")}}],
                        "categoryLabels": [{"properties": {"show": lit("false")}}],
                        "dataPoint": [pt_etapa("Etapa 1", CYAN), pt_etapa("Etapa 2", SKY), pt_etapa("Etapa 3", AMBER)],
                        "categoryAxis": [{"properties": {"showAxisTitle": lit("true"), "labelColor": color("#CBD5E1"), "titleColor": color(TEXT_SEC), "gridlineColor": color(GRID)}}],
                        "valueAxis": [{"properties": {"showAxisTitle": lit("true"), "labelColor": color("#CBD5E1"), "titleColor": color(TEXT_SEC), "gridlineColor": color(GRID)}}],
                    },
                    extra=ttl_box("Respaldo en nube: Adopción OneDrive vs. GB usados",
                                  "Color = etapa de migración · Base: usuarios con suite colaborativa (excluye Solo correo)")))

    # Top-Right: Licencias vigentes por tipo de plan (4 planes reales)
    q = {
        "queryState": {
            "Category": {"projections": [pcol("dim_usuario", "licencia_sku", "Plan de licencia", True)]},
            "Y": {"projections": [pmed("Usuarios Vigentes", "Licencias vigentes")]},
            "Tooltips": {"projections": [pmed("Costo Mensual Licencias", "Gasto / mes"), pmed("E3 Subutilizadas", "Subutilizadas"), pmed("Ahorro Mensual USD", "Ahorro / mes")]},
        },
        "sortDefinition": {"sort": [{"field": fmed("Usuarios Vigentes"), "direction": "Descending"}]},
    }
    emit(P3, visual("clusteredBarChart", MX + 652, Y_BODY, W - 652, 232, 21, q,
                    objects={
                        "dataPoint": [{"properties": {"fill": color(CYAN)}}],
                        "labels": [{"properties": {"show": lit("true"), "fontSize": lit("8.5D"), "color": color("#E2E8F0")}}],
                        "valueAxis": [{"properties": {"show": lit("false")}}],
                        "categoryAxis": [{"properties": {"fontSize": lit("8.5D"), "labelColor": color("#CBD5E1")}}],
                    },
                    extra=ttl_box("Licencias vigentes por tipo de plan (corte)",
                                  "Distribución real: Estándar E3, Básica web E1, Solo correo y Premium E5 + Power BI")))

    # Bottom-Full: Tabla detallada de respaldo y optimizacion de licencias por empresa
    q = {
        "queryState": {"Values": {"projections": [
            pcol("dim_empresa", "empresa_nombre", "Empresa"),
            pcol("dim_empresa", "dominio", "Dominio (.example)"),
            pcol("dim_empresa", "ola_migracion", "Etapa"),
            pmed("Usuarios Vigentes", "Vigentes"),
            pmed("% Adopcion OneDrive", "% OneDrive"),
            pmed("GB OneDrive", "GB OneDrive"),
            pmed("% Archivos Activos OD", "% Arch. activos"),
            pmed("Costo Mensual Licencias", "Gasto / mes"),
            pmed("E3 Subutilizadas", "E5/E3 subutil."),
            pmed("Ahorro Mensual USD", "Ahorro / mes"),
            pmed("Ahorro Anual USD", "Ahorro / año"),
        ]}},
        "sortDefinition": {"sort": [{"field": fmed("Ahorro Mensual USD"), "direction": "Descending"}]},
    }
    t_lic = tabla_estilo(
        "8.5D",
        row_pad="2.5D",
        col_widths=[
            ("dim_empresa.empresa_nombre", 150),
            ("dim_empresa.dominio", 200),
            ("dim_empresa.ola_migracion", 74),
            ("_Medidas.Usuarios Vigentes", 80),
            ("_Medidas.% Adopcion OneDrive", 94),
            ("_Medidas.GB OneDrive", 98),
            ("_Medidas.% Archivos Activos OD", 110),
            ("_Medidas.Costo Mensual Licencias", 96),
            ("_Medidas.E3 Subutilizadas", 104),
            ("_Medidas.Ahorro Mensual USD", 94),
            ("_Medidas.Ahorro Anual USD", 92),
        ],
    )
    emit(P3, visual("tableEx", MX, Y_BODY + 244, W, 240, 22, q, objects=t_lic,
                    extra=ttl_box("Plan de respaldo y optimización de licencias por empresa (último corte)",
                                  "Precios públicos de referencia: M365 E5 + Power BI ($57), M365 E3 ($36), O365 E1 ($10), Exchange P1 Solo correo ($4)")))

    # =================================================================
    # PÁGINA 4: GOBIERNO, CALIDAD DE DATOS Y EVOLUCIÓN TÉCNICA
    # =================================================================
    ctx_card(P4, MX, W, "Mensaje Gobierno")

    kpi_row(P4, [
        ("Controles QA", "Controles de calidad", EMERALD),
        ("Dominios Unificados", "Dominios unificados", CYAN),
        ("Cuentas Borradas con Datos", "Retirados con datos", AMBER),
        ("GB en Cuentas Borradas", "GB en cuentas retiradas", AMBER),
        ("Sitios Huerfanos SP", "Sitios sin uso (>90d)", CORAL),
        ("Archivos Externos SP", "Archivos externos SP", SKY),
    ])

    # Top-Full: Evolucion mensual de riesgos de gobierno (Externos SP + E5/E3 Subutilizadas con eje derecho)
    q = {
        "queryState": {
            "Category": {"projections": [pcol("dim_calendario", "mes_corto", "Mes", True)]},
            "Y": {"projections": [pmed("Archivos Externos SP", "Archivos externos SharePoint")]},
            "Y2": {"projections": [pmed("E3 Subutilizadas", "Licencias E5/E3 subutilizadas (>60d)")]},
        },
        "sortDefinition": {"sort": [{"field": fcol("dim_calendario", "mes_num"), "direction": "Ascending"}]},
    }
    emit(P4, visual("lineClusteredColumnComboChart", MX, Y_BODY, W, 232, 20, q,
                    objects={
                        "legend": [{"properties": {"show": lit("true"), "position": lit("'Top'"), "labelColor": color("#CBD5E1")}}],
                        "categoryAxis": [{"properties": {"fontSize": lit("8.5D"), "labelColor": color("#CBD5E1")}}],
                        "valueAxis": [{"properties": {
                            "labelColor": color(TEXT_SEC),
                            "gridlineColor": color(GRID),
                            "secShow": lit("true"),
                            "secLabelColor": color(AMBER),
                            "secTitleColor": color(AMBER),
                        }}],
                        "lineStyles": [{"properties": {"strokeWidth": lit("3D")}}],
                    },
                    extra=ttl_box("Evolución de riesgos de gobierno M365 (12 meses)",
                                  "Columnas azules (eje izq.) = archivos compartidos externamente · Línea ámbar (eje der.) = licencias E5/E3 subutilizadas")))

    # Bottom-Left: Historia y evolucion de arquitectura (Excel/CSV Manual -> Graph API)
    emit(P4, {
        "$schema": SC_VIS, "name": rid(), "position": pos(MX, Y_BODY + 244, 618, 240, 21),
        "visual": {
            "visualType": "textbox",
            "objects": {"general": [{"properties": {"paragraphs": [
                parrafo("De Excel y CSV manuales a proceso automático con Graph API", True, "11pt", CYAN),
                parrafo("• Origen real: migración progresiva en 3 meses (+1.600 usuarios, 15 dominios) con coexistencia y reglas de correo entre servidores legados y el tenant.", False, "9pt", TEXT_PRI),
                parrafo("• Licenciamiento justo a tiempo: cada licencia se asigna y factura el día de migración (Ene: 605 · Feb: 1.200 · Mar: 1.650), evitando gasto en coexistencia.", False, "9pt", TEXT_PRI),
                parrafo("• Organización por áreas: canales de Teams respaldados en SharePoint para archivos de área y sitios de proyectos, con 4 planes de licencia.", False, "9pt", TEXT_PRI),
                parrafo("• Evolución técnica: de control en Excel y CSV manuales a extracción automática vía Microsoft Graph API (Reports.Read.All) y cortes mensuales propios.", False, "9pt", TEXT_PRI),
                parrafo("• Modelo en estrella (dim_area conformada): foto al último corte sin duplicar usuarios entre meses y denominador justo (excluye Solo correo en Teams/OD).", False, "9pt", TEXT_PRI),
            ]}}]},
            "visualContainerObjects": CAJA,
            "drillFilterOtherVisuals": True,
        },
    })

    # Bottom-Right: Calidad de datos y privacidad
    emit(P4, {
        "$schema": SC_VIS, "name": rid(), "position": pos(MX + 630, Y_BODY + 244, 618, 240, 22),
        "visual": {
            "visualType": "textbox",
            "objects": {"general": [{"properties": {"paragraphs": [
                parrafo("Privacidad por diseño y controles de calidad (29 / 29)", True, "11pt", EMERALD),
                parrafo("• 100% datos sintéticos reproducibles (semilla fija): Grupo Empresarial Vértice, 15 dominios .example (RFC 2606) y 8 áreas corporativas.", False, "9pt", TEXT_PRI),
                parrafo("• Esquema oficial Microsoft Graph (getOneDriveUsageAccountDetail, getTeamsUserActivityUserDetail, getSharePointSiteUsageDetail).", False, "9pt", TEXT_PRI),
                parrafo("• Validaciones automáticas (qa_m365.py): 0 llaves huérfanas, 0 duplicados, Solo correo con 0 uso en OneDrive/Teams y espacio usado <= cuota.", False, "9pt", TEXT_PRI),
                parrafo("• Conciliación de licencias: optimización E5 (Power BI) y E3 + cuentas retiradas que siguen facturando, cuadrado al dólar entre detalle y resumen.", False, "9pt", TEXT_PRI),
                parrafo("• Gobierno accionable: detecta cuentas retiradas (Is Deleted = 1) con datos retenidos y sitios de proyectos sin uso > 90 días para archivado.", False, "9pt", TEXT_PRI),
            ]}}]},
            "visualContainerObjects": CAJA,
            "drillFilterOtherVisuals": True,
        },
    })

    write_json(BASE / f"{NAME}.pbip", {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/pbip/pbipProperties/1.0.0/schema.json",
        "version": "1.0",
        "artifacts": [{"report": {"path": f"{NAME}.Report"}}],
        "settings": {"enableAutoRecovery": True},
    })


if __name__ == "__main__":
    modo_cap = "--modo-capturas" in sys.argv
    ruta_arg = None
    if "--ruta-datos" in sys.argv:
        ruta_arg = sys.argv[sys.argv.index("--ruta-datos") + 1]
    build_semantic_model(ruta_datos=ruta_arg)
    build_report(modo_capturas=modo_cap)
    print(f"OK ({'5 paginas para capturas' if modo_cap else '4 paginas estandar'}) ->", BASE / f"{NAME}.pbip")
