"""Genera datos 100% sinteticos y reproducibles para el proyecto:
Adopcion, Respaldo y Gobierno de Microsoft 365 (Grupo Empresarial Vertice).

Sigue el esquema oficial de Microsoft Graph Reports API:
  - getOneDriveUsageAccountDetail (misma estructura oficial del reporte CSV)
  - getTeamsUserActivityUserDetail
  - getSharePointSiteUsageDetail (respaldando canales de Teams por area y proyectos)
  - getOffice365ActiveUserDetail + catalogo de 4 planes reales de licencias y 8 areas

Simula 12 meses post-migracion de 1.650 usuarios, 15 dominios unificados
en un solo tenant (3 etapas de migracion) y 8 areas corporativas.
Semilla fija -> 100% reproducible.

Uso (desde Dashboard/Adopcion M365):
    python -I scripts/generar_datos_sinteticos_m365.py
"""
import csv
import datetime as dt
import math
import random
from pathlib import Path

SEED = 202603
BASE = Path(__file__).resolve().parent.parent
OUT = BASE / "Datos"
OUT.mkdir(parents=True, exist_ok=True)

rng = random.Random(SEED)

# 15 empresas/dominios ficticios (.example reservado por RFC 2606)
EMPRESAS = [
    ("EMP-01", "Vértice Holding",      "holding.vertice.example",      "Etapa 1", "Corporativo",  120, 0.92),
    ("EMP-02", "Vértice Finanzas",     "finanzas.vertice.example",     "Etapa 1", "Corporativo",  110, 0.90),
    ("EMP-03", "Vértice Tecnología",   "ti.vertice.example",           "Etapa 1", "Corporativo",   85, 0.96),
    ("EMP-04", "Vértice Comercial",    "comercial.vertice.example",    "Etapa 1", "Comercial",    140, 0.86),
    ("EMP-05", "Vértice Alimentos",    "alimentos.vertice.example",    "Etapa 1", "Industrial",   150, 0.84),
    ("EMP-06", "Vértice Logística",    "logistica.vertice.example",    "Etapa 2", "Operaciones",  135, 0.78),
    ("EMP-07", "Vértice Nutrición",    "nutricion.vertice.example",    "Etapa 2", "Industrial",   130, 0.80),
    ("EMP-08", "Vértice Distribución", "distribucion.vertice.example", "Etapa 2", "Comercial",    125, 0.76),
    ("EMP-09", "Vértice Caribe",       "caribe.vertice.example",       "Etapa 2", "Regional",     105, 0.74),
    ("EMP-10", "Vértice Pacífico",     "pacifico.vertice.example",     "Etapa 2", "Regional",     100, 0.77),
    ("EMP-11", "Vértice Centro",       "centro.vertice.example",       "Etapa 3", "Regional",     110, 0.68),
    ("EMP-12", "Vértice Occidente",    "occidente.vertice.example",    "Etapa 3", "Regional",      95, 0.65),
    ("EMP-13", "Vértice Agro",         "agro.vertice.example",         "Etapa 3", "Campo",        100, 0.60),
    ("EMP-14", "Vértice Empaques",     "empaques.vertice.example",     "Etapa 3", "Industrial",    80, 0.64),
    ("EMP-15", "Vértice Servicios",    "servicios.vertice.example",    "Etapa 3", "Operaciones",   65, 0.71),
]
assert sum(e[5] for e in EMPRESAS) == 1650

# 8 areas conformadas (conectan usuarios y sitios SharePoint de canales Teams/Proyectos)
AREAS_SPEC = [
    ("AR-01", "TI & Datos",      "Tecnología",     1.10),
    ("AR-02", "Finanzas",        "Administrativa", 1.05),
    ("AR-03", "Comercial",       "Comercial",      1.02),
    ("AR-04", "Talento Humano",  "Administrativa", 1.00),
    ("AR-05", "Calidad",         "Técnica",        0.97),
    ("AR-06", "Logística",       "Operativa",      0.92),
    ("AR-07", "Operaciones",     "Operativa",      0.88),
    ("AR-08", "Producción",      "Operativa",      0.84),
]
AREAS = [a[1] for a in AREAS_SPEC]
AREA_FACTOR = {a[1]: a[3] for a in AREAS_SPEC}
AREA_PERFIL = {a[1]: a[2] for a in AREAS_SPEC}

# 4 planes reales Microsoft 365 (tenant > 1.600 usuarios: Enterprise + Solo correo web)
# (nombre_plan, costo_mensual_usd, tiene_suite_colab, orden)
LIC_E5 = "Premium + Power BI (M365 E5)"
LIC_E3 = "Estándar escritorio (M365 E3)"
LIC_E1 = "Básica web (O365 E1)"
LIC_EX = "Solo correo web (Exchange P1)"

SKUS = {
    LIC_E5: (57.0, 1),
    LIC_E3: (36.0, 1),
    LIC_E1: (10.0, 1),
    LIC_EX: (4.0,  0),
}

# 12 cortes mensuales (Ene a Dic 2026)
MESES = [
    (m, dt.date(2026, m, [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][m - 1]))
    for m in range(1, 13)
]
MES_NOMBRES = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]


def clamp(v, lo, hi):
    return max(lo, min(hi, v))


def curva_etapa(etapa, mes):
    """Curva S realista de adopcion segun la etapa de migracion (3 meses: Ene, Feb, Mar)."""
    inicio = {"Etapa 1": 1, "Etapa 2": 2, "Etapa 3": 3}[etapa]
    t = mes - inicio
    if t < 0:
        return 0.0
    return clamp(0.28 + 0.72 / (1.0 + math.exp(-0.55 * (t - 2.3))), 0.25, 1.0)


MES_MIGRACION = {"Etapa 1": 1, "Etapa 2": 2, "Etapa 3": 3}


# 1. Dimensiones: dim_empresa, dim_area, dim_calendario
dim_empresa = []
for eid, nom, dom, etapa, seg, n_usr, mad in EMPRESAS:
    dim_empresa.append({
        "empresa_id": eid,
        "empresa_nombre": nom,
        "dominio": dom,
        "ola_migracion": etapa,
        "segmento": seg,
        "usuarios_plan": n_usr,
    })

dim_area = []
for aid, anom, perf, fac in AREAS_SPEC:
    dim_area.append({
        "area_id": aid,
        "area": anom,
        "perfil_area": perf,
    })

dim_calendario = []
for m, fecha in MESES:
    dim_calendario.append({
        "report_refresh_date": fecha.isoformat(),
        "mes_num": m,
        "anio_mes": f"2026-{m:02d}",
        "mes_corto": f"{MES_NOMBRES[m - 1]} 26",
        "trimestre": f"2026-T{(m - 1) // 3 + 1}",
    })

# 2. dim_usuario (1.650 usuarios ficticios con 4 planes reales segun segmento y area)
dim_usuario = []
u_seq = 1
for eid, nom, dom, etapa, seg, n_usr, mad in EMPRESAS:
    for _ in range(n_usr):
        ukey = f"USR-{u_seq:04d}"
        area = rng.choice(AREAS)
        perf_a = AREA_PERFIL[area]
        r = rng.random()

        # Asignacion realista de los 4 planes segun segmento y perfil del area
        if perf_a in ("Tecnología", "Administrativa") or seg == "Corporativo":
            if r < 0.18:
                sku = LIC_E5
            elif r < 0.72:
                sku = LIC_E3
            elif r < 0.94:
                sku = LIC_E1
            else:
                sku = LIC_EX
        elif perf_a in ("Comercial", "Técnica"):
            if r < 0.10:
                sku = LIC_E5
            elif r < 0.56:
                sku = LIC_E3
            elif r < 0.86:
                sku = LIC_E1
            else:
                sku = LIC_EX
        else:
            # Operativa (Produccion, Operaciones, Logistica) -> mayor peso de Solo correo web y Basica web
            if r < 0.04:
                sku = LIC_E5
            elif r < 0.24:
                sku = LIC_E3
            elif r < 0.58:
                sku = LIC_E1
            else:
                sku = LIC_EX

        costo_sku, tiene_colab = SKUS[sku]

        # Propension intrinseca de adopcion ajustada por empresa y area
        propension = clamp(rng.gauss(mad * AREA_FACTOR[area], 0.16), 0.10, 0.99)
        # ~3.6% cuentas retiradas a mitad de anio (para caso de gobierno: Is Deleted con almacenamiento)
        mes_retiro = rng.randint(4, 11) if rng.random() < 0.036 else 99
        # Licencias Premium/Estandar subutilizadas (objetivo de optimizacion de licencias)
        subutil_e5 = (sku == LIC_E5) and (rng.random() < 0.18) and (mes_retiro == 99)
        subutil_e3 = (sku == LIC_E3) and (rng.random() < 0.13) and (mes_retiro == 99)

        dim_usuario.append({
            "user_key": ukey,
            "owner_principal_name": f"usuario{u_seq:04d}@{dom}",
            "empresa_id": eid,
            "area": area,
            "licencia_sku": sku,
            "costo_mensual_usd": costo_sku,
            "tiene_suite_colab": tiene_colab,
            "ola_migracion": etapa,
            "_prop": propension,
            "_mes_retiro": mes_retiro,
            "_subutil_e5": subutil_e5,
            "_subutil_e3": subutil_e3,
            "_files_od": rng.randint(18, 240) if tiene_colab else 0,
            "_gb_od": round(rng.uniform(0.5, 9.5), 3) if tiene_colab else 0.0,
            "_racha_inact": 0,
        })
        u_seq += 1

# 3. Sitios SharePoint (120 sitios: canales permanentes de Teams por area + sitios de proyectos)
sitios = []
s_seq = 1
for eid, nom, dom, etapa, seg, n_usr, mad in EMPRESAS:
    # 5 canales de area (Teams -> SharePoint) + 3 sitios de proyectos por empresa = 120 sitios exactos
    areas_emp = AREAS[:]
    rng.shuffle(areas_emp)
    for idx in range(8):
        area_s = areas_emp[idx]
        es_proyecto = idx >= 5
        tipo_s = "Proyecto" if es_proyecto else "Canal de Área (Teams)"
        # Proyectos finalizados tienen mayor probabilidad de quedar sin uso >90 dias
        huerf_prob = 0.28 if es_proyecto else 0.06
        ext_prob = 0.28 if es_proyecto else 0.18
        sitios.append({
            "site_id": f"SP-{s_seq:03d}",
            "empresa_id": eid,
            "area": area_s,
            "tipo_sitio": tipo_s,
            "etapa": etapa,
            "mad": clamp(mad * AREA_FACTOR[area_s], 0.45, 0.98),
            "huerfano_base": rng.random() < huerf_prob,
            "externo_base": rng.random() < ext_prob,
            "files": rng.randint(120, 1900) if not es_proyecto else rng.randint(60, 950),
            "gb": rng.uniform(2.5, 46.0) if not es_proyecto else rng.uniform(1.0, 24.0),
        })
        s_seq += 1
assert len(sitios) == 120

# 4. Generar hechos mensuales (OneDrive, Teams, SharePoint, Licencias, Gobierno)
fact_onedrive = []
fact_teams = []
fact_sharepoint = []
fact_licencias = []
resumen_gobierno = []

GB_1024 = 1024 ** 3
ALLOC_BYTES = 1024 * GB_1024  # 1 TB estandar por usuario con OneDrive

for m, fecha in MESES:
    f_str = fecha.isoformat()
    gov_borradas_con_datos = 0
    gov_gb_borradas = 0.0
    gov_subutil = 0
    gov_ahorro_mes = 0.0
    gov_sp_huerfanos = 0
    gov_sp_externos = 0

    for u in dim_usuario:
        # Migracion progresiva (3 meses) + licenciamiento justo a tiempo:
        # Antes del mes de migracion de su etapa, el usuario coexiste en su servidor legado ($0 en tenant).
        if m < MES_MIGRACION[u["ola_migracion"]]:
            continue
        c_et = curva_etapa(u["ola_migracion"], m)
        is_del = m >= u["_mes_retiro"]
        tiene_colab = u["tiene_suite_colab"]

        # Caso 1: Usuario retirado (is_deleted = 1)
        if is_del:
            if tiene_colab and not (m >= u["_mes_retiro"] + 3 and rng.random() < 0.45):
                gb_usado = u["_gb_od"]
                f_cnt = u["_files_od"]
                gov_borradas_con_datos += 1
                gov_gb_borradas += gb_usado
            else:
                gb_usado = 0.0
                f_cnt = 0

            last_act = (dt.date(2026, max(1, u["_mes_retiro"] - 1), 15)).isoformat()
            fact_onedrive.append({
                "report_refresh_date": f_str,
                "user_key": u["user_key"],
                "is_deleted": 1,
                "last_activity_date": last_act,
                "file_count": f_cnt,
                "active_file_count": 0,
                "storage_used_bytes": int(round(gb_usado * GB_1024)),
                "storage_allocated_bytes": ALLOC_BYTES if tiene_colab else 0,
                "storage_used_gb": round(gb_usado, 3),
                "activo_30d": 0,
            })
            fact_teams.append({
                "report_refresh_date": f_str,
                "user_key": u["user_key"],
                "team_chat_messages": 0,
                "private_chat_messages": 0,
                "calls": 0,
                "meetings": 0,
                "activo_30d": 0,
            })
            # Cuenta retirada que conserva licencia activa temporalmente -> ahorro 100% al liberarla
            ahorro_del = u["costo_mensual_usd"] if (m < u["_mes_retiro"] + 2) else 0.0
            if ahorro_del > 0:
                gov_ahorro_mes += ahorro_del
            fact_licencias.append({
                "report_refresh_date": f_str,
                "user_key": u["user_key"],
                "licencia_sku": u["licencia_sku"],
                "tiene_suite_colab": tiene_colab,
                "costo_mensual_usd": u["costo_mensual_usd"] if ahorro_del > 0 else 0.0,
                "is_deleted": 1,
                "activo_global_30d": 0,
                "inactivo_60d": 1,
                "candidato_optimizacion": 1 if ahorro_del > 0 else 0,
                "ahorro_potencial_usd": ahorro_del,
            })
            continue

        # Caso 2: Usuario vigente con Solo correo web (Exchange P1 -> sin Teams ni OneDrive)
        if not tiene_colab:
            p_mail = clamp(0.60 + 0.34 * c_et * u["_prop"], 0.40, 0.96)
            act_mail = 1 if rng.random() < p_mail else 0
            if act_mail:
                u["_racha_inact"] = 0
                dias_inact = rng.randint(0, 22)
            else:
                u["_racha_inact"] += 1
                dias_inact = min(180, u["_racha_inact"] * 30 + rng.randint(1, 15))
            inact_60 = 1 if u["_racha_inact"] >= 2 else 0
            last_act = (fecha - dt.timedelta(days=dias_inact)).isoformat()

            fact_onedrive.append({
                "report_refresh_date": f_str,
                "user_key": u["user_key"],
                "is_deleted": 0,
                "last_activity_date": last_act,
                "file_count": 0,
                "active_file_count": 0,
                "storage_used_bytes": 0,
                "storage_allocated_bytes": 0,
                "storage_used_gb": 0.0,
                "activo_30d": 0,
            })
            fact_teams.append({
                "report_refresh_date": f_str,
                "user_key": u["user_key"],
                "team_chat_messages": 0,
                "private_chat_messages": 0,
                "calls": 0,
                "meetings": 0,
                "activo_30d": 0,
            })
            fact_licencias.append({
                "report_refresh_date": f_str,
                "user_key": u["user_key"],
                "licencia_sku": u["licencia_sku"],
                "tiene_suite_colab": 0,
                "costo_mensual_usd": u["costo_mensual_usd"],
                "is_deleted": 0,
                "activo_global_30d": act_mail,
                "inactivo_60d": inact_60,
                "candidato_optimizacion": 0,
                "ahorro_potencial_usd": 0.0,
            })
            continue

        # Caso 3: Usuario vigente con suite colaborativa (E1, E3 o E5)
        p_base = u["_prop"] * c_et
        if u["_subutil_e3"] or u["_subutil_e5"]:
            # Usuario con E3/E5 que casi no usa herramientas avanzadas (mejora leve hacia fin de anio)
            p_teams = 0.09 if m <= 9 else 0.14
            p_od = 0.07 if m <= 9 else 0.11
        else:
            p_teams = clamp(p_base * 1.05, 0.06, 0.98)
            p_od = clamp(p_base * 0.91, 0.05, 0.95)

        act_teams = 1 if rng.random() < p_teams else 0
        act_od = 1 if rng.random() < p_od else 0

        if act_od:
            u["_files_od"] += rng.randint(10, 80)
            u["_gb_od"] = clamp(u["_gb_od"] + rng.uniform(0.45, 3.6), 0.1, 880.0)
            a_cnt = max(1, min(u["_files_od"], int(u["_files_od"] * rng.uniform(0.18, 0.58))))
            dias_inact = rng.randint(0, 26)
        else:
            a_cnt = 0
            dias_inact = min(180, (u["_racha_inact"] + 1) * 30 + rng.randint(1, 15))
        f_cnt = u["_files_od"]
        gb_usado = round(u["_gb_od"], 3)

        if act_teams:
            ratio_canal = clamp(0.14 + 0.033 * m + rng.uniform(-0.04, 0.05), 0.08, 0.56)
            tot_msgs = rng.randint(28, 310)
            team_msgs = int(round(tot_msgs * ratio_canal))
            priv_msgs = tot_msgs - team_msgs
            calls = rng.randint(2, 24)
            meetings = rng.randint(3, 34)
        else:
            team_msgs = priv_msgs = calls = meetings = 0

        act_global = 1 if (act_teams or act_od) else 0
        if act_global:
            u["_racha_inact"] = 0
        else:
            u["_racha_inact"] += 1

        inact_60 = 1 if u["_racha_inact"] >= 2 else 0

        # Optimizacion de licencias:
        # - E5 ($57) inactiva >= 60d -> ajuste a E3 ($36, ahorra $21) o E1 ($10, ahorra $47 si >= 90d)
        # - E3 ($36) inactiva >= 60d -> ajuste a E1 ($10, ahorra $26) o liberar ($36 si >= 90d)
        if u["licencia_sku"] == LIC_E5 and inact_60:
            cand = 1
            ahorro = 47.0 if u["_racha_inact"] >= 3 else 21.0
            gov_subutil += 1
            gov_ahorro_mes += ahorro
        elif u["licencia_sku"] == LIC_E3 and inact_60:
            cand = 1
            ahorro = 36.0 if u["_racha_inact"] >= 3 else 26.0
            gov_subutil += 1
            gov_ahorro_mes += ahorro
        else:
            cand = 0
            ahorro = 0.0

        last_act = (fecha - dt.timedelta(days=dias_inact)).isoformat()
        fact_onedrive.append({
            "report_refresh_date": f_str,
            "user_key": u["user_key"],
            "is_deleted": 0,
            "last_activity_date": last_act,
            "file_count": f_cnt,
            "active_file_count": a_cnt,
            "storage_used_bytes": int(round(gb_usado * GB_1024)),
            "storage_allocated_bytes": ALLOC_BYTES,
            "storage_used_gb": round(gb_usado, 3),
            "activo_30d": act_od,
        })
        fact_teams.append({
            "report_refresh_date": f_str,
            "user_key": u["user_key"],
            "team_chat_messages": team_msgs,
            "private_chat_messages": priv_msgs,
            "calls": calls,
            "meetings": meetings,
            "activo_30d": act_teams,
        })
        fact_licencias.append({
            "report_refresh_date": f_str,
            "user_key": u["user_key"],
            "licencia_sku": u["licencia_sku"],
            "tiene_suite_colab": 1,
            "costo_mensual_usd": u["costo_mensual_usd"],
            "is_deleted": 0,
            "activo_global_30d": act_global,
            "inactivo_60d": inact_60,
            "candidato_optimizacion": cand,
            "ahorro_potencial_usd": ahorro,
        })

    # SharePoint por sitio (respaldando canales de Teams por area y proyectos; nacen al migrar su etapa)
    for s in sitios:
        if m < MES_MIGRACION[s["etapa"]]:
            continue
        c_et = curva_etapa(s["etapa"], m)
        p_sp = clamp(s["mad"] * c_et * (0.32 if s["huerfano_base"] else 1.0), 0.08, 0.96)
        act_sp = 1 if rng.random() < p_sp else 0
        if act_sp:
            s["files"] += rng.randint(15, 145)
            s["gb"] = clamp(s["gb"] + rng.uniform(0.6, 4.8), 0.5, 450.0)
            a_files = max(1, min(s["files"], int(s["files"] * rng.uniform(0.14, 0.46))))
            pviews = rng.randint(40, 620)
            vpages = rng.randint(5, 45)
            huerf = 0
        else:
            a_files = 0
            pviews = rng.randint(0, 8)
            vpages = 0 if pviews == 0 else rng.randint(1, 3)
            huerf = 1 if (s["huerfano_base"] and m >= 4) else 0

        if s["externo_base"]:
            factor_gov = 1.0 if m <= 8 else max(0.35, 1.0 - 0.16 * (m - 8))
            ext_files = int(round(rng.randint(12, 85) * factor_gov))
        else:
            ext_files = rng.randint(0, 3) if act_sp else 0

        if huerf:
            gov_sp_huerfanos += 1
        gov_sp_externos += ext_files

        fact_sharepoint.append({
            "report_refresh_date": f_str,
            "site_id": s["site_id"],
            "empresa_id": s["empresa_id"],
            "area": s["area"],
            "tipo_sitio": s["tipo_sitio"],
            "file_count": s["files"],
            "active_file_count": a_files,
            "page_views": pviews,
            "visited_page_count": vpages,
            "storage_used_gb": round(s["gb"], 2),
            "external_sharing_files": ext_files,
            "activo_30d": act_sp,
            "huerfano_90d": huerf,
        })

    resumen_gobierno.append({
        "report_refresh_date": f_str,
        "cuentas_borradas_con_datos": gov_borradas_con_datos,
        "gb_retenidos_borradas": round(gov_gb_borradas, 1),
        "licencias_e3_subutilizadas": gov_subutil,
        "ahorro_mensual_usd": round(gov_ahorro_mes, 2),
        "sitios_huerfanos_90d": gov_sp_huerfanos,
        "archivos_compartidos_externos": gov_sp_externos,
    })

# Limpiar claves privadas de dim_usuario antes de exportar
dim_usuario_out = [
    {k: v for k, v in u.items() if not k.startswith("_")}
    for u in dim_usuario
]


def guardar(nombre, filas):
    cols = list(filas[0].keys())
    p = OUT / nombre
    with open(p, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=cols)
        w.writeheader()
        w.writerows(filas)
    print(f"  {nombre:28s} {len(filas):6d} filas  {p.stat().st_size / 1024:7.1f} KB")


print("Generando dataset sintetico Grupo Empresarial Vertice (4 planes + dim_area + sitios Teams/Proyectos)...")
guardar("dim_empresa.csv", dim_empresa)
guardar("dim_area.csv", dim_area)
guardar("dim_calendario.csv", dim_calendario)
guardar("dim_usuario.csv", dim_usuario_out)
guardar("fact_onedrive.csv", fact_onedrive)
guardar("fact_teams.csv", fact_teams)
guardar("fact_sharepoint.csv", fact_sharepoint)
guardar("fact_licencias_finops.csv", fact_licencias)
guardar("resumen_gobierno_mes.csv", resumen_gobierno)
print("OK.")
