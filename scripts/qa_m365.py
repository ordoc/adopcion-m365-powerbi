"""Suite de validacion y calidad de datos (Data QA) para Adopcion M365.

Verifica integridad referencial (incluida dimension conformada dim_area),
grano unico, reglas de negocio de los 4 planes de licencias (incluido Solo correo web),
sitios SharePoint (Canales Teams vs Proyectos) y privacidad estricta RFC 2606 (.example).

Uso (desde Dashboard/Adopcion M365):
    python -I scripts/qa_m365.py
"""
import re
import sys
from pathlib import Path
import pandas as pd

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

BASE = Path(__file__).resolve().parent.parent
DAT = BASE / "Datos"

checks = []


def check(name, ok, detail=""):
    checks.append((name, bool(ok), detail))
    print(f"{'PASS' if ok else 'FAIL'} | {name}" + (f" | {detail}" if detail else ""))


emp = pd.read_csv(DAT / "dim_empresa.csv")
area = pd.read_csv(DAT / "dim_area.csv")
cal = pd.read_csv(DAT / "dim_calendario.csv")
usr = pd.read_csv(DAT / "dim_usuario.csv")
od = pd.read_csv(DAT / "fact_onedrive.csv")
tm = pd.read_csv(DAT / "fact_teams.csv")
sp = pd.read_csv(DAT / "fact_sharepoint.csv")
lic = pd.read_csv(DAT / "fact_licencias_finops.csv")
gov = pd.read_csv(DAT / "resumen_gobierno_mes.csv")

# 1. Reconciliacion de dimensiones
check("D1 exactamente 15 empresas/dominios unificados", len(emp) == 15 and emp["dominio"].nunique() == 15)
check("D2 exactamente 1.650 usuarios unicos", len(usr) == 1650 and usr["user_key"].nunique() == 1650)
check("D3 suma de usuarios_plan en empresas = 1.650", int(emp["usuarios_plan"].sum()) == 1650)
check("D4 exactamente 12 cortes mensuales (2026)", len(cal) == 12 and cal["report_refresh_date"].nunique() == 12)
check("D5 exactamente 8 areas conformadas", len(area) == 8 and area["area"].nunique() == 8)
check("D6 exactamente 4 tipos reales de licencia M365", usr["licencia_sku"].nunique() == 4)

# 2. Integridad referencial (cero huerfanos)
check("IR1 todos los usuarios pertenecen a una empresa valida", set(usr["empresa_id"]).issubset(set(emp["empresa_id"])))
check("IR2 fact_onedrive sin usuarios ni fechas huerfanas",
      set(od["user_key"]).issubset(set(usr["user_key"])) and set(od["report_refresh_date"]).issubset(set(cal["report_refresh_date"])))
check("IR3 fact_teams sin usuarios ni fechas huerfanas",
      set(tm["user_key"]).issubset(set(usr["user_key"])) and set(tm["report_refresh_date"]).issubset(set(cal["report_refresh_date"])))
check("IR4 fact_sharepoint sin empresas ni fechas huerfanas",
      set(sp["empresa_id"]).issubset(set(emp["empresa_id"])) and set(sp["report_refresh_date"]).issubset(set(cal["report_refresh_date"])))
check("IR5 fact_licencias_finops sin usuarios ni fechas huerfanas",
      set(lic["user_key"]).issubset(set(usr["user_key"])) and set(lic["report_refresh_date"]).issubset(set(cal["report_refresh_date"])))
check("IR6 areas validas en dim_usuario y fact_sharepoint (dimension conformada)",
      set(usr["area"]).issubset(set(area["area"])) and set(sp["area"]).issubset(set(area["area"])))

# 3. Grano unico (sin duplicados por llave; migracion progresiva 3 meses: 605*12 + 595*11 + 450*10 = 18.305)
ESP_USR_ROWS = 605 * 12 + 595 * 11 + 450 * 10
ESP_SP_ROWS = 40 * 12 + 40 * 11 + 40 * 10
check("G1 grano unico fact_onedrive (fecha, user_key)", len(od) == ESP_USR_ROWS and not od.duplicated(["report_refresh_date", "user_key"]).any())
check("G2 grano unico fact_teams (fecha, user_key)", len(tm) == ESP_USR_ROWS and not tm.duplicated(["report_refresh_date", "user_key"]).any())
check("G3 grano unico fact_licencias (fecha, user_key)", len(lic) == ESP_USR_ROWS and not lic.duplicated(["report_refresh_date", "user_key"]).any())
check("G4 grano unico fact_sharepoint (fecha, site_id)", len(sp) == ESP_SP_ROWS and not sp.duplicated(["report_refresh_date", "site_id"]).any())

# 4. Invariantes de negocio Microsoft 365
check("N1 OneDrive: active_file_count <= file_count siempre", bool((od["active_file_count"] <= od["file_count"]).all()))
check("N2 OneDrive: storage_used_bytes <= storage_allocated_bytes", bool((od["storage_used_bytes"] <= od["storage_allocated_bytes"]).all()))
check("N3 OneDrive: cuentas retiradas nunca marcadas activas", bool((od.loc[od["is_deleted"] == 1, "activo_30d"] == 0).all()))
check("N4 SharePoint: active_file_count <= file_count siempre", bool((sp["active_file_count"] <= sp["file_count"]).all()))
check("N5 Teams: sin metricas negativas", bool((tm[["team_chat_messages", "private_chat_messages", "calls", "meetings"]] >= 0).all().all()))
check("N6 Licencias: ahorro_potencial_usd <= costo_mensual_usd", bool((lic["ahorro_potencial_usd"] <= lic["costo_mensual_usd"]).all()))
check("N7 Licencias: ahorro mensual en resumen_gobierno = suma en fact_licencias",
      bool(((lic.groupby("report_refresh_date")["ahorro_potencial_usd"].sum().round(2).values
             - gov.sort_values("report_refresh_date")["ahorro_mensual_usd"].round(2).values).__abs__() < 0.01).all()))

solo_correo_keys = set(usr.loc[usr["tiene_suite_colab"] == 0, "user_key"])
od_sc = od[od["user_key"].isin(solo_correo_keys)]
tm_sc = tm[tm["user_key"].isin(solo_correo_keys)]
check("N8 Solo correo web (Exchange P1): cero uso en OneDrive y Teams",
      bool((od_sc["storage_used_bytes"] == 0).all() and (od_sc["activo_30d"] == 0).all() and (tm_sc["activo_30d"] == 0).all()))

check("N9 SharePoint clasificado en Canal de Area (Teams) y Proyecto",
      set(sp["tipo_sitio"].unique()) == {"Canal de Área (Teams)", "Proyecto"})

# N10 Migracion progresiva 3 meses + licenciamiento al migrar (Ene=605, Feb=1200, Mar=1650)
cnt_mes = lic.groupby("report_refresh_date")["user_key"].count().to_dict()
check("N10 Migracion progresiva 3 meses (Ene=605, Feb=1.200, Mar=1.650, $0 antes de migrar)",
      cnt_mes.get("2026-01-31") == 605 and cnt_mes.get("2026-02-28") == 1200 and cnt_mes.get("2026-03-31") == 1650,
      f"Ene={cnt_mes.get('2026-01-31')}, Feb={cnt_mes.get('2026-02-28')}, Mar={cnt_mes.get('2026-03-31')}")

# 5. Coherencia de tendencia post-migracion (Mes 12 > Mes 1)
ult, pri = cal["report_refresh_date"].max(), cal["report_refresh_date"].min()
ad_m1 = lic.loc[(lic["report_refresh_date"] == pri) & (lic["is_deleted"] == 0), "activo_global_30d"].mean()
ad_m12 = lic.loc[(lic["report_refresh_date"] == ult) & (lic["is_deleted"] == 0), "activo_global_30d"].mean()
check("T1 adopcion global crece de Mes 1 a Mes 12", ad_m12 > ad_m1 + 0.15, f"{ad_m1:.1%} -> {ad_m12:.1%}")

# 6. Privacidad: validacion estricta RFC 2606 (.example) sin dominios comerciales reales
DOMINIO_COMERCIAL = re.compile(r"@[a-z0-9.-]+\.(com|co|net|org|edu|gov)\b", re.I)
leaks = []
for f in DAT.glob("*.csv"):
    txt = f.read_text(encoding="utf-8", errors="replace")
    if DOMINIO_COMERCIAL.search(txt):
        leaks.append(f.name)
check("P1 privacidad: cero correos o dominios comerciales reales en CSV", len(leaks) == 0, str(leaks) if leaks else "limpio")
check("P2 privacidad: todos los dominios y UPN usan TLD reservado .example",
      bool(emp["dominio"].str.endswith(".example").all() and usr["owner_principal_name"].str.endswith(".example").all()))

ok_n = sum(1 for _, o, _ in checks if o)
print(f"\nRESUMEN QA: {ok_n}/{len(checks)} controles superados")

# Cifras clave del ultimo corte
lic_u = lic[(lic["report_refresh_date"] == ult) & (lic["is_deleted"] == 0)]
lic_colab = lic_u[lic_u["tiene_suite_colab"] == 1]
od_u = od[(od["report_refresh_date"] == ult) & (od["is_deleted"] == 0)]
tm_u = tm[(tm["report_refresh_date"] == ult)]
sp_u = sp[(sp["report_refresh_date"] == ult)]
gov_u = gov[gov["report_refresh_date"] == ult].iloc[0]

print(f"\nUltimo corte ({ult}):")
print(f"  Usuarios vigentes: {len(lic_u)} (Suite colaborativa: {len(lic_colab)} | Solo correo web: {len(lic_u) - len(lic_colab)})")
print(f"  Adopcion global (vigentes): {lic_u['activo_global_30d'].mean():.1%}")
print(f"  Adopcion Teams (sobre suite colab.): {tm_u['activo_30d'].sum()/len(lic_colab):.1%} ({int(tm_u['activo_30d'].sum())} activos)")
print(f"  Adopcion OneDrive (sobre suite colab.): {od_u['activo_30d'].sum()/len(lic_colab):.1%} ({int(od_u['activo_30d'].sum())} activos)")
print(f"  Sitios SP activos: {sp_u['activo_30d'].mean():.1%} ({int(sp_u['activo_30d'].sum())}/{len(sp_u)})")
print(f"  Almacenamiento OneDrive: {od[od['report_refresh_date']==ult]['storage_used_gb'].sum()/1024:.2f} TB | % arch. activos: {od_u['active_file_count'].sum()/od_u['file_count'].sum():.1%}")
print(f"  Gasto mensual licencias: ${lic[lic['report_refresh_date']==ult]['costo_mensual_usd'].sum():,.0f}")
print(f"  Ahorro mensual: ${gov_u['ahorro_mensual_usd']:,.0f} (${gov_u['ahorro_mensual_usd']*12:,.0f}/anio) | E5/E3 subutilizadas: {int(gov_u['licencias_e3_subutilizadas'])}")
print(f"  Cuentas retiradas con datos: {int(gov_u['cuentas_borradas_con_datos'])} ({gov_u['gb_retenidos_borradas']:.1f} GB) | Sitios sin uso (>90d): {int(gov_u['sitios_huerfanos_90d'])} | Externos: {int(gov_u['archivos_compartidos_externos'])}")
print("\nLicencias vigentes por plan:")
print(lic_u.groupby("licencia_sku").agg(usuarios=("user_key", "count"), gasto_mes=("costo_mensual_usd", "sum"), subutil=("candidato_optimizacion", "sum"), ahorro_mes=("ahorro_potencial_usd", "sum")).sort_values("usuarios", ascending=False).to_string())
print("\nSharePoint por tipo de sitio (dic 2026):")
print(sp_u.groupby("tipo_sitio").agg(sitios=("site_id", "count"), activos=("activo_30d", "sum"), sin_uso_90d=("huerfano_90d", "sum"), gb=("storage_used_gb", "sum")).to_string())
sys.exit(0 if ok_n == len(checks) else 1)
