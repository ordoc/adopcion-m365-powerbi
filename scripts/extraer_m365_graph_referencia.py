"""Extractor de referencia (solo lectura) para Microsoft Graph Reports API.

Automatiza la extraccion de reportes oficiales de uso de Microsoft 365
(OneDrive, Teams, SharePoint y usuarios activos) sin descargas manuales
desde el Centro de Administracion.

Requisitos en un tenant de Microsoft 365:
  1. App Registration en Microsoft Entra ID (https://entra.microsoft.com).
  2. Permiso de aplicacion (Application permission): Reports.Read.All
     con consentimiento de administrador (Admin consent) otorgado.
  3. Variables de entorno (nunca guardar secretos en codigo ni en Git):
       M365_TENANT_ID, M365_CLIENT_ID, M365_CLIENT_SECRET
  4. Desfase oficial de Microsoft 365: 24 a 48 horas.
     Graph solo retiene ventanas de D7..D180; ejecutar el script de forma
     programada y conservar cada corte permite construir historico propio.

Uso:
    pip install msal requests
    python scripts/extraer_m365_graph_referencia.py --periodo D30 --salida ./Datos_reales
"""
import argparse
import csv
import datetime as dt
import io
import os
import sys
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

ENDPOINTS = {
    "onedrive_usage":   "https://graph.microsoft.com/v1.0/reports/getOneDriveUsageAccountDetail(period='{period}')",
    "teams_activity":   "https://graph.microsoft.com/v1.0/reports/getTeamsUserActivityUserDetail(period='{period}')",
    "sharepoint_usage": "https://graph.microsoft.com/v1.0/reports/getSharePointSiteUsageDetail(period='{period}')",
    "active_users":     "https://graph.microsoft.com/v1.0/reports/getOffice365ActiveUserDetail(period='{period}')",
}


def obtener_token(tenant_id: str, client_id: str, client_secret: str) -> str:
    import msal  # import local para mantener el script ligero

    app = msal.ConfidentialClientApplication(
        client_id=client_id,
        authority=f"https://login.microsoftonline.com/{tenant_id}",
        client_credential=client_secret,
    )
    res = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
    if "access_token" not in res:
        raise RuntimeError(f"Error autenticando en Entra ID: {res.get('error_description')}")
    return res["access_token"]


def inspeccionar_csv(raw_bytes: bytes) -> tuple[int, list[str]]:
    """Cuenta filas de datos y devuelve encabezados sin imprimir PII."""
    texto = raw_bytes.decode("utf-8-sig", errors="replace")
    reader = csv.reader(io.StringIO(texto))
    headers = next(reader, [])
    filas = sum(1 for row in reader if any(cell.strip() for cell in row))
    return filas, headers


def descargar_reportes(token: str, period: str, out_dir: Path, seleccionados: list[str]) -> int:
    import requests

    hoy = dt.date.today().isoformat()
    corte_dir = out_dir / hoy
    corte_dir.mkdir(parents=True, exist_ok=True)
    headers = {"Authorization": f"Bearer {token}"}

    ok_count = 0
    for nombre in seleccionados:
        url = ENDPOINTS[nombre].format(period=period)
        try:
            r = requests.get(url, headers=headers, timeout=60, allow_redirects=True)
            r.raise_for_status()
            destino = corte_dir / f"{nombre}_{period}.csv"
            destino.write_bytes(r.content)
            filas, cols = inspeccionar_csv(r.content)
            ok_count += 1
            print(f"[OK]      {nombre:18s} -> {destino} ({len(r.content):,} bytes | {filas} filas | {len(cols)} columnas)")
        except requests.HTTPError as exc:
            code = exc.response.status_code if exc.response is not None else "?"
            print(f"[OMITIDO] {nombre:18s} -> HTTP {code} (verifica licencia activa o permiso Reports.Read.All)")
        except Exception as exc:
            print(f"[ERROR]   {nombre:18s} -> {exc}")

    print(f"\nResumen: {ok_count}/{len(seleccionados)} reportes descargados en {corte_dir}")
    return ok_count


def main():
    ap = argparse.ArgumentParser(description="Extractor de referencia contra Microsoft Graph Reports API")
    ap.add_argument("--periodo", choices=["D7", "D30", "D90", "D180"], default="D30", help="Ventana oficial de Graph")
    ap.add_argument("--salida", default="./Datos_reales", help="Carpeta destino (ignorada en .gitignore)")
    ap.add_argument(
        "--solo",
        nargs="+",
        choices=list(ENDPOINTS.keys()),
        default=list(ENDPOINTS.keys()),
        help="Subconjunto opcional de reportes a consultar",
    )
    args = ap.parse_args()

    tenant = os.environ.get("M365_TENANT_ID")
    client = os.environ.get("M365_CLIENT_ID")
    secret = os.environ.get("M365_CLIENT_SECRET")
    if not all([tenant, client, secret]):
        raise SystemExit(
            "Faltan variables de entorno: define M365_TENANT_ID, M365_CLIENT_ID y M365_CLIENT_SECRET."
        )

    token = obtener_token(tenant, client, secret)
    descargados = descargar_reportes(token, args.periodo, Path(args.salida), args.solo)
    sys.exit(0 if descargados > 0 else 1)


if __name__ == "__main__":
    main()
