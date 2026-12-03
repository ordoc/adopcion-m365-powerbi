# Guía de implementación: conectar tu propio tenant de Microsoft 365

Esta guía documenta el procedimiento paso a paso para extraer reportes reales de usabilidad desde **Microsoft Graph Reports API** y adaptarlos al modelo semántico de Power BI incluido en este repositorio.

---

## 1. Arquitectura y consideraciones de Microsoft Graph

Microsoft 365 expone los mismos reportes de uso del Centro de Administración mediante cuatro endpoints oficiales de solo lectura en Microsoft Graph (`v1.0`):

| Reporte | Endpoint oficial de Microsoft Graph | Qué entrega |
|---|---|---|
| **OneDrive** | `/reports/getOneDriveUsageAccountDetail(period='D30')` | Espacio usado, cuota, archivos totales/activos, última actividad y cuentas eliminadas (`Is Deleted`). |
| **Teams** | `/reports/getTeamsUserActivityUserDetail(period='D30')` | Mensajes en canales, chats privados, llamadas, reuniones y última actividad por usuario. |
| **SharePoint** | `/reports/getSharePointSiteUsageDetail(period='D30')` | Espacio usado, archivos totales/activos, páginas visitadas y archivos compartidos externamente por sitio. |
| **Usuarios activos** | `/reports/getOffice365ActiveUserDetail(period='D30')` | Estado de licencias asignadas y fechas de última actividad por servicio. |

**Dos limitaciones oficiales importantes a tener en cuenta:**
1. **Desfase de 24 a 48 horas:** Microsoft consolida telemetría de uso con un retraso normal de 1 a 2 días. Si un tenant es nuevo o acaba de activar una licencia, las columnas de actividad pueden aparecer en `0` durante las primeras 48 horas, aunque la descarga del CSV sí funciona de inmediato.
2. **Ventana máxima de 180 días (`D7`, `D30`, `D90`, `D180`):** Graph no almacena históricos multi-año. Para construir series de 12 meses o más debes ejecutar la extracción de forma periódica (diaria o mensual) y acumular cada corte por fecha (`Report Refresh Date`).

---

## 2. Configurar el acceso en Microsoft Entra ID (solo lectura)

Requiere una cuenta con rol de **Administrador Global** (o Administrador de Aplicaciones + consentimiento de administrador) en el tenant a medir.

### 2.1 Registrar la aplicación
1. Ingresa a [entra.microsoft.com](https://entra.microsoft.com).
2. Ve a **Aplicaciones → Registros de aplicaciones** (*App registrations*) → **Nuevo registro**.
   - **Nombre:** `m365-usage-reports-reader` (o el nombre estándar de tu organización).
   - **Tipos de cuenta admitidos:** *Solo cuentas de este directorio organizativo (inquilino único)*.
   - **URI de redirección:** vacío.
   - Haz clic en **Registrar**.
3. En **Información general** (*Overview*) copia:
   - **Id. de directorio (inquilino)** → `M365_TENANT_ID`
   - **Id. de aplicación (cliente)** → `M365_CLIENT_ID`

### 2.2 Asignar el permiso `Reports.Read.All`
1. Dentro de la aplicación, entra a **Permisos de API** (*API permissions*) → **Agregar un permiso** → **Microsoft Graph**.
2. Selecciona **Permisos de aplicación** (*Application permissions*) — no uses permisos *Delegados* para ejecución desatendida.
3. Busca y marca **`Reports.Read.All`** → **Agregar permisos**.
4. Haz clic en **Conceder consentimiento de administrador** (*Grant admin consent*) y confirma **Sí**. Verifica que el estado muestre la marca verde de aprobado.

### 2.3 Generar un secreto de cliente (o certificado en producción)
1. Ve a **Certificados y secretos** → **Secretos de cliente** → **Nuevo secreto de cliente**.
2. Define una descripción y una vigencia corta (ej. 90 o 180 días) → **Agregar**.
3. Copia inmediatamente la columna **Valor** (*Value*, no el Secret ID) → `M365_CLIENT_SECRET`.

> **Seguridad:** nunca guardes el secreto dentro de scripts, archivos `.tmdl` ni repositorios Git. Para pruebas locales usa variables de sesión; en producción usa **Azure Key Vault**, **Managed Identity** o certificados X.509.

---

## 3. Configuración de nombres visibles vs. anonimizados en M365

Por defecto, Microsoft 365 **oculta (hashea)** los nombres de usuarios, grupos y URLs de SharePoint en todos los reportes de Graph API (devuelve cadenas alfanuméricas en lugar del correo o sitio).

- **Si deseas mantener privacidad estricta:** déjalo activado; el modelo igual funciona mientras cruces por identificador anónimo.
- **Si necesitas cruzar por dominio, empresa o área:** entra a [admin.microsoft.com](https://admin.microsoft.com) → **Configuración → Configuración de la organización → Servicios → Informes** y desmarca *"Mostrar nombres ocultos de usuarios, grupos y sitios en todos los informes"*. El cambio suele reflejarse en minutos.

---

## 4. Ejecutar la extracción de prueba

### 4.1 Instalar dependencias
```powershell
pip install msal requests
```

### 4.2 Definir variables de sesión y ejecutar
```powershell
$env:M365_TENANT_ID     = "TU-TENANT-ID"
$env:M365_CLIENT_ID     = "TU-CLIENT-ID"
$env:M365_CLIENT_SECRET = "TU-CLIENT-SECRET"

# Extraer los 4 reportes (guarda en Datos_reales/YYYY-MM-DD/, carpeta ignorada por .gitignore)
python scripts/extraer_m365_graph_referencia.py --periodo D30 --salida ./Datos_reales
```

Si tu tenant solo tiene licencias parciales (por ejemplo, únicamente Teams), el script maneja errores por endpoint sin detenerse, o puedes consultar un subconjunto explícito:

```powershell
python scripts/extraer_m365_graph_referencia.py --periodo D30 --solo teams_activity active_users
```

### 4.3 Automatizar cortes históricos
Programa la ejecución del script al cierre de cada mes (o diariamente) mediante:
- **Windows:** Programador de tareas (*Task Scheduler*) leyendo secretos desde Credential Manager / Key Vault.
- **Azure / Microsoft Fabric:** Azure Functions, Azure Data Factory o Fabric Notebook escribiendo directamente en OneLake / Data Lake.

---

## 5. Adaptar tus CSV reales al modelo semántico de Power BI

El modelo semántico (`Adopcion M365.SemanticModel`) está desacoplado de la fuente: consume **9 tablas CSV estandarizadas** desde el parámetro Power Query `RutaDatos`. Para reutilizar el tablero completo con los datos de tu organización, solo necesitas transformar los CSV descargados de Graph en esas 9 tablas (en Python, SQL o Power Query).

### 5.1 Mapeo de columnas (Graph API → Modelo semántico)

| Tabla del modelo | Origen en Graph / Catálogo interno | Columnas clave requeridas |
|---|---|---|
| `dim_empresa.csv` | Catálogo propio de dominios/empresas | `empresa_id`, `empresa_nombre`, `dominio`, `ola_migracion` (etapa), `segmento`, `usuarios_plan` |
| `dim_area.csv` | Catálogo propio de áreas | `area_id`, `area`, `perfil_area` |
| `dim_calendario.csv` | Fechas únicas de `Report Refresh Date` | `report_refresh_date`, `mes_num`, `anio_mes`, `mes_corto`, `trimestre` |
| `dim_usuario.csv` | Entra ID (`GET /users`) + `active_users` | `user_key`, `owner_principal_name`, `empresa_id`, `area`, `licencia_sku`, `costo_mensual_usd`, `tiene_suite_colab`, `ola_migracion` |
| `fact_onedrive.csv` | `getOneDriveUsageAccountDetail` | `report_refresh_date`, `user_key`, `is_deleted` (`Is Deleted`), `last_activity_date`, `file_count`, `active_file_count`, `storage_used_bytes`, `storage_allocated_bytes`, `storage_used_gb`, `activo_30d` |
| `fact_teams.csv` | `getTeamsUserActivityUserDetail` | `report_refresh_date`, `user_key`, `team_chat_messages`, `private_chat_messages`, `calls`, `meetings`, `activo_30d` |
| `fact_sharepoint.csv` | `getSharePointSiteUsageDetail` + mapa de sitios | `report_refresh_date`, `site_id`, `empresa_id`, `area`, `tipo_sitio` (`Canal de Área (Teams)` o `Proyecto`), `file_count`, `active_file_count`, `page_views`, `visited_page_count`, `storage_used_gb`, `external_sharing_files`, `activo_30d`, `huerfano_90d` |
| `fact_licencias_finops.csv` | Cruce de `dim_usuario` + actividad 30d/60d + precios | `report_refresh_date`, `user_key`, `licencia_sku`, `tiene_suite_colab`, `costo_mensual_usd`, `is_deleted`, `activo_global_30d`, `inactivo_60d`, `candidato_optimizacion`, `ahorro_potencial_usd` |
| `resumen_gobierno_mes.csv` | Agregado mensual de control | `report_refresh_date`, `cuentas_borradas_con_datos`, `gb_retenidos_borradas`, `licencias_e3_subutilizadas`, `ahorro_mensual_usd`, `sitios_huerfanos_90d`, `archivos_compartidos_externos` |

### 5.2 Reglas de transformación recomendadas
- **Dominio → `empresa_id`:** extrae el dominio a partir del `User Principal Name` (`después de @`) y crúzalo contra `dim_empresa.csv`.
- **Área → `dim_area`:** obtén el atributo `department` desde Microsoft Entra ID (`GET /users?$select=userPrincipalName,department`) y normaliza los nombres hacia `dim_area.csv`.
- **Licencia y suite colaborativa (`tiene_suite_colab`):** marca `1` en planes que incluyen Teams y OneDrive (ej. E1, E3, E5, Business Basic/Standard/Premium) y `0` en licencias de solo correo web (ej. Exchange Online Plan 1) para no distorsionar los porcentajes de adopción.
- **Formato numérico:** exporta los CSV en UTF-8 separados por coma con punto decimal (`.`), ya que Power Query aplica `"en-US"` explícitamente en `Table.TransformColumnTypes` para evitar conflictos regionales.

### 5.3 Apuntar Power BI Desktop a tu carpeta de datos
1. Abre `Adopcion M365.pbip` en **Power BI Desktop**.
2. Ve a **Inicio → Transformar datos → Editar parámetros**.
3. Cambia el valor de **`RutaDatos`** por la ruta local donde guardaste tus 9 CSV transformados (ej. `C:\M365\Datos_produccion`).
4. Haz clic en **Aceptar → Aplicar cambios** y luego en **Actualizar**.

---

## 6. Referencia del modelo en estrella y medidas DAX

### 6.1 Relaciones (`10` tablas · `12` relaciones sin ambigüedad)
- `dim_empresa[empresa_id]` 1 → `*` `dim_usuario[empresa_id]`
- `dim_area[area]` 1 → `*` `dim_usuario[area]` *(dimensión conformada)*
- `dim_usuario[user_key]` 1 → `*` `fact_onedrive`, `fact_teams`, `fact_licencias_finops`
- `dim_empresa[empresa_id]` 1 → `*` `fact_sharepoint[empresa_id]`
- `dim_area[area]` 1 → `*` `fact_sharepoint[area]` *(permite filtrar sitios de Teams/Proyectos por área)*
- `dim_calendario[report_refresh_date]` 1 → `*` las 4 tablas de hechos y `resumen_gobierno_mes`

### 6.2 Patrón DAX clave (medidas semiaditivas y denominador justo)
Las métricas de usuarios, licencias y almacenamiento **no deben sumarse entre cortes mensuales**. Todas las medidas base fijan el último corte del contexto actual:

```dax
Usuarios Vigentes =
VAR ult = MAX(dim_calendario[report_refresh_date])
RETURN
CALCULATE(
    COUNTROWS(fact_licencias_finops),
    dim_calendario[report_refresh_date] = ult,
    fact_licencias_finops[is_deleted] = 0
)
```

Para evitar castigar la adopción de Teams y OneDrive con cuentas de solo correo web:

```dax
Usuarios Suite Colab =
VAR ult = MAX(dim_calendario[report_refresh_date])
RETURN
CALCULATE(
    COUNTROWS(fact_licencias_finops),
    dim_calendario[report_refresh_date] = ult,
    fact_licencias_finops[is_deleted] = 0,
    fact_licencias_finops[tiene_suite_colab] = 1
)

% Adopcion Teams = DIVIDE([Usuarios Activos Teams], [Usuarios Suite Colab])
% Adopcion OneDrive = DIVIDE([Usuarios Activos OneDrive], [Usuarios Suite Colab])
```

### 6.3 Catálogo de carpetas en `_Medidas` (`37` medidas)
- **`1 Resumen` (12):** `Usuarios Vigentes`, `Usuarios Suite Colab`, `Usuarios Activos Global`, `% Adopcion Global`, `Barra Adopcion`, `Usuarios Activos Teams`, `% Adopcion Teams`, `Usuarios Activos OneDrive`, `% Adopcion OneDrive`, `Sitios SharePoint Total`, `Sitios SharePoint Activos`, `% Sitios SP Activos`.
- **`2 Colaboracion` (8):** `Mensajes Canales Teams`, `Chats Privados Teams`, `Reuniones Teams`, `Llamadas Teams`, `% Madurez Canales`, `GB SharePoint`, `Archivos Externos SP`, `Sitios Huerfanos SP`.
- **`3 OneDrive y Licencias` (9):** `GB OneDrive`, `TB OneDrive`, `Archivos OneDrive`, `Archivos Activos OD`, `% Archivos Activos OD`, `Costo Mensual Licencias`, `E3 Subutilizadas`, `Ahorro Mensual USD`, `Ahorro Anual USD`.
- **`4 Gobierno y Calidad` (4):** `Cuentas Borradas con Datos`, `GB en Cuentas Borradas`, `Controles QA`, `Dominios Unificados`.
- **`5 Contexto` (4, ocultas):** textos dinámicos de cabecera por página.

---

## 7. Solución rápida a problemas comunes

| Síntoma | Causa más frecuente | Solución |
|---|---|---|
| `HTTP 403 Forbidden` al ejecutar el extractor | Falta consentimiento de administrador o se agregó permiso *Delegado* en lugar de *Aplicación*. | Verificar `Reports.Read.All` bajo **Permisos de aplicación** y hacer clic en **Conceder consentimiento de administrador**. |
| Correos y URLs salen como hashes (`9A7F...`) | Opción de privacidad por defecto de Microsoft 365 activada. | Desmarcar *Mostrar nombres ocultos* en `admin.microsoft.com → Configuración de la organización → Informes` (ver sección 3). |
| `0` filas o actividad en `0` en un tenant de prueba | Desfase de telemetría de 24–48 h o servicio sin licencia activa. | Esperar 24–48 h tras actividad real y usar `--solo` para consultar únicamente los servicios licenciados. |
| Error de tipos numéricos al actualizar en Power BI | Separador decimal regional (`,` vs `.`) en los CSV propios. | Exportar los CSV con separador `,` y punto decimal `.` (cultura `en-US` configurada en las particiones M). |
