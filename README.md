# Adopción, respaldo y gobierno de Microsoft 365 (Power BI + Graph API)

Plantilla reproducible en **Power BI (PBIP / TMDL / PBIR)** + **Python** para medir la adopción, colaboración, respaldo en nube, uso de licencias y riesgos de gobierno en un tenant de **Microsoft 365** (incluyendo escenarios multiempresa / multidominio).

El repositorio incluye:
- Un **modelo semántico en estrella** listo para abrir en Power BI Desktop (`10` tablas, `12` relaciones, `37` medidas DAX semiaditivas).
- Un **generador determinista de datos sintéticos** bajo el esquema oficial de **Microsoft Graph Reports API** para probar el tablero en minutos sin exponer información corporativa.
- Una **suite de 29 controles automáticos de calidad y privacidad** (`scripts/qa_m365.py`).
- Un **extractor de referencia de solo lectura** (`scripts/extraer_m365_graph_referencia.py`) y una [guía paso a paso para conectarlo a tu propio tenant](docs/GUIA_IMPLEMENTACION_TENANT.md).

---

## Vistas del tablero (datos sintéticos de demostración)

### 1. Resumen ejecutivo de adopción
Muestra usuarios vigentes, adopción global, adopción de Teams y OneDrive (calculada solo sobre usuarios con suite colaborativa), sitios SharePoint activos, ahorro anual recuperable, curva de 12 meses y ranking por empresa.
![Resumen ejecutivo — cierre de 12 meses](img/resumen.png)

### 2. Seguimiento de despliegue progresivo por etapas
Ejemplo con filtro `Mes de corte = Ene 26`: refleja un despliegue por etapas donde cada licencia se asigna y factura únicamente al migrar cada grupo de empresas, evitando distorsionar el denominador durante la coexistencia.
![Despliegue progresivo — corte inicial](img/arranque-ene26.png)

### 3. Colaboración: Teams y SharePoint por área (Canales vs. Proyectos)
Evalúa la madurez colaborativa en Teams (`mensajes en canales` frente a `chats privados 1-a-1`), actividad por empresa, almacenamiento en SharePoint por área diferenciando **Canales de Área (Teams)** y **Proyectos**, y archivos compartidos externamente.
![Colaboración — Teams y SharePoint por área](img/colaboracion.png)

### 4. Respaldo en OneDrive y control de licencias
Cruza adopción y almacenamiento en OneDrive con la distribución real de **4 planes de licenciamiento** (`Estándar escritorio E3`, `Básica web E1`, `Solo correo web Exchange P1` y `Premium + Power BI E5`) y cuantifica el ahorro recuperable en licencias subutilizadas (>60 días) y cuentas retiradas que siguen facturando.
![OneDrive y Licencias — 4 planes y optimización](img/onedrive-licencias.png)

### 5. Gobierno de riesgos y calidad de datos
Monitorea la evolución mensual de archivos externos y licencias subutilizadas en doble eje, cuentas retiradas que conservan almacenamiento, sitios sin uso (>90 días) y el resultado de los 29 controles automáticos.
![Gobierno y Calidad — riesgos y controles](img/gobierno-calidad.png)

---

## Inicio rápido (probar con los datos sintéticos incluidos)

Requisitos: **Power BI Desktop** (compatible con formato PBIP) y **Python 3.10+** (con `pandas` solo si deseas regenerar datos o correr QA).

1. Clona el repositorio:
   ```powershell
   git clone https://github.com/ordoc/adopcion-m365-powerbi.git
   cd adopcion-m365-powerbi
   ```
2. *(Opcional)* Ejecuta el generador, la suite de QA y actualiza la ruta local del proyecto Power BI automáticamente:
   ```powershell
   python scripts/generar_datos_sinteticos_m365.py
   python scripts/qa_m365.py
   python scripts/generar_powerbi_m365.py
   ```
3. Abre **`Adopcion M365.pbip`** en Power BI Desktop y haz clic en **Inicio → Actualizar**.
   *(Si no ejecutas Python, abre `Adopcion M365.pbip`, entra a **Transformar datos → Editar parámetros** y apunta `RutaDatos` a tu carpeta local `Datos`).*

---

## Conectar tu propio tenant de Microsoft 365

Para probar la extracción real contra **Microsoft Graph Reports API** (`Reports.Read.All`) y aplicar este mismo modelo semántico a los datos de tu organización, consulta la guía técnica completa:

👉 **[docs/GUIA_IMPLEMENTACION_TENANT.md](docs/GUIA_IMPLEMENTACION_TENANT.md)**

Incluye:
- Registro de aplicación en **Microsoft Entra ID** y configuración de permisos de solo lectura (`Reports.Read.All` + consentimiento de administrador).
- Cómo gestionar el ajuste de **nombres ocultos por defecto** en Microsoft 365 y el desfase de 24–48 h.
- Uso del script `scripts/extraer_m365_graph_referencia.py` (con soporte para tenants con licencias parciales mediante `--solo`).
- Tabla completa de mapeo entre los CSV de Graph API y las 9 tablas que consume el modelo semántico.
- Referencia técnica de relaciones y medidas DAX.

---

## Decisiones técnicas del modelo

- **Esquema estrella sin rutas ambiguas (`10` tablas · `12` relaciones):** `dim_area` actúa como dimensión conformada conectada tanto a `dim_usuario` como a `fact_sharepoint`, permitiendo filtrar por área de forma consistente en todo el reporte.
- **DAX semiaditivo:** tarjetas y tablas evalúan automáticamente el último corte en contexto (`MAX(dim_calendario[report_refresh_date])`) para no sumar usuarios, licencias ni almacenamiento entre meses.
- **Denominador justo por plan:** las cuentas de solo correo web (`tiene_suite_colab = 0`) se contabilizan en *Usuarios vigentes*, pero se excluyen del denominador de `% Adopción Teams` y `% Adopción OneDrive`.
- **Cultura explícita en Power Query (`en-US`):** evita errores de lectura decimal en equipos con configuración regional en español.
- **Suite de Data QA (`29 / 29` controles):** verifica cardinalidad, integridad referencial, grano único, invariantes de negocio (incluyendo consumo `0` de OneDrive/Teams en cuentas de solo correo y conciliación exacta de ahorros) y cumplimiento de privacidad RFC 2606 (`.example`).

---

## Estructura del repositorio

```text
adopcion-m365-powerbi/
├── Adopcion M365.pbip                     # Proyecto Power BI (4 páginas)
├── Adopcion M365.SemanticModel/           # Modelo semántico en TMDL (10 tablas, 37 medidas)
├── Adopcion M365.Report/                  # Definición visual PBIR (Estilo Oscuro Ejecutivo)
├── Datos/                                 # 9 CSV sintéticos reproducibles (semilla fija)
├── scripts/
│   ├── extraer_m365_graph_referencia.py   # Extractor oficial contra Microsoft Graph Reports API
│   ├── generar_datos_sinteticos_m365.py   # Generador determinista de datos de prueba
│   ├── qa_m365.py                         # Suite de 29 controles automáticos de calidad
│   └── generar_powerbi_m365.py            # Generador reproducible del proyecto Power BI
├── docs/
│   └── GUIA_IMPLEMENTACION_TENANT.md      # Paso a paso Entra ID, Graph API y mapeo al modelo
├── assets/BaseThemes/                     # Tema base Fluent2 autocontenido
├── img/                                   # 5 capturas HD (2400×1350)
└── LICENSE                                # Licencia MIT
```

---

## Privacidad y licencia

Todos los datos incluidos en `Datos/` son **100 % sintéticos**, generados de forma determinista con dominios reservados `.example` (RFC 2606). La carpeta `Datos_reales/` está ignorada en `.gitignore` para evitar subir exportaciones reales por accidente. Publicado bajo licencia **MIT**.
