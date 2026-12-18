# `branded-tracker`

CLI en Python (gestionada con `uv`) para automatizar el registro contable, deduplicación determinística en 2 capas, actualización local en `.xlsx` (**100 % compatible con Google Sheets**, sin APIs externas) y liquidación de cortes de pago para operaciones en **Branded Surveys**.

---

## Características Principales

- **Cero pérdida de precisión monetaria:** Todos los cálculos de dinero, tasas y conciliación operan estrictamente con `Decimal` (`0` uso de `float`).
- **Entrada ágil desde terminal:** Soporta apertura directa en `nano` (`$EDITOR`), lectura desde archivo (`--file`) o tubería (`stdin`), limpiando encabezados intercalados, artefactos `info-blue`, separadores mixtos (`\t` / espacios) y registros multilínea `Rejected` partidos en `Taken On <Mes Dia>`.
- **Deduplicación determinística en 2 capas con protección de ráfagas:**
  - **Capa 1 (Intra-pegado):** Recorta páginas repetidas o solapamientos diversos entre bloques separados por encabezados, protegiendo ráfagas idénticas (`Gift 2 Points`).
  - **Capa 2 (Contra `.xlsx`):** Anclaje contiguo sobre la cola del Excel exigiendo longitud mínima `L >= 2` **y** diversidad mínima de 2 huellas distintas (`len(set(anchor_keys)) >= 2`), evitando omisiones silenciosas cuando la cola termina en ráfagas homogéneas.
- **Protección de tasas históricas, fechas por corte y grafo acíclico en Google Sheets:**
  - Conserva la tasa del **50 %** en `Corte 1` y `Corte 2`, aplicando **55 %** (configurable en `config.json`) a partir del `Corte 3` en adelante.
  - Registra `Fecha Inicio` y `Fecha Cierre` (`"En curso"` en cortes pendientes) como valores limpios en `Resumen de Cortes y Pagos` (18 columnas, cero `MINIFS`/`MAXIFS` ni `_xlfn.`), propagando automáticamente la `Fecha Cierre` de `Corte N` como `Fecha Inicio` de `Corte N+1`.
  - Fórmulas estándar (`IF`, `OR`, `IFERROR`, `SUMIFS`, `COUNTIFS`, `INDEX`, `MATCH`) con rango `INDEX/MATCH` estrictamente acotado a los cortes reales (`$2:${t-1}`) y `Resumen!M` desacoplado (`=(K{r}/100)*L{r}`) para cero referencias circulares.
- **Persistencia segura y copia automática a Google Drive:** Respaldo automático con timestamp en `.backups/`, escritura atómica POSIX en el mismo directorio del `.xlsx` (`os.replace` sin errores `EXDEV` en contenedores Linux/Crostini) y copia sincronizada opcional (`sync_copy_path`) hacia `/mnt/chromeos/GoogleDrive/...` con degradación no bloqueante.

---

## Instalación Rápida (Linux / Crostini / Windows)

### Desarrollo local en el repositorio
```bash
uv sync
uv run branded --help
```

### Instalación global editable (ejecutable desde cualquier carpeta)
```bash
uv tool install -e .
branded config --init
branded config
```

> Tras instalar globalmente con `uv tool install -e .`, el comando `branded` funciona desde cualquier directorio (`cwd`) usando automáticamente las rutas estándar del sistema (`~/.config/branded-tracker/` y `~/.local/share/branded-tracker/` en Linux/Crostini, o `%APPDATA%\branded-tracker\` y `%LOCALAPPDATA%\branded-tracker\` en Windows).

---

## Configuración Global, Precedencia y Variables de Entorno

### 1. Precedencia de resolución (4 niveles)
1. Flag CLI `--config <ruta>` (error explícito si el archivo no existe o es un directorio).
2. Variable de entorno `BRANDED_TRACKER_CONFIG` (error explícito si apunta a una ruta inexistente).
3. Configuración global de usuario (`platformdirs`, `appauthor=False`):
   - **Linux / Crostini:** `~/.config/branded-tracker/config.json`
   - **Windows:** `%APPDATA%\branded-tracker\config.json`
4. Fallback local: `./config.json` en el directorio de trabajo actual (solo si existe); si tampoco existe, aplica valores por defecto.

### 2. Regla de anclaje de rutas relativas
- **Configuración global o valores por defecto:** Las rutas relativas (`excel_path`, `backup_dir`, `reports_dir`, `sync_copy_path`) se resuelven respecto al directorio estándar de datos del sistema (`~/.local/share/branded-tracker/` en Linux/Crostini o `%LOCALAPPDATA%\branded-tracker\` en Windows), **nunca** dentro de `~/.config/` ni respecto al `cwd`.
- **`--config`, `BRANDED_TRACKER_CONFIG` o `./config.json` local:** Las rutas relativas se resuelven respecto a la carpeta padre de ese `config.json`.
- Las rutas absolutas y con `~` (`expanduser()`) se respetan siempre en todos los orígenes.

### 3. Inicializar e inspeccionar (`branded config`)
```bash
# Ver origen activo, rutas efectivas resueltas y estado en disco
branded config

# Crear configuración global estándar (protegido contra sobrescritura accidental)
branded config --init

# Preconfigurar ruta del libro y carpeta de sincronización en Google Drive
branded config --init \
  --excel-path ~/Branded/Control_Ganancias_Branded_Surveys.xlsx \
  --sync-copy-path /mnt/chromeos/GoogleDrive/MyDrive/Branded
```

### 4. Estructura de `config.json` y sobrescritura `BRANDED_TRACKER_*`

```json
{
  "excel_path": "Control_Ganancias_Branded_Surveys.xlsx",
  "backup_dir": ".backups",
  "reports_dir": "reports",
  "default_commission_rate": "0.55",
  "alert_threshold_usd": "100.00",
  "default_editor": "nano",
  "sync_copy_path": null
}
```

Cualquier campo operativo puede sobrescribirse temporalmente mediante variables de entorno (`BRANDED_TRACKER_* > config.json > defaults`):
- `BRANDED_TRACKER_EXCEL_PATH`
- `BRANDED_TRACKER_BACKUP_DIR`
- `BRANDED_TRACKER_REPORTS_DIR`
- `BRANDED_TRACKER_SYNC_COPY_PATH`
- `BRANDED_TRACKER_DEFAULT_COMMISSION_RATE`
- `BRANDED_TRACKER_ALERT_THRESHOLD_USD`
- `BRANDED_TRACKER_DEFAULT_EDITOR`

> Se respeta la variable de entorno `$VISUAL` / `$EDITOR` si está definida; en caso contrario se utiliza `default_editor` (`nano`). `reports_dir` es opcional (por defecto `reports/`).
>
> **Sincronización opcional con Google Drive (`sync_copy_path`):** En Chromebook (Crostini), tras compartir una carpeta de Google Drive con Linux, puede indicar una carpeta (ej. `"/mnt/chromeos/GoogleDrive/MyDrive/Branded"`) o un archivo destino `.xlsx`. Tras cada guardado exitoso de `branded cargar` o `branded corte`, se actualizará automáticamente una copia en esa ruta sin crear carpetas falsas si Drive no está montado (aviso amarillo no bloqueante; el `.xlsx` local y su respaldo siempre prevalecen). Use `null` o `""` para deshabilitarlo.

---

## Uso Operativo Diario

Ejecute `uv run branded --help` (o `uv run branded <subcomando> --help`) para consultar la ayuda enriquecida en terminal con todos los flags y ejemplos prácticos.

### 1. Consultar estado actual (solo lectura)
```bash
uv run branded estado
```
Muestra el progreso del corte pendiente hacia `$100.00 USD`, su periodo (`Inicio` / `Cierre: En curso` y días transcurridos), comisión acumulada, saldo teórico en plataforma, las últimas 3 filas registradas como referencia de anclaje y una línea discreta con el libro `.xlsx` activo (y origen de configuración).

### 2. Cargar nuevas transacciones desde Branded Surveys
```bash
# Abre nano sobre un archivo temporal vacío para pegar bloques copiados
uv run branded cargar

# Opcional: desde archivo y verificando saldo actual en puntos de la plataforma
uv run branded cargar --file lote.txt --saldo 1532
```
Incluye **alerta bloqueante** si el `.xlsx` configurado no existe o tiene `0` transacciones antes de abrir el editor/leer entrada, **clasificación automática 1 a 1 de rechazos** (`Rejected (Reversión)` vs `Rejected (Sin crédito)`) con guarda anti doble-reversión y panel resumen obligatorio antes de guardar, **aviso no bloqueante de salto de días** (`Gap Warning`) cuando faltan fechas calendario sin ancla contigua, prompts interactivos con validación tolerante (`[s/N, Enter=No]`), conciliación opcional post-carga, tabla resumen HITL antes de guardar y alerta automática al alcanzar `10,000 pts ($100.00 USD)`.

### 3. Reporte diario operativo del trabajador (`branded diario`)
```bash
# Por defecto: línea de tiempo continua del corte (Pendiente) activo desde Fecha Inicio hasta hoy
uv run branded diario

# Filtros disponibles (mutuamente excluyentes)
uv run branded diario --dia ayer
uv run branded diario --elegir-semana       # Menú interactivo numerado de semanas ISO (o -S)
uv run branded diario --semana 0            # Semana ISO actual (equivale a --semana actual)
uv run branded diario --semana -1           # Semana ISO pasada (o --semana=-1, -2, ...)
uv run branded diario --semana 2026-12-03   # Semana ISO que contiene esa fecha
uv run branded diario --semana 2026-W49 --incluir-vacios
uv run branded diario --mes 2026-12 --no-guardar
uv run branded diario --desde 2026-11-26 --hasta 2026-12-04
uv run branded diario --todo
```
Sin filtros, genera una línea de tiempo **continua sin huecos** desde la `Fecha Inicio` del corte pendiente hasta hoy (mostrando `0` / `$0.00` / `(-)` en días sin actividad de base trabajador y el resumen `TOTAL (X días | Y con actividad)`). Con filtros explícitos muestra por defecto solo días con actividad, salvo que se añada `--incluir-vacios`. Mantiene estrictamente fuera `Withdrawal`, bonos `Elite Badge Bonus` / `Elite Survey Bonus` / `Leaderboard` y `Rejected (Sin crédito)`. Guarda automáticamente un `.txt` limpio sin ANSI en `reports_dir` (salvo `--no-guardar` o filtros explícitos con 0 filas).

### 4. Liquidar y cerrar un corte pendiente
```bash
uv run branded corte
# Opcional: especificar fecha de cierre manual (>= inicio y >= última tx del corte)
uv run branded corte --fecha-cierre 2026-12-05
```
Presenta el periodo (`Inicio` y `Cierre proyectado`), desglose diario y por categoría del corte pendiente, solicita el monto real pagado (`Enter` para comisión exacta o monto personalizado registrando diferencia informativa en `Bono Motivacional / Extra Otorgado`), marca el corte como `(Pagado)` con su `Fecha Cierre` y habilita automáticamente `Corte N+1 (Pendiente)` asignándole `Fecha Inicio = Fecha Cierre de Corte N`.

### 5. Auditar integridad del libro `.xlsx` (solo lectura)
```bash
uv run branded auditar --saldo-actual 1532
```
Valida estructura de las 3 pestañas (`Transacciones`, `Desglose Diario`, `Resumen de Cortes y Pagos`), ausencia de errores de fórmula o rangos circulares, filas sin clasificar, tasa de descalificación y cuadre exacto contra el saldo visible en Branded Surveys.

---

## Desarrollo y Calidad

```bash
uv run ruff check src tests
uv run ruff format --check src tests
uv run mypy --strict src tests
uv run pytest -v --cov=branded_tracker
```
