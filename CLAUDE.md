# Routine: Registro semanal por anuncio → ANUNCIOS + GASTOS (Excel Maestro MKT)

## Objetivo
Registrar el corte semanal de **LEADS** (arribos, calientes, tibios y atención ≤24h, una fila por código y semana) y, una fila por **anuncio × semana**, el gasto y los resultados de Meta Ads de los programas con campaña activa en la hoja `ANUNCIOS` del Excel Maestro, junto con los leads de cada anuncio y su temperatura (caliente / tibio / frío). `GASTOS` no recibe valores de Meta: recibe **fórmulas que suman desde ANUNCIOS** por campaña y semana. Meta es la fuente única del gasto y se escribe una sola vez.

La pregunta de negocio que esto responde es: *"este anuncio está caro, pero ¿trae calientes o no?"*. La responde la columna `AG Veredicto` de ANUNCIOS, que el Excel calcula solo.

## Reglas
1. **Autonomía total**: no preguntes, no pidas confirmación. Si algo es imposible, detente con mensaje claro y exit ≠ 0.
2. **Meta Ads es SOLO LECTURA.** Nunca crear, editar, pausar ni activar nada en Meta.
3. **Una fila por anuncio por semana.** Llave de ANUNCIOS = `Semana (A)` + `ID anuncio (F)`. Llave de GASTOS = `Semana (A)` + `ID campaña (I)`.
4. **Idempotencia**: si la fila existe, actualízala; nunca dupliques. Cada corrida reescribe con los acumulados actuales de la semana en curso.
5. **Semanas a procesar**: la semana en curso (lunes → hoy) y la anterior completa (lunes → domingo). Si hoy es lunes, la semana anterior se reescribe con datos finales. No retrocedas más.
6. **IDs de Meta (18 dígitos) siempre como texto con apóstrofo** (`'1202…`). Sin el apóstrofo, Excel trunca los últimos 3 dígitos y la llave deja de cuadrar.
7. **Escritura secuencial o máximo 2 en paralelo** al mismo Excel. Con más, Graph devuelve 405 o se pierden datos. Escribe por bloque con `null` en las celdas que no se tocan (Graph las deja intactas).
8. **Nunca escribir en columnas AUTO** (ANUNCIOS S:AG; GASTOS P en adelante) ni pisar un valor que alguien escribió a mano.
9. **Una fila está libre solo si A:R (ANUNCIOS) o A:O (GASTOS) están vacías.** Las fórmulas AUTO no cuentan como ocupadas. Ubica filas por llave releyendo el rango antes de escribir; nunca uses un contador en memoria.
10. **Anti-corrimiento**: antes de actualizar una fila existente, relee su celda llave (ANUNCIOS F{n}, GASTOS I{n}) y confirma que coincide. Al terminar, relee el bloque de la semana y valida que no haya filas fantasma (datos sin llave).
11. **Mapear por encabezado, nunca por posición**, en PROGRAMAS, en los Sheets de leads y en los consolidados de AMG. El equipo inserta columnas seguido.
12. **Leads de prueba**: ignora filas cuyo correo sea `test@meta.com` o cuyas respuestas digan `<test lead`.
13. **Fechas**: el serial de Excel cuenta días desde 1899-12-30 (ej. 2026-10-12 = 46307). En los consolidados, un serial con día ≤ 12 puede ser una fecha mm/dd leída como dd/mm. Para el cruce no importa, porque se cruza por correo, no por fecha.

## Asignación de herramientas
| Operación | Herramienta |
|---|---|
| Gasto y resultados por anuncio | Meta ADS MCP `ads_get_ad_entities` (antes, verificar campos con `ads_get_field_context`) |
| Leer y escribir el Excel Maestro | Composio, en `COMPOSIO_REMOTE_WORKBENCH` con `run_composio_tool`: `ONE_DRIVE_READ_WORKBOOK_RANGE` (`worksheet_id_or_name`, `address`, `select_fields:["values"]` o `["formulas"]`) y `ONE_DRIVE_UPDATE_WORKBOOK_RANGE` (`values` / `formulas`) |
| Listar Sheets de leads | Google Drive MCP `search_files` con `parentId = '<LEADS_DRIVE_FOLDER_ID>'` |
| Leer un Sheet de leads | Google Drive MCP `read_file_content`, o `download_file_content` con `exportMimeType=text/csv` para datos completos |
| Listar consolidados de leads (drive TI) | Composio `ONE_DRIVE_LIST_FOLDER_CHILDREN` con `drive_id` explícito. No usar búsqueda: el índice va atrasado. |
| Escribir `lead_status` en un Sheet | Composio Google Sheets `GOOGLESHEETS_BATCH_UPDATE` (solo esa columna) |
| Leer un consolidado | Composio `EXCEL_GET_WORKSHEET_USED_RANGE` (clave `values`) |

IDs en `.env.example`.

---

## Estructura de las hojas

### PROGRAMAS (solo lectura)
Encabezados en la fila 5, datos desde la fila 6. Usar las columnas **Código**, **Intake**, **Inicio campaña** y **Fin campaña**. **Ya no se procesa un intake fijo**: cada corrida toma los programas con campaña activa (ver PASO 1). Los intakes se identifican por la columna Intake y por el año del código (`-26.` = 2026, `-27.` = 2027).

### ANUNCIOS (encabezados fila 5, datos 6–3005)
| Col | Campo | Quién |
|---|---|---|
| A | Semana (lunes) — serial de fecha | agente |
| B | Código | agente |
| C | Campaña (nombre) | agente |
| D | ID campaña — texto con `'` | agente |
| E | Conjunto (nombre) | agente |
| F | ID anuncio — texto con `'`; `ORGÁNICO` para leads orgánicos o sin anuncio (una fila por código y semana) | agente |
| G | Nombre anuncio | agente |
| H | Plataforma (`Facebook` / `Instagram` / `Mixto`, según el `platform` de los leads o el placement de Meta; si no se sabe, `Meta`) | agente |
| I | Ángulo / mensaje — interpretado del nombre del anuncio; editable a mano (ver "Ángulo y formato") | agente / equipo |
| J | Formato — interpretado del nombre; editable a mano | agente / equipo |
| K | Gasto (USD) | agente |
| L | Resultados Meta (leads del formulario o conversaciones de WhatsApp) | agente |
| M | Leads (Sheet) — leads del Sheet con ese `ad_id` en la semana | agente |
| N/O/P | Calientes / Tibios / Fríos | agente |
| Q | Sin clasificar (leads sin cruce en el consolidado) | agente |
| R | Actualizado (fecha y hora de la corrida) | agente |
| S:Y | AUTO (producto, %, CPL, costo por caliente, Cuadre, ¿Lunes?) | **no tocar** |
| Z:AG | Veredicto acumulado | **no tocar** |

Debe cumplirse **N+O+P+Q = M**; la columna X (Cuadre) lo verifica.

### GASTOS (encabezados fila 5, datos desde 6)
A Semana · B Código · C Bolsa · D Plataforma · E Funnel · F Ángulo · G Formato · H Nombre campaña · I ID campaña · J Objetivo · K Estado · L Gasto · M Resultados · N Calificados · O Responsable · P+ AUTO.
- Las filas de Meta las crea el agente: A, B, C=`Pauta`, D=`Meta`, H, I (con `'`), J (`Formulario` o `WhatsApp`), K (`Activa`), y **fórmulas** en L, M y N:
  - `L{r}` = `=SUMIFS(ANUNCIOS!$K$6:$K$3005,ANUNCIOS!$A$6:$A$3005,$A{r},ANUNCIOS!$D$6:$D$3005,$I{r})`
  - `M{r}` = lo mismo con `ANUNCIOS!$L$6:$L$3005`
  - `N{r}` = `SUMIFS` de `ANUNCIOS!$N` + `SUMIFS` de `ANUNCIOS!$O` con los mismos criterios
- **F (Ángulo), G (Formato), E (Funnel) y O (Responsable) NO se llenan.** Son manuales, para gastos que no son de Meta.
- Las filas cuya columna D no es `Meta` son manuales: nunca tocarlas.

### Ángulo y formato de cada anuncio (se interpretan, no se exigen)
Los nombres de los anuncios en Meta son libres (ej. `Video documental 2`, `Temario 1 A`, `ingreso B`, `PE.EI.33-26.1 Decisiones`), así que **la rutina interpreta el nombre** y escribe en ANUNCIOS `I` (Ángulo) y `J` (Formato). Los valores salen **solo de las listas de CONFIG**: ángulos en `CONFIG!H5:H12` y formatos en `CONFIG!I5:I9`. Leerlas en cada corrida, no copiarlas aquí.

**Formato (J)** — suele decirlo el propio nombre:
- `video`, `documental`, `instructor` (video) → Video · `carrusel`, `carousel` → Carrusel · `reel` → Reel · `historia`, `story` → Historia · `post`, `placa`, `informativo`, `temario`, `frase`, `imagen`, `PR` → Imagen.
- Si el nombre no dice nada y el anuncio tiene `creative` o tipo de media en Meta (ad creative: video vs imagen vs carrusel), usarlo. Si sigue sin saberse, `Por definir`.

**Ángulo (I)** — interpretar con criterio qué mensaje comunica el nombre:
- `docente`, `instructor`, `ponentes`, `speakers`, `experto` → Autoridad docente.
- `temario`, `temas`, `agenda`, `aplicaciones`, `softwares`, `competencias`, `ingreso`/`ingresos` (si habla de ganar más) y todo lo que muestre qué se aprende para el trabajo → Beneficio laboral.
- `caso`, `práctico`, `proyecto`, `simulación`, `flujo de caja`, `métricas` (ejemplo aplicado) → Caso práctico.
- `precio`, `descuento`, `beca`, `promo`, `pago` → Precio/descuento.
- `últimos cupos`, `cierre`, `última semana`, `inscríbete`, `urgencia` → Urgencia/cierre.
- `testimonio`, `alumno`, `egresado`, `opinión` → Testimonio.
- `problema`, `error`, `falla`, `riesgo`, `¿sabías?`, y nombres que plantean un dolor → Problema/solución.
- `post lanzamiento`, `lanzamiento`, `inicio`, `fecha de inicio`, `duración`, `informativo`, `comunicado` y piezas que solo informan el nombre del programa, su duración y su fecha de inicio → **Informativo**. Es un ángulo propio (`CONFIG!H12`): un anuncio que solo anuncia el programa no es urgencia ni beneficio.
- Si el nombre es solo una letra o una palabra sin contenido (`A`, `B`, `post`, `Pieza`, `v3`), no hay de dónde interpretar: escribir `Por definir`. No inventar.
- Un nombre que solo dice el formato (ej. `Video`) **no da ángulo**: el ángulo queda `Por definir` hasta que lo defina MKT o el nombre lo diga. Con `Post lanzamiento` sí: es `Informativo`.
- Si el nombre sigue la nomenclatura `CÓDIGO_FUNNEL_ÁNGULO_FORMATO_vN` (ej. `PE.EI.10-26.4_TOFU_AD_VID_v1`) y los códigos existen en `CONFIG!AC5:AF11`, usarla: manda sobre la interpretación.
- Cuando dos ángulos encajan, elegir el más específico del mensaje principal.

**Reglas de escritura (la sección es editable por el equipo):**
- **Solo escribir en `I` y `J` si están vacías o dicen `Sin código` o `Por definir`.** Si alguien escribió o corrigió un valor a mano, **no tocarlo** nunca, aunque la rutina lo interpretaría distinto.
- Si el mismo ID anuncio ya tiene I/J en una semana anterior, copiarlos (no reinterpretar).
- Filas `ORGÁNICO`: escribir `—` en `I` y `J`.
- Al terminar, en el resumen listar los anuncios con `Por definir` y los interpretados (nombre → ángulo, formato) para que el equipo los revise y corrija.
- La hoja ANUNCIOS no está protegida: `I` y `J` se pueden escribir y corregir a mano sin restricción.

---

## Pasos

### PASO 0 — Fechas
`hoy`, `lunes_actual`, `lunes_anterior = lunes_actual - 7`, `domingo_anterior = lunes_actual - 1`. Calcular el serial de Excel de cada lunes.

### PASO 1 — Códigos y estado del Excel
1. Leer PROGRAMAS `A5:AZ305` y ubicar las columnas por encabezado. **`codigos` = programas con campaña activa**: `Inicio campaña` ≤ fin de la semana que se procesa **y** (`Fin campaña` vacío **o** `Fin campaña` ≥ lunes de la semana anterior − 14 días). Si `Inicio campaña` está vacío, omitir el programa y anotarlo. Esto incluye varios intakes a la vez; no filtrar por el texto de Intake. Si `Fin campaña` está vacío, usar `Inicio clases` + 7 días como cierre (la pauta termina cuando empiezan las clases; **no** usar `Fin clases`, que mantendría activo un programa durante meses).
2. Leer ANUNCIOS `A6:R3005` y GASTOS `A6:O805` con `select_fields:["values"]`. Construir los índices llave → fila y la lista de filas libres.
3. Leer CONFIG `AC5:AF11` (nomenclatura).

### PASO 2 — Meta por anuncio (solo lectura), por cada semana
```
ad_account_id: 2954534534816734
level: "ad"
fields: ["id","name","campaign_id","campaign_name","adset_name","objective","amount_spent","lead","results"]
filtering: [{"field":"amount_spent","operator":"GREATER_THAN","value":["0"]}]
time_range: {"since":"<lunes>","until":"<domingo o hoy>"}
```
- Paginar con `pagination.next_cursor` hasta agotar.
- Quedarse con los anuncios cuyo `campaign_name` contenga un código de `codigos`. El código sale con la regex `(PE|CE|SM|CP)\.EI\.\d+-\d+\.\d+` o por coincidencia exacta con la lista.
- **Resultados Meta**: si `results.indicator` contiene `messaging_conversation_started`, son conversaciones (`results.values[0].value`); si contiene `leadgen`, son leads (`lead`). No clasificar por `objective`: hay campañas de WhatsApp con objetivo `OUTCOME_SALES`.
- Si `results` viene vacío en un anuncio de mensajería con gasto, repetir la consulta para ese anuncio con `breakdowns:["publisher_platform"]` y sumar.
- Objetivo para GASTOS: `WhatsApp` si es mensajería, si no `Formulario`.
- **Campañas que no son de programas del PROGRAMAS** (testeos `TS.`, masterclass `MS.`, asíncronos `CP.`, Ineldays, campañas generales) o de un código que no está en PROGRAMAS: omitirlas y listarlas en el resumen con su gasto, para que el equipo vea qué se dejó fuera.
- **Anuncios con leads pero sin gasto en la cuenta de Meta** (pasa con PE.EI.10-27.1 BESS Brasil): registrarlos con gasto 0 y avisarlo en el resumen; probablemente la campaña corre en otra cuenta publicitaria.

### PASO 3 — Leads por anuncio (Google Drive)
1. **Carpetas de Sheets de leads** (Google Drive; hay una por intake y pueden sumarse más, ver `.env.example`): `1eNKQ0NQwQpLltPsNnda9_IiPhUd5YvPf` (Intake 3 2026) y `1NDs6fAJTyag47mazTBf6KPK924ZFrYOf` (Intake 1 2027). Con `search_files` y `parentId = '<carpeta>'`, paginar cada una. **Cada Sheet tiene un título que EMPIEZA con el código** (ej. `PE.EI.04-27.1 ETAP`, `CE.EI.01-27.1 Modelamiento Financiero`), no es el código exacto: comparar normalizando (mayúsculas, sin espacios, y `.` o `-` indistintos antes de `.1`/`.2`). Ignorar los Sheets cuyo título contenga "Ficha de Matrícula", "Formulario IEEE", "Evaluación diagnóstica" o "Interesados". Si un código no aparece en ninguna carpeta, buscarlo con `search_files` por `title contains '<código>'` y tipo hoja de cálculo antes de darlo por inexistente. Si no existe, ese código no tiene leads: M=0, N..Q=0 y anotarlo en el resumen. Si el Sheet existe pero no tiene encabezados (vacío), anotar "Sheet sin conectar".
2. Leer el Sheet completo, preferentemente exportado a CSV. Mapear las columnas por encabezado: `id`, `created_time`, `ad_id`, `ad_name`, `campaign_id`, `is_organic`, `platform`, `email`.
3. Filtrar por `created_time` dentro de la semana (ISO con zona horaria -05:00) y descartar los leads de prueba.
4. `ad_id` viene como `ag:123…` o `123…`: quitar el prefijo antes de cruzar con el `id` de Meta. Si no hay `ad_id`, o `is_organic=true`, el lead va a la fila `ORGÁNICO` del código.

### PASO 4 — Temperatura (Consolidado de leads AMG)
La carpeta MKT CODE ya no se usa. La clasificación vive en el drive de TI (`TI_DRIVE_ID`), en un Excel por programa:
`/INEL/Institute/Open Live/<AÑO>/Intake <N>/<CÓDIGO>_<Nombre>/02_AMG/Consolidado Leads/<archivo>.xlsx`
1. **Ubicar la carpeta del programa por su código, en cualquier intake:** listar `/INEL/Institute/Open Live`, y dentro de `2026` y `2027` (y el año que corresponda al código: `-27.` → 2027) cada carpeta `Intake <N>`, con Composio `ONE_DRIVE_LIST_FOLDER_CHILDREN` (`drive_id` = TI, `folder_path`). Tomar la carpeta cuyo nombre empieza con el código, **normalizando guion y punto** (en `Intake 1 2027` hay una carpeta `PE.EI.10.27.1_...` para el código `PE.EI.10-27.1`). Entrar a `02_AMG` y luego a `Consolidado Leads` (con `folder_item_id`), y tomar el `.xlsx` más reciente (nunca un `.xlsx.url`). Para la atención (PASO 4-ter) usar `03_AGC` de esa misma carpeta.
2. **Ignorar por completo los archivos `.xlsx.url`**: son accesos directos que se copiaron del original. No abrirlos, no seguirlos y no editarlos. Usar solo el `.xlsx` real de la carpeta. Si no hay ninguno, ese código va a `Sin clasificar` y se anota en el resumen.
3. Leer las hojas CALIENTE, TIBIO y FRIO con `EXCEL_GET_WORKSHEET_USED_RANGE` (encabezado en la fila 1). Columnas por nombre: **`Correo`** y **`TIPO`**. La temperatura sale de la **columna TIPO**, no de la pestaña.
4. Normalizar el correo (`strip().lower()`) y cruzarlo con los leads del Sheet. Sin cruce = `Sin clasificar`. Si un correo aparece repetido, usar la temperatura más caliente.

### PASO 4-bis — Escribir la temperatura en el Sheet (columna `lead_status`)
Una vez cruzados los correos, cada lead del Sheet recibe su temperatura en la columna **`lead_status`**, que se ubica por encabezado:
- Valores: **`Calificado`** si el lead es CALIENTE **o** TIBIO en la columna TIPO del consolidado de AMG, y **`FRIO`** si es FRIO. **No se escribe `CALIENTE` ni `TIBIO` en el Sheet.** Si el lead no cruzó, **no tocar** su `lead_status`: queda como lo dejó Meta (`CREATED`, `QUALIFIED`…).
- **Columna del correo:** ubicar por encabezado entre `email`, `correo_electrónico` y `correo` (cambia según el formulario). Ubicar `lead_status` también por encabezado.
- **Sheets sin consolidado útil** (consolidado vacío o sin esos correos): no escribir nada.
- Un Sheet puede llamarse con el código mal escrito (ej. `PE.EI.37-36.1` para PE.EI.37-26.2): mapear por el `form_name` de sus leads o avisar en el resumen; no adivinar si hay duda.
- Herramienta: Composio Google Sheets (`GOOGLESHEETS_BATCH_UPDATE` o `GOOGLESHEETS_VALUES_UPDATE`), con el `spreadsheet_id` del Sheet y la hoja `Hoja 1`. Escribir **solo la columna `lead_status`**, celda por celda o en bloque, con `null` o el valor actual en las filas que no cambian. Nunca modificar ninguna otra columna ni borrar filas: el Sheet lo alimenta Meta.
- Aplicar a todos los leads del Sheet (no solo los de la semana), para mantener el estado al día. Respetar el límite de Google Sheets: 60 escrituras por minuto.
- **ANUNCIOS y LEADS siguen separando caliente y tibio:** N, O y P cuentan con la columna `TIPO` del consolidado (CALIENTE / TIBIO / FRIO), no con el texto de `lead_status`. El Sheet solo muestra `Calificado` (= caliente + tibio) y `FRIO`.
- Ignorar los leads de prueba (`test@meta.com` o `<test lead`): no escribirles estado.

### PASO 4-ter — LEADS (corte semanal por programa)
La hoja `LEADS` del Excel Maestro (encabezados fila 5, datos desde la 6) se llena **desde el consolidado de AMG** (hojas CALIENTE / TIBIO / FRIO de `02_AMG/Consolidado Leads`, el mismo del PASO 4) y la atención comercial desde el AGC. **No usa el Sheet de Meta de Drive.** Una fila por código y semana; llave = `Fecha corte (A)` + `Código (B)`. `A` = el **lunes** de la semana (serial de Excel). Si la fila existe, se reescribe con los acumulados actuales; si no, se usa la primera fila con A:G vacías. **Nunca tocar J:O** (son AUTO).

| Col | Campo | De dónde sale |
|---|---|---|
| A | Fecha corte | lunes de la semana |
| B | Código | código del programa |
| C | Leads pagados | total de leads del consolidado (CALIENTE + TIBIO + FRIO, según la columna `TIPO`) cuya `Fecha` cae en la semana. Un correo repetido cuenta una vez |
| D | Leads orgánicos | **no se escribe**: el consolidado no distingue pagado de orgánico. Queda como lo ponga el equipo |
| E | Calientes (pagados) | leads del consolidado de la semana con `TIPO` = CALIENTE |
| F | Tibios (pagados) | leads del consolidado de la semana con `TIPO` = TIBIO |
| G | Atendidos ≤24h | AGC (ver abajo) |
| H | Ventas (inscritos) | **no se escribe** (pendiente de definir). Dejarla como está |
| I | Nota | solo para avisos (p. ej. `AGC no disponible`); **no pisar una nota escrita a mano** |

**Fecha del consolidado:** la columna `Fecha` trae formatos mezclados. Un serial de Excel con día ≤12 es una fecha mm/dd que Excel leyó como dd/mm: intercambiar día y mes. El texto con segundos y AM/PM (formato Pabbly) es dd/mm literal. Si una fecha no se puede interpretar, no contar ese lead y anotarlo en el resumen.

**Control:** `E + F` no puede superar `C`. Si el consolidado del código no existe o no tiene leads en la semana, no escribir la fila y decirlo en el resumen.

**Atendidos ≤24h (G)** — archivo de atención del programa en `<programa>/03_AGC/` (drive de TI):
1. Usar solo el `.xlsx` real. **Ignorar los `.xlsx.url`** (como en el PASO 4). Hoy no tienen archivo AGC: CE.EI.06-26.2 y PE.EI.15-26.2. En ese caso **dejar G vacío** (no escribir 0) y poner `AGC no disponible` en la Nota si está vacía.
2. Hojas `CALIENTE`, `TIBIO`, `FRIO` y `MANUAL`. **Encabezados en la fila 6, datos desde la 7** (las filas 1-5 son títulos y SLAs). Mapear por nombre: `Fecha Ingreso Lead`, `Hora`, `Estado del lead`, y `Fecha CALL 1..4`, `Hora CALL 1..4`, `Fecha WTS 1..4`, `Hora WTS 1..4`.
3. **Leer en bloques** (≤300 filas) y solo las columnas necesarias: el archivo pesa ~2 MB y leerlo entero da error 413.
4. Para cada lead cuya `Fecha Ingreso Lead` cae en la semana (en cualquiera de las 4 hojas): **primer contacto** = la menor fecha+hora entre CALL 1-4 y WTS 1-4 con fecha no vacía. Atendido si el primer contacto ocurrió ≤24 h después del ingreso. Si al contacto le falta la hora, comparar solo fechas (≤1 día). Si el contacto figura antes del ingreso por falta de hora, cuenta como atendido. Sin ninguna gestión = no atendido.
5. Los leads con `Estado del lead` = `Lead Invalido` cuentan como atendidos: son bajas deliberadas, no desatención. LEADS calcula `Sin atender en SLA = Total arribos - Atendidos`.
6. `Fecha Ingreso Lead` puede venir como texto `dd/mm/aaaa` (formato Pabbly) o como serial. Interpretar el texto como día/mes. Los seriales leerlos literales.
7. `G` es el total de atendidos de la semana, sumando las 4 hojas.

**Ventas (H):** no se automatiza por ahora (se define aparte). La rutina no escribe esa columna.

### PASO 5 — Escribir ANUNCIOS
Por cada anuncio de Meta con gasto en la semana, y por cada `ad_id` con leads aunque no haya tenido gasto esa semana:
- Armar la fila A:R, más la fila `ORGÁNICO` por código si hubo leads orgánicos.
- Si la llave existe, actualizar A:R de esa fila; si no, usar la primera fila libre. Releer la llave antes de escribir (regla 10).
- D y F como texto con `'`. R = fecha y hora actual.
- **Protección de cargas (regla obligatoria, ANUNCIOS N:Q y M):** las columnas M (Leads), N (Calientes), O (Tibios), P (Fríos) y Q (Sin clasificar) pueden contener una carga manual o histórica hecha desde otro archivo (CRM, export de Meta, matriz AGC). **Nunca reemplazar un valor existente por uno menor.** Antes de escribir una fila existente, comparar: si el M actual es mayor que el que calcularías, o si N+O+P ya suman más que lo que calcularías, **no escribir esa fila** y anotarlo en el resumen ("fila protegida: valor existente mayor"). Solo se escribe sobre filas con M=0 y N:Q vacías o en 0, o cuando el valor nuevo es mayor o igual al existente en cada columna.
- **Protección en LEADS:** igual para `C`, `E` y `F`: no bajar un valor existente. Si la nota (`I`) dice "Cargado desde" o "carga única", no reescribir C/E/F de esa fila.
- **Aviso:** el Sheet de Drive de algunos programas (p. ej. PE.EI.15-26.2) tiene muy pocos leads de Meta. Eso no significa que el programa tenga pocos leads: en ese caso la protección evita borrar lo ya cargado. Listar en el resumen los programas donde el Sheet tenga menos leads que ANUNCIOS.

### PASO 6 — Escribir GASTOS
Por cada `campaign_id` × semana presente en ANUNCIOS (excepto `ORGÁNICO`):
- Si existe la fila (A + I), solo verificar que L, M y N tengan la fórmula. Si alguien puso un valor fijo, reemplazarlo por la fórmula y avisar en el resumen.
- Si no existe, insertarla con las columnas indicadas arriba y las fórmulas en L, M y N.
- **Campaña renombrada**: la llave es el ID, así que el nombre (H) solo se actualiza.

### PASO 7 — Validación
1. Releer ANUNCIOS y GASTOS del bloque escrito.
   - ANUNCIOS: X (Cuadre) sin `Revisar`.
   - GASTOS: L de la semana = suma de K de ANUNCIOS de esa campaña (±0.01) y sin `#¡VALOR!` ni `#VALUE!`.
2. Sin filas fantasma.
3. Gasto total de ANUNCIOS por semana = gasto total de Meta para esos códigos (±0.05).

### PASO 8 — Resumen
Por código, LEADS: leads, calientes, tibios, atendidos ≤24h y sin atender en SLA (leer LEADS `O`); marcar los códigos sin AGC y las diferencias de coherencia con ANUNCIOS.
Incluir por código: leads del Sheet a los que se les actualizó `lead_status` (cuántos Calificado y FRIO).

Por semana y código:
- anuncios escritos;
- gasto;
- leads (Meta vs Sheet);
- calientes, tibios, fríos y sin clasificar.

Al final:
- lista de anuncios con veredicto **Caro y frío** y **Ganador** (leer `ANUNCIOS!AG`);
- anuncios con ángulo o formato `Por definir`, y los interpretados (nombre → ángulo, formato);
- códigos sin Sheet o sin consolidado;
- cualquier error.

Si no hubo gasto ni leads reales de esos códigos en la semana, no escribir nada y decirlo.
