# MAPA — qué hace cada script y de qué depende

> **Regla de expansión.** Leer este archivo → leer de `INTERFACES.md` solo las
> entradas que hacen falta → abrir completo **únicamente** el archivo que se va a
> modificar. No abrir los vecinos "para tener contexto".

**Estado:** los 10 scripts están en el repositorio y los bloques de abajo están
**validados contra el código**. Donde el código difiere de
`docs/ESTRUCTURA_CASO_RELIQUIDACION.md`, manda el código y la diferencia está
anotada al final, en "Diferencias con el documento de dominio".

Convención de cada bloque: **qué hace · consume · produce · expone · depende de**.

**Dónde vive cada uno:**

```
scripts/                           utilidades de sesión (sincronizar, verificar)
Revisor_Relq/                      ← la carpeta a la que se entra
├── Revisor_Reliquidacion.py       ← se abre para un mes horario
├── Revisor_Reliquidacion_15min.py ← se abre para un mes de 15 minutos
├── __Horario__/
│   ├── revisor/                   componentes internos (no son ejecutables)
│   ├── actualizadores/            los 8 que el Revisor lanza por botón
│   │   ├── Actualiza_datos.py
│   │   ├── Actualiza_Data_Access.py
│   │   ├── Actualiza_Energia.py
│   │   ├── Actualiza_Cuadro0.py
│   │   ├── Actualiza_SC_CO.py
│   │   ├── Actualiza_Access_P9.py
│   │   ├── Carga_Retiros.py
│   │   └── Prorratear.py
│   └── Reemplazos REUC/           usa __config__/reemplazos_reuc.json
│       └── ActualizaRemplazos.py  y __config__/Auxiliares REUC/
├── __15min__/                     misma forma (ver su sección, al final)
│   ├── revisor/
│   ├── actualizadores/
│   └── Reemplazos REUC/
├── Herramientas/                  lo que se abre suelto
│   ├── Actualizar_desde_GitHub.py trae los cambios de GitHub
│   ├── Comparador_Etapas.py       comparadores anuales
│   ├── Comparador_Tabulado.py
│   ├── Consolidado_tabulado.py    compara dos versiones de un mes
│   ├── Exporta_Retiros.py         filtra Retiros_h.parquet a Excel
│   └── Paga-Recibe_planilla01.py  compara dos cuadros de pago
├── __comun__/                     código compartido y sus pruebas
├── __config__/                    JSON, estados y datos intermedios locales
└── 00_Salidas/                    resultados por año y mes
```

**Dos versiones, una raíz.** `Revisor_Relq/__Horario__/` es de la reliquidación
**horaria** y `Revisor_Relq/__15min__/` de la de **bloques de 15 minutos**. Cada
Revisor pone su carpeta (`DIR_VERSION`) primera en `sys.path`, porque las dos
tienen un paquete `revisor`. Comparten `__comun__/`,
`__config__/`, `00_Salidas/` y los comparadores. Todo lo que sigue hasta "El
módulo común" describe la horaria; la de 15 minutos tiene su propia sección al
final de este archivo, con lo que cambia respecto de la horaria.

`__config__/config.json` es **compartido** entre el Revisor, los 8
actualizadores y los comparadores. El noveno usa `__config__/reemplazos_reuc.json`
y deja sus insumos descargados en `__config__/Auxiliares REUC/`.
Los JSON mensuales replican `AAAA/MM Mes`; estado, rutas, parquet y vistas de los
comparadores van en `__config__/AAAA/_comparador*`. `00_Salidas/` queda reservado
para Excel y demás resultados entregables.

---

## Cómo se conecta todo

```
                     02 Consolidado_Tabulado  ← la fuente de casi todo
                       │
   Actualiza_datos ────┤            Actualiza_Energia ──→ 03b ENTRADA_SOB.mdb
   (FD + consolidado   │                              └─→ Consolidado_AAMM
    + prorrata)        │
        │              └── Actualiza_Data_Access ──→ 03b ENTRADA_SOB_SSCC.mdb
        ↓                        ▲ (motor reutilizado por Energia y P9)
   Cálculo_SobrecostosSSCC
   planillas 3 / 5 / 6           Actualiza_Access_P9 ──→ Ocupar_este...mdb
        │                                                     │
        ├── Actualiza_SC_CO ──→ hoja "SC y CO" de la 5_       │
        │                                                     ↓
   Carga_Retiros ──→ SQL Server (Retiros) ──→ Prorratear ──→ Pago_Retiro_reporte_tabla
                                                              │
   ActualizaRemplazos ──→ empresas + reemplazos ──┐           │
                                                  ↓           ↓
                                     Actualiza_Cuadro0 ──→ 0_CUADROS_RELIQUIDACIÓN
                                                              (el que se va a pago)

   Revisor_Reliquidacion  ← orquesta todo: verifica V4..V17 y lanza los de arriba
                            pasándoles __config__/AAAA/MM Mes/_traspaso_actualizador.json
```

---

## `Revisor_Relq/Revisor_Reliquidacion.py`

- **Qué hace:** es la consola del proceso. Arma el árbol de archivos del mes,
  verifica por fecha de modificación (copias contra sus maestros) y por valores
  (V4…V17, con cadena de dependencias entre verificaciones), y desde cada fila lanza
  el actualizador que corresponde.
- **Consume:** todo el árbol de `02 CASO RELIQUIDACION` + `FD/`, las tres bases
  Access, `config.json` (`carpeta_base`, `ultimo_mes`, `carpetas_por_mes`,
  `carpetas_por_balance`, `proceso`, `procesos`, `_valores`).
- **Produce:** `__config__/AAAA/MM Mes/<Proceso>/` (estado y caché, por balance:
  ver `__comun__/balance.py`) y `__config__/AAAA/MM Mes/_traspaso_actualizador.json`, que
  le pasa como único argumento al actualizador que lanza.
- **Expone:** el JSON de traspaso (`origen`, `version`, `aamm`, `carpeta_reliq`,
  `planilla`, `rutas`, `nodo`, `clave_nodo`, `ruta_nodo`); `plan_traer_maestro()`
  separado del ejecutor; `cache_directorios()` como context manager;
  `CENTRALES_EMBALSE` (27); `UMBRAL_DESCUADRE_CPRT` (**1000.0**, no 500) y
  `UMBRAL_PAR_SEGURO` (100.0); `TOLERANCIA` (1.0), `TOL_PAGO_EMPRESA` (150.0),
  `TOL_SOBRECOSTO_FILA` (1.0), `TOL_MTIME` (2 s); `NODOS` (36) y `VERIFICADORES` (14).
- **Depende de:** los 9 scripts que lanza, pero solo por línea de comandos — no los
  importa. **Duplica `CENTRALES_EMBALSE` con `Actualiza_SC_CO.py`.**
- **División interna:** `revisor/archivos.py` contiene la búsqueda y el caché
  acotado de directorios; `revisor/estado.py` contiene estado mensual y caché
  persistente, con sus dependencias inyectadas. El archivo principal conserva
  todos los nombres históricos mediante imports o wrappers breves.
- **Detalles que importan:** V17 es la raíz de casi todo (si el tabulado tiene el
  sobrecosto mal calculado, todos los totales cuadran igual y el error llega al
  cuadro de pago). El caché de directorios está apagado por omisión y solo se
  enciende dentro del `with`, porque `mtime()` se usa después para decidir si una
  verificación venció. La relectura es parcial: V9 relee 1 nodo, V16 relee 13 (el
  árbol tiene 36 nodos). `cache_directorios` es una clase, no una función: al salir
  deja `self.stats = (scans, hits)` para poder decir en la bitácora cuánto se ahorró.

## `Revisor_Relq/__Horario__/actualizadores/Actualiza_datos.py`

- **Qué hace:** trae las hojas FD desde `SSCC_Desempeno*`, el consolidado tabulado y
  la prorrata de retiros, a `Cálculo_SobrecostosSSCC` y a las planillas 3, 5 y 6.
  Tres opciones: "Actualizar FD", "Traer Consolidado", "Actualizar Prorrata".
- **Consume:** `FD/SSCC_Desempeno*.xlsx|xlsm` (hojas `CT Diario`, `CPF Horario`,
  `CSF Horario`, `CTF Horario`, desde la fila 12); `02 Consolidado_Tabulado`, hoja
  `Sobrecostos`; `04 Planilla 9/Prorrata_Retiros_*.xlsx`, hoja
  `PRORRATA_HORARIA_TABULAR`.
- **Produce:** escribe en `Cálculo_SobrecostosSSCC` (`FD_CT`, `FD_CPF`, `FD_CSF`,
  `FD_CTF`, `FD_CSF_Disponibilidad`, `FD_CTF_Disponibilidad`, `SOBRECOSTOS`) y en las
  planillas 3/5/6 (`CPF_FD`, `CSF_FD`, `CTF_FD`, `FD_CPF`, `FD_CSF`, `FD_CTF`, `FD`,
  `PRORRATA_RETIROS`).
- **Expone:** el parámetro `planilla` con valores `sc`, `p3`, `p5`, `p6`; es como lo
  llama el revisor desde cada fila.
- **Depende de:** `config.json` (clave `carpeta_reliq`).
- **Detalles que importan:** la prorrata se transforma de tabla larga a matriz
  pivote, se pega desde `B8` y se borra antes `B8:EC756`; suministradores ordenados
  alfabéticamente, faltantes en 0. El "Traer Consolidado" filtra solo las filas con
  columna `C = C.Frec`. Los `.xlsm` destino tienen que estar cerrados.

## `Revisor_Relq/__Horario__/actualizadores/Actualiza_Data_Access.py`

- **Qué hace:** consolida tres Excel (SSCC, CO, CCA) en la tabla `Sobrecostos` del
  `.mdb` de `01 Sobrecostos`. Es además **el motor** que reutilizan
  `Actualiza_Energia.py` y `Actualiza_Access_P9.py`.
- **Consume:** `01 Sobrecostos/Cálculo_SobrecostosSSCC*.xlsm` (hoja
  `SOBRECOSTOS TOTAL`, B:F, desde la fila 5) — **el maestro, no la copia de
  Entregables**; `Cálculo_CO*.xlsm` (hoja `CO TOTAL`); `Consolidado_CCA*.xlsm`
  (hoja `CCA`).
- **Produce:** filas en `03b ENTRADA_SOB_SSCC_*.mdb`, tabla `Sobrecostos`, en el
  orden `Clave Año_Mes, Tipo_sobrecosto, Central, Hora Mensual, Sobrecosto`. Borra
  solo los tipos que vienen en los Excel seleccionados; los demás quedan intactos.
- **Expone:** `proceso(..., fuentes=..., borrar_todo=...)`, `leer_fuente(cfg)` (que
  respeta `cfg["filtro"]` y `cfg["cols_no_cero"]`), la verificación posterior a la
  carga, el lector de Excel por ZIP/XML (`NS_XL`, `NS_REL`, `_ENT_XML`, `_RE_ENT`,
  compartido con el Revisor), y
  `CAPACIDADES = frozenset({"fuentes_externas", "filtro_por_valores", "borrar_todo",
  "cols_no_cero", "forzar_valores"})` — **son 5**, el documento de dominio todavía
  lista 4.
- **Depende de:** driver `Microsoft Access Driver (*.mdb, *.accdb)` de la **misma
  arquitectura** (32/64 bits) que el Python que lo ejecuta.
- **⚠️ Al agregar una capacidad hay que sumarla a `CAPACIDADES`.** Si no, el script
  que la use falla con un `TypeError` raro en vez de decir "copiá el archivo
  actualizado"; y si la capacidad es un filtro, no falla nada y entran datos de más.
  Hay un `_verificar_capacidades()` que comprueba al arrancar que lo declarado
  exista de verdad en el código, porque el error ya pasó dos veces en los dos
  sentidos — y declarar de más es lo peor, porque el que importa el motor cree que
  puede usarla.

## `Revisor_Relq/__Horario__/actualizadores/Actualiza_Energia.py`

- **Qué hace:** los dos entregables de `01.a Sobrecostos de Energia`, los dos desde
  el `02 Consolidado_Tabulado`, tomando **solo SCMT y SCPC** (columna `AB`).
- **Consume:** `02 Consolidado_Tabulado`, hoja `Sobrecostos`, desde la fila 3.
- **Produce:** `03b ENTRADA_SOB_*.mdb` tabla `Sobrecostos` (origen `AA:AE`, ya en el
  orden de la tabla) y `Consolidado_AAMM`, hoja `Sobrecostos` (origen `A:G` + `I:J`
  + `H` **en ese orden**, a destino `A:J` desde la fila 2; la `H` queda al final).
- **Expone:** —
- **Depende de:** **el motor de `Actualiza_Data_Access.py`**, así que los dos `.py`
  tienen que vivir en la misma carpeta. Comprueba `CAPACIDADES` antes de usarlo.
- **Detalles que importan:** limpia `A2:J` midiendo con el `used_range` antes de
  pegar; sin eso, un mes con menos filas deja las viejas abajo y el total de la
  columna `E` (lo que suma V6) sale inflado. **Caso no cubierto:** el `DELETE` del
  Access borra solo los tipos que vienen en el Excel, así que si un mes desaparece
  SCPC del tabulado, las filas viejas de SCPC quedan; V5 lo caza pero se ve como
  descuadre de monto.

## `Revisor_Relq/__Horario__/actualizadores/Actualiza_Cuadro0.py`

- **Qué hace:** deja datos y fórmulas del cuadro cero al día. **No** llama macros ni
  refresca la tabla dinámica: eso se hace a mano.
- **Consume:** `1_CUADROS_PAGO_SSCC` (hoja `01.SSCC_Recurso_Técnico`, `I9:K`), la
  tasa de interés que se le dé, y `config.json` (`tasa_interes_por_mes`).
- **Produce:** el `0_CUADROS_RELIQUIDACIÓN SSCC` — hoja #3 (`A5:C`, `D`, `K5`,
  `L:P`, `R:U`, `O2`) y hoja `01.SSCC_Recurso_Técnico` (`A:G`, `I9`, `J:K`). Guarda
  y deja el libro abierto.
- **Expone:** —
- **Depende de:** que `ActualizaRemplazos.py` ya haya dejado las empresas y los
  reemplazos, porque la `C` es el `BUSCARV` que los aplica.
- **⚠️ El orden de los 8 pasos es la cadena de dependencias, no una preferencia:**
  `A:C → K → L:P y R:U → A:G de 01.SSCC → C → I → J:K`. Por eso la ventana no tiene
  casilleros por paso: correrlos sueltos deja el libro a medio calcular sin señal.
- **Detalles que importan:** cálculo en **manual** de punta a punta con recálculo
  explícito en cuatro puntos; las fórmulas se escriben **en inglés y con coma** por
  COM; la `D` se ajusta contra la tabla `A:C`, no contra `K`; la `Q` queda vacía a
  propósito; la tasa se guarda por mes, no suelta.

## `Revisor_Relq/__Horario__/actualizadores/Actualiza_SC_CO.py`

- **Qué hace:** reescribe la hoja **"SC y CO"** de la planilla 5, con los SC y los CO
  de los embalses y su prorrata de instrucción directa. SC arriba, CO abajo.
- **Consume:** `Calculo_SobrecostosSSCC` hoja `SOBRECOSTOS` (`S`,`T`,`U`,`V`,`W` y
  `AU:BJ`, desde la fila 7) y `Calculo_CO` hoja `PRORRATA CO` (`B`,`D`,`F:G` y
  `BM:CB`, desde la fila 7).
- **Produce:** planilla 5, hoja "SC y CO", desde la fila 9: `C:G`, `I:X` (prorrata,
  16 columnas) y las fórmulas `Y:AB` y `AD:AF`.
- **Expone:** `CENTRALES_EMBALSE` — 27 unidades, con ANGOSTURA-1/2/3.
- **Depende de:** nada del repo por import.
  **⚠️ Duplica `CENTRALES_EMBALSE` con `Revisor_Reliquidacion.py`** — al tocar la
  lista hay que cambiarla en los dos, con el nombre exacto del origen.
- **Detalles que importan:** **los dos bloques se reescriben siempre**, aunque se
  elija uno solo: el CO va debajo del SC, así que si los SC cambian de largo el CO
  tiene que correrse. El que no se eligió se lee del propio destino por la columna
  `D` (`SCCF` / `CO`). La `AC` queda afuera de las fórmulas: hay que tratar `Y:AB` y
  `AD:AF` por separado, nunca un `Y:AF` corrido. La Clave Año_Mes de los CO sale de
  los SC (no viene en el origen); si no hay SC, la que ya tenía el destino; si
  tampoco, el mes de la ventana.

## `Revisor_Relq/__Horario__/actualizadores/Actualiza_Access_P9.py`

- **Qué hace:** carga el `.mdb` de la planilla 9 desde las planillas 3, 5 y 6.
  Reemplaza a `para ricardo.py` + `archivo_de_configuracion.yaml`. Una casilla por
  planilla; al marcar una se actualizan sus sobrecostos **y** sus propietarios.
- **Consume:** planilla 3 (hoja `DB`, `BC:BG` desde la fila 3; propietarios `M`/`L`),
  planilla 5 (`CÁLCULO_CRA`, `AQ:AU` desde la 9; `EMPRESAS`, `B`/`C`), planilla 6
  (`ENERGIA_Y_CALCULO_CO_ERNC` `AY:BC` desde la 9 y `CALCULO_REA_CENTRAL` `AT:AX`
  desde la 10; `CONSUMOS_PROPIOS`, `B`/`H`).
- **Produce:** `Ocupar_este_para_Reliquidacion_*.mdb`, tablas de sobrecostos y de
  propietarios, **vaciadas completas una sola vez** antes de insertar. Opcionalmente
  `df_ricardo_salida.xlsx` junto al `.mdb`.
- **Expone:** —
- **Depende de:** el motor y la verificación de `Actualiza_Data_Access.py`. Exige
  las **5** capacidades (`fuentes_externas`, `filtro_por_valores`, `borrar_todo`,
  `cols_no_cero`, `forzar_valores`) y si falta alguna corta con un mensaje que dice
  cuál y que hay que copiar el archivo actualizado al lado. `Actualiza_Energia.py`
  solo exige las dos primeras.
- **Detalles que importan:** la `Clave Año_Mes` del origen **no se usa** (viene mal,
  siempre `23xx`): se pisa con el mes sacado del nombre de los archivos. Los bloques
  se leen **por posición, no por nombre de columna** (un `pd.concat` alinea por
  nombre y un encabezado escrito distinto desalineaba el `INSERT`). Transacción única
  con rollback. Modo SOLO MIRAR por defecto. **Una sola fila por central**, comparando
  normalizado: si hay dos empresas distintas gana la primera en el orden 3→5→6 y se
  avisa. Las centrales **sin** propietario se conservan (se cortan por la columna de
  la central, no por la de la empresa); una central sin dueño no es error, lo es una
  central **con monto** sin dueño, y eso lo caza V12. El bloque BESS del script viejo
  no se incluye.

## `Revisor_Relq/__Horario__/actualizadores/Prorratear.py`

- **Qué hace:** automatiza en SQL Server lo que se hacía a mano en Management
  Studio. Está como botón en los **tres** `.mdb`.
- **Consume:** el `.mdb` que corresponda (**solo lectura**): tablas
  `Central_Empresa_Actualizada` o `Central_Empresa`, `Sobrecostos`, `TIPOS`; y la
  vista `dbo.[10_Pago_retiros]` de la base de sobrecostos.
- **Produce:** en la base de sobrecostos, `Central_Empresa`, `Sobrecostos`, `TIPOS`
  importadas, y `Pago_Retiro_reporte_tabla` armada con el `SELECT … INTO … GROUP BY`.
- **Expone:** los dos escenarios, que van **de a pares** — Normal (`02_RETIROS` +
  `05_SOBRECOSTOS`) y Reliquidación (`14_RETIROS_RELIQUIDACION` +
  `16_SOBRECOSTOS_RELIQUIDACION`). En la ventana se elige el escenario, no las bases
  sueltas, porque elegir mal significa prorratear contra los retiros equivocados.
- **Depende de:** que `Carga_Retiros.py` haya cargado los retiros del mes;
  `ruta_nodo` del JSON de traspaso para saber a cuál de los tres `.mdb` le dieron.
- **Detalles que importan:** **lo primero que comprueba es el mes** — prorratear
  contra los retiros de otro mes no da error, da un resultado mal que se ve
  plausible. Corta si el mes del Access no está entre los retiros, si el Access
  tiene más de un mes, o si `Retiros` está vacía. Comprueba que la vista y las tres
  tablas existan **antes de borrar nada**. Modo SOLO MIRAR por defecto. Si falla
  después del borrado la base queda incompleta: hay que volver a correrlo.

## `Revisor_Relq/__Horario__/actualizadores/Carga_Retiros.py`

- **Qué hace:** carga `Retiros_h.parquet` a SQL Server. Es el único script que
  escribe en una base y no en un Excel.
- **Consume:** `04 Planilla 9/Retiros_h.parquet`; `config.json` (`retiros_base`).
- **Produce:** tabla `Retiros` en `SRV-DTE`, base `02_RETIROS` o
  `14_RETIROS_RELIQUIDACION` (**sin tilde** en el código; el documento la escribe con
  tilde en un lado y sin tilde en otro). Driver `ODBC Driver 17 for SQL Server`,
  conexión de confianza. **Siempre `TRUNCATE`** y carga de cero, en trozos de
  `CHUNK` = 50.000, verificando que la cuenta cuadre. La hora del cambio por omisión
  es la 145.
- **Expone:** la casilla «Cambio de hora (−)» y la hora del mes.
- **Depende de:** la ruta del parquet, que puede venir del revisor.
- **Detalles que importan:** los nombres de columna no se escriben igual en todos
  lados (`Clave Año_Mes` / `Clave_Anio_Mes` / `Clave_anio_mes`): se resuelven
  comparando normalizado y tratando `ANIO` como `ANO`, y **se renombran las del
  parquet a como se llaman en la tabla** antes de cargar, porque `to_sql` mapea por
  nombre. Si el parquet trae una columna que la tabla no tiene, aborta antes de
  tocar la base. El cambio de hora empuja una hora todo lo que esté desde la hora que
  no existe; **el parquet no se modifica**. No la aplica si el archivo ya viene
  corrido (la hora del cambio no existe en los datos) ni si el mes está completo.

## `Revisor_Relq/Herramientas/Comparador_Etapas.py`

- **Qué hace:** consolida y compara por central y hora los sobrecostos de los dos
  Access de las etapas Definitivo, Rpre y Rdef para los doce meses de un año.
- **Consume:** los `.mdb` de cada etapa, el JSON mensual de traspaso del Revisor,
  el `config.json` compartido y el maestro vigente de central/empresa.
- **Produce:** parquet, vistas, estado y rutas en
  `__config__/AAAA/_comparador/`; Excel mensual en `00_Salidas/AAAA/MM Mes/` y
  consolidado anual directo en `00_Salidas/AAAA/` (sin subcarpeta — ahí no
  queda nada más que los `.xlsx`).
- **Expone:** `cdir(anio)`, `ruta_json_mes(aamm)`, `path_excel_mes(aamm)` y el
  bloque propio `comparador_etapas` del JSON mensual.
- **Depende de:** `__comun__/salidas.py`; la carpeta del Revisor es la de arriba.
- **Detalles que importan:** el hilo de trabajo comunica log, estado, progreso y
  repintado mediante una cola; solo el hilo principal toca tkinter. **`pintar()`
  no toca el disco**: lee `self.instant`, la instantánea que `instantanea_mes()`
  calcula en el hilo de fondo. Sin eso cada click repetía más de cien `is_file()`
  contra el NAS y marcar una casilla tardaba lo mismo que la búsqueda entera.

## `Revisor_Relq/Herramientas/Comparador_Tabulado.py`

- **Qué hace:** compara sobrecosto, generación, CV, CMg y USD entre Definitivo,
  Rpre y Rdef, por central y hora, desde los Consolidados Tabulados de un año.
- **Consume:** Consolidados Tabulados, JSON mensuales, el `config.json` compartido
  y `__config__/AAAA/_comparador/rutas.json` del comparador de Access.
- **Produce:** parquet de variables, vistas, estado y rutas en
  `__config__/AAAA/_comparador_tabulado/`; Excel mensual en
  `00_Salidas/AAAA/MM Mes/` y consolidado anual directo en `00_Salidas/AAAA/`
  (sin subcarpeta).
- **Expone:** `cdir(anio)`, `dir_parquet(anio)`, `ruta_json_mes(aamm)` y
  `path_excel_mes(aamm)`.
- **Depende de:** `__comun__/salidas.py` y, para no pedir las mismas
  carpetas dos veces, del `rutas.json` de `_comparador` **del mismo año**.
- **Detalles que importan:** el hilo de trabajo se comunica con tkinter mediante
  una cola; un detalle que supera el límite de Excel continúa en hojas `_2`,
  `_3`, etc. Antes de calcular `hora_mes` se advierte si faltan días u horas o si
  el total mensual no corresponde a un mes completo (incluido cambio de hora).
  Cada fila del Excel lleva `Fecha` y `Hora Dia` además de `Hora Mensual`, para
  ubicar la diferencia en el calendario sin tener que contar horas; las tres
  columnas van juntas al principio y quedan inmovilizadas. Un parquet escrito por
  una versión anterior (sin `fecha` ni `hora_dia`) se marca **desactualizado** y
  se reconsolida solo.
  **`pintar()` no toca el disco**: lee `self.instant`, la instantánea que
  `instantanea_mes()` calcula en el hilo de fondo; y el esquema de cada parquet
  se recuerda por firma del archivo (`__comun__/comparadores.py`,
  `CachePorArchivo`), en vez de releerse 36 veces por repintado.

## `Revisor_Relq/Herramientas/Consolidado_tabulado.py`

- **Qué hace:** compara el sobrecosto por central y hora entre dos Consolidados
  Tabulados elegidos a mano (hoja `Sobrecostos`), separando SSCC (`C.Frec`) de
  BAEN (`OTRO`, `SCMT`). Corrige la hora mensual después de un día de 25 horas.
  No confundir con `Comparador_Tabulado.py`, que es anual y consolida a parquet.
- **Produce:** `Comparacion_Consolidado_tabulado_<v1>_<v2>.xlsx` y
  `Comparacion_<v1>_<v2>.html`, en `00_Salidas/AAAA/MM Mes` según el AAMM del
  primer archivo, o en la carpeta que se elija. El HTML necesita internet
  (carga Chart.js).
- **Depende de:** `__comun__/` (config, salidas); guarda en `"Consolidado_Tabulado"`.

## `Revisor_Relq/Herramientas/Paga-Recibe_planilla01.py`

- **Qué hace:** cruza por empresa y concepto lo que RECIBE en el caso base con lo
  que PAGA en el publicado (hoja `01.SSCC_Recurso_Técnico`). El orden importa.
- **Produce:** `Paga_CasoBase_AAMM.xlsx`, en `00_Salidas/AAAA/MM Mes` según el
  AAMM del publicado, o en la carpeta que se elija.
- **Depende de:** `__comun__/` (config, salidas); guarda en `"Paga_Caso_base"`.

## `Revisor_Relq/Herramientas/Exporta_Retiros.py`

- **Qué hace:** filtra `Retiros_h.parquet` con DuckDB, sin cargarlo entero, y
  exporta resumen, perfil horario y detalle. Un detalle grande va a CSV.
- **Produce:** `Retiros_<fecha>_<hora>.xlsx` en la carpeta que se elija.
- **Depende de:** `__comun__/config.py`; guarda en `"Exporta_Retiros"`.

## `Revisor_Relq/Herramientas/Actualizar_desde_GitHub.py`

- **Qué hace:** baja el zip de una rama de GitHub, lo compara con la carpeta
  local y copia encima lo que se deje marcado. Copia de la herramienta del mismo
  nombre de `Balance_SSCC`.
- **Consume:** la API pública de GitHub (lista de ramas) y el zip de la rama. El
  repositorio es público: no usa token. Si pasa a privado, deja de funcionar.
- **Produce:** los archivos marcados, y `__config__/actualizar_github.json` (la
  última rama elegida).
- **Expone:** `en_alcance()` decide qué viaja (`CARPETAS_ALCANCE` menos
  `EXTENSIONES_FUERA`, `PREFIJOS_FUERA` y `CARPETAS_PROTEGIDAS`).
- **Depende de:** nada del repositorio, a propósito: es la que trae `__comun__/`.
- **Ojo:** nunca borra. Un archivo eliminado o renombrado en GitHub queda en el
  PC con su nombre viejo.

---

## `Revisor_Relq/__Horario__/Reemplazos REUC/ActualizaRemplazos.py`

- **Qué hace:** arma la tabla de empresas con RUT y la de reemplazos, y las escribe
  en la hoja `EMPRESAS` del cuadro cero. Hace bastante más de lo que dice el
  documento de dominio: además descarga los datos del REUC solo y busca en el disco
  T: los dos archivos grandes que necesita.
- **Consume:**
  - `datos_reuc_*.xlsx` y `datos_reuc_reemplazos_*.xlsx` — **los descarga solo**
    desde `reuc.coordinador.cl` con **playwright** (pide `pip install playwright` y
    `playwright install chromium`); si no está, se pueden bajar a mano.
  - `Reemplazos forzados*.xlsx`, hoja `Reemplazos forzados`, columnas
    `Reemplazada` / `Reemplazante`. Se copia del último mes reliquidado y se
    confirma.
  - `Cuadros de Pago_Balances_SEN_*_Simplificado_def.xlsb` — de PLABACOM, buscado
    bajo `T:\Facturacion\Plabacom` con el patrón `balances_sen.*simplificado.*\.xlsb$`.
  - `1_CUADROS_PAGO_SSCC_*.xlsm` — buscado bajo `T:\Facturacion`, con búsqueda
    conjunta por mes (`MESES_ES`, `MESES_ABR`). **No** es el de `00 Entregables` que
    tiene el revisor; sigue sin confirmarse si es el mismo archivo, y por eso el
    revisor manda `cuadro_1` en el JSON pero el script no la usa.
- **Produce:** `Reemplazos_AAAAMMDD_SSCC.xlsx` (el entregable suelto) y, en la hoja
  `EMPRESAS` del cuadro cero, `B:C` = EMPRESA / RUT y `H:I` = Reemplazada /
  Reemplazante. **Los dos bloques se limpian antes de pegar, conservando el formato
  de las celdas.**
- **Expone:** —
- **Depende de:** `pandas`, `xlwings` y `playwright` (este último opcional). Su
  **propio** `reemplazos_reuc.json`, en `__config__/`, no el compartido.
- **Correo del REUC:** se guarda en `reemplazos_reuc.json` (clave `correo_reuc`,
  por PC+usuario) y se escribe solo en el campo del login cuando se abre el
  navegador, sin pisar lo que la persona haya empezado a escribir; si lo escribe
  ella, queda recordado para la próxima. **La clave nunca se guarda ni pasa por
  el script:** se escribe en la página real del REUC, dentro del navegador, que
  además sigue abriéndose sin perfil ni cookies persistidas.
- **Carpeta de auxiliares:** `__config__/Auxiliares REUC/`, compartida por todos
  los usuarios: ahí caen los `datos_reuc_*` descargados y ahí se busca
  `Reemplazos forzados*`. Antes estaba al lado del `.py`
  (`Reemplazos REUC/Auxiliares/`); esa carpeta ya no se lee ni se escribe, solo
  se mira para **avisar** que quedaron archivos por mover — el script no los
  mueve solo, igual que con el resto de `__config__`. Lo único que se corrige
  solo es la ruta guardada en el config si apuntaba a la carpeta vieja.
- **⚠️ Orden corregido:** los reemplazos forzados se aplican **antes** del cruce con
  el registro de empresas. Aplicándolos después, las filas sin RUT ya se habían
  descartado y un forzado nunca podía arreglar el nombre que no coincidía: la alerta
  volvía todos los meses y la empresa desaparecía del entregable en silencio (3
  empresas por $6.000 salían como $3.000). El mapa se aplica dos veces, así que un
  `Reemplazante` que sea a la vez `Reemplazada` salta dos escalones; el script lo
  avisa en el log.

---

## Versión 15 minutos — `Revisor_Relq/__15min__/`

Nació como copia de la horaria (2026-10-22) y se adapta de a poco, a
medida que la usuaria necesita cada actualizador. **Lo que no se describe acá
es igual que en la horaria** (Cuadro0, ActualizaRemplazos
y el paquete `revisor/`, salvo lo indicado).

- **Lo que no existe en 15 minutos y se sacó:** detalles diarios, CCA, 02
  Consolidado_Tabulado y las tres bases Access, con sus nodos, las
  verificaciones V4, V5, V6, V12 y V17, y los actualizadores
  `Actualiza_Data_Access`, `Actualiza_Energia`, `Actualiza_Access_P9` y
  `Prorratear`.
- **Config propio:** los cinco scripts de esta versión leen y escriben
  `config.json` y `reemplazos_reuc.json` **solo dentro de la clave
  `"modo_15min"`**, con la misma forma que el archivo entero. Lo de afuera es
  de la horaria. Está en los envoltorios de cada script (`SECCION_CONFIG`), no
  en `__comun__/`. Lo comprueba `Revisor_Relq/__15min__/revisor/test_seccion_config.py`.
- **Carpetas por mes compartidas:** `__config__/AAAA/MM Mes` y
  `00_Salidas/AAAA/MM Mes` son las mismas para las dos versiones; no chocan
  porque un mes es de un solo modo.
- **Comparadores:** siguen siendo de la horaria y buscan
  `Revisor_Reliquidacion.py`, o sea `Revisor_Relq/`.
- **Tampoco se usan en 15 min** (usuaria, 2026-10-23): la carpeta `01.a
  Sobrecostos de Energia` (Consolidado_AAMM y Pago_Sobrecostos, con su V7),
  `00 Entregables/02 Costo de Oportunidad` y el `Retiros_h.parquet` (con
  `Carga_Retiros.py`, que se borró). El árbol queda en 20 nodos.
- **Pendiente** (ver `BITACORA.md`): qué reemplaza el "Traer Consolidado", el
  `Prorratear` y las comprobaciones contra los `.mdb`.

### `Revisor_Relq/__15min__/actualizadores/Actualiza_SC_CO.py` — hoja "SC y CO" en 15 min

- **Cómo se usa (2026-10-28):** ya **no es un botón aparte** del Revisor. Es
  una casilla más de la planilla 5 en la ventana de `Actualiza_datos.py`
  («Actualizar SC» y «Actualizar CO», junto con FD y prorrata), que importa
  este archivo y llama a **`actualizar_en_libro(app, wb_d, rutas, hacer,
  aamm_respaldo, log, progreso)`** sobre el mismo libro abierto, después de FD
  y prorrata. Esa función no cambia el modo de cálculo, no recalcula ni
  guarda. `ejecutar()` y la ventana propia siguen funcionando solos (abren,
  llaman a `actualizar_en_libro`, recalculan y guardan). **Los dos `.py`
  tienen que estar en la misma carpeta.**

- **Metodología:** la del CRA de `Balance_SSCC` (trazabilidad v5, §6.6),
  confirmada por la usuaria el 2026-10-23. SC arriba, CO abajo, desde la fila
  9, solo embalses.
- **SC** — `Cálculo_SobrecostosSSCC`, hoja `SOBRECOSTOS`, fila 7: `S,T,U → C,D,E`;
  `F = DIA(A) & "#" & (R − (DIA(A)−1)×96)` (Clave_Bloque); `W → G`;
  **`AW:BN → I:Z`** (las 18 prorratas ID / Pmax / Real, tal cual) y en
  **`AA:AC` la suma calculada** CPF/CSF/CTF. Cada grupo de 6 viene en el orden
  CPF+, CPF−, CSF+, **CTF+**, CSF−, CTF−, así que CPF = I,J,O,P,U,V,
  CSF = K,M,Q,S,W,Y y CTF = L,N,R,T,X,Z (igual que las fórmulas del libro).
- **CO** — **`Reporte_CRA_15min_AAMM.csv`** (ya no `Calculo_CO`), en
  **`04 Planilla 9/`**, fila 2: `A,B,H → C,D,E`;
  `F = DIA(C) & "#" & E`; `I → G`; `I:Z` vacío; `AA:AC` = `J+K`, `L+M`, `N+O`.
  Se lee con `__comun__/csv_columnas.py`.
- **Fórmulas que se estiran:** `AD`, `AF:AG`, `AI` (`BLOQUES_FORMULA`). AE y AH
  no llevan fórmula y la tabla `dict_SCCO` (AT:AV) no se toca. Antes de
  escribir avisa si la fila 9 no calza con esa partición. V10 usa la misma.
- **Avisos:** más de una Clave Año_Mes, Tipo + Unidad + Clave_Bloque repetidos
  (control AI del libro), y bloques de SC fuera de 1..96 (mes con cambio de
  hora: el 96 es el del Excel y se copia tal cual).
- **Revisor 15 min:** el nodo `a_calc_co` pasó a **`a_reporte_cra`** (clave de
  traspaso `reporte_cra`). V10 compara el CO contra el CSV, revisa que
  `AA:AC` sume 1 por fila y que `AD`, `AF:AG`, `AI` cubran las filas.
  `revisor/lectores.leer_columnas_rapido` despacha los `.csv` a
  `__comun__/csv_columnas.py`.

### `Revisor_Relq/__15min__/actualizadores/Reorganiza_SC_Cfrec.py` — SC C.Frec para Coyailen (2026-10-29)

- **Qué hace:** integra el `reorganizar_sc_cfrec.py` de la usuaria, con la
  misma lógica (la salida es idéntica byte a byte a la del original). Reordena
  las columnas A..Z de la entrada a A..R. «Central» es F, o G si es embalse
  (M = 1). Las banderas K..P quedan con el nombre de la columna si valen 1. Las
  filas con generación en J (GEN TG+TV ≠ 0) de una misma configuración (F) y
  cuarto de hora (A) se unen en una, sumando Sobrecosto y Generación.
- **Consume:** `01 Sobrecostos/SC_CfrecSinFD_AAMM.csv`, el más nuevo (UTF-8 o
  cp1252), o el que manda el Revisor en la clave de traspaso `sc_cfrec`. Las
  columnas se toman **por encabezado** (`COLUMNAS`, `ubicar_columnas`), no por
  letra. Así sirven la estructura del script original y la de marzo 2026, que
  trae una columna menos antes de `Fecha` y más al final (CMg-CV, Regla
  especial, FA, ERNC). Si falta alguna, el error dice cuál. El cuarto de hora
  para agrupar es `FECHA_HORA`; si no está, se usa la columna A.
- **Fuegos adicionales sin SSCC (2026-12-28):** las filas con `FA` = 1 y todas
  las banderas CPF/CSF/CTF en 0 se descartan y se listan en el log. Llegan como
  C.Frec solo porque Pagos_finales les copia el Tipo de NUEVARENCA; su
  generación ya va en la fila base, y en el Cálculo_SobrecostosSSCC daban `#N/D`
  (antes se borraban a mano). Sin columna `FA` no se descarta nada.
- **Produce:** `01 Sobrecostos/SC_CfrecSinFD_AAMM_para_coyailen.csv`, en la
  misma carpeta, UTF-8 con BOM. Se escribe en un `.tmp` y se reemplaza.
- **Expone:** `procesar(entrada, salida=None, log)`, que devuelve
  `(ruta, filas_entrada, filas_salida, bloques)`; `buscar_entrada`;
  `ruta_salida`.
- **Revisor:** nodos `a_sc_cfrec` (entrada) y `a_sc_cfrec_coyailen` (salida,
  `crea_salida`, botón «Generar para Coyailen») en `01 Sobrecostos`.
- **Pruebas:** `actualizadores/test_sc_cfrec.py`.

### `Revisor_Relq/__15min__/actualizadores/Actualiza_Pagos_Varios.py` — pagos_varios (2026-10-28)

- **Qué hace:** reemplaza, en 15 minutos, a `Actualiza_Access_P9.py`: los mismos
  cuatro bloques de las planillas 3, 5 y 6 ya no van al Access
  `Ocupar_este...`, sino a **`04 Planilla 9/pagos_varios_AAMM.csv`**
  (`Fecha_Hora,CONFIGURACION,Central,Pago,Tipo_pago,Bloque_15min`). Sin
  Central_Empresa.
- **Consume:** las columnas se **buscan por encabezado** (2026-10-29, porque en
  abril las tablas de la 3 y la 6 se corrieron). La búsqueda mira las filas
  1–20 de A:EZ, que se leen con `fila_fin`. Busca un «Pago» y, a ≤ 8 columnas,
  «Central», «Tipo_pago» y el bloque. Para el bloque prefiere, en este orden,
  «Bloque_15min», «Bloque», «Periodo» y «Hora Mensual». «Fecha_Hora» es
  opcional: si no está, la fecha sale del bloque y el mes. Si calza más de una
  tabla, toma la más cercana a la columna fija de «Pago»
  (`ubicar_encabezado`). Si no encuentra ninguna, usa las columnas fijas de
  abril y avisa:

  | Fuente | Hoja | Fecha | Central | Pago | Tipo | Bloque |
  |---|---|---|---|---|---|---|
  | Subastas (3) | `DB` | — | BF | BH | BE | BG («Hora Mensual») |
  | CRA (5) | `CÁLCULO_CRA` | AV | AX | AY | AZ | BA |
  | CO_ERNC (6) | `ENERGIA_Y_CALCULO_CO_ERNC` | BB | BE | BF | BG | BD («Periodo») |
  | REA (6) | `CALCULO_REA_CENTRAL` | **matriz**, ver abajo | | | | |

  Cuando la tabla trae «Clave Año_Mes» en vez de fecha (la 3), la fecha se
  arma con el bloque y el mes (AAMM del nombre de los archivos o de la ventana).
  **Subastas, la hora manda (2026-12-28):** si la tabla trae además «Hora
  Mensual» (1 a 745) y el bloque cae en otra hora, se usa la Hora Mensual y se
  avisa (`bloque_en_su_hora`). En enero BI toma la hora de dos filas más abajo.
  **Solo «Hora Mensual» (2026-12-29):** si es la única columna de tiempo y no
  pasa de 745, trae la hora del mes (marzo) y cada pago se reparte en sus 4
  cuartos; si pasa, ya son bloques. En abril, si la numeración cuenta la hora
  extra (721 horas), la fecha se corre una hora desde el día de 25 horas
  (`dia_de_hora_extra`, con `revisor/cambio_hora.py`).
  **REA como matriz (2026-10-29, `leer_matriz`):** las centrales van en la fila
  11, desde la D hasta la primera celda vacía a la derecha. El día va en B13:B
  (fecha o número de día; si viene solo en la primera fila del día, se arrastra)
  y el bloque diario (1–96) en C13:C. Cada monto ≠ 0 es una fila con
  Fecha_Hora = día + (bloque−1)×15 min, Bloque_15min = (día−1)×96 + bloque y
  Tipo_pago fijo `REA`. Las filas sin bloque numérico (totales) se ignoran.
- **Reglas:** Fecha_Hora siempre `DD/MM/AAAA HH:MM`; CONFIGURACION vacía; fuera
  los pagos 0 y las centrales vacías; orden Subastas, CRA, CO_ERNC, REA; coma,
  punto decimal, UTF-8 con BOM (si no, Excel daña la Ñ), CRLF; repara y avisa
  las centrales que vienen como «CABAÃ‘A»; escritura `.tmp` + `os.replace`. Avisa si
  un bloque no calza con su fecha (`(día−1)×96 + hora×4 + min/15 + 1`: cambio
  de hora) o si una fecha no es del mes. **Subastas por hora (2026-12-27,
  `repartir_horas`):** si todos los bloques de Subastas son el primer cuarto de
  su hora (la `DB` de junio), cada fila sale como 4, con un cuarto del pago cada
  una; si ya vienen en 15 minutos no se tocan. Solo lee: ZIP/XML, con xlwings de
  respaldo.
- **Revisor 15 min:** nodo `a_pagos_varios` (`crea_salida=True`): en rojo si no
  existe, pero con el botón «Actualizar data» activo, que es el que lo crea.
  `revisor/lanzamiento.py` deja lanzar sin destino cuando el nodo es
  `crea_salida`.
- **Verificador V12** (botones «Verificar» y «detalle» en la fila del csv):
  cada fuente del csv contra el total de su RESUMEN — Subastas (los seis
  CPF/CSF/CTF ±) = planilla 3 `U7`, CRA = planilla 5 `D7`, CO_ERNC =
  planilla 6 `L7`, REA = planilla 6 `E7` (los mismos totales con que el V12
  horario cuadraba el `Ocupar_este.mdb`). Previas V9, V10, V11. Las sumas son
  `excel_col` sobre el csv (`PV_*`, hoja `(csv)`), que
  `lectores.leer_columna_excel` lee con `__comun__/csv_columnas.py`. Además
  (2026-12-27) el **reparto por suministrador**: `planilla4._reparto` multiplica
  el csv, bloque por bloque, por la `PRORRATA_RETIROS` pegada en la 3, la 5 y la
  6 y lo compara con el PAGA de su RESUMEN. El total no veía un pago puesto en
  otro cuarto de hora.
- **Validado** contra el `pagos_varios_2609.csv` de la usuaria (planillas
  sintéticas con esos datos): mismas 40.248 filas, orden, centrales, tipos,
  bloques y totales por tipo. Pruebas: `actualizadores/test_pagos_varios.py`.

### `Revisor_Relq/__15min__/actualizadores/Actualiza_Cuadro1.py` — planilla 1 (2026-10-29)

- **Qué hace:** arma la hoja `01.SSCC_Recurso_Técnico` del `1_CUADROS_PAGO`
  apilando los pagos por empresa de la **planilla 4** (todas las hojas
  `PAGO_EMPRESAS_*`: tipo en `B1`, combinada `B1:D1`; tabla `A3:D` Empresa,
  RECIBE, PAGA, Paga+Recibe, sin la fila TOTAL, con las filas en 0) y, si se
  elige, de la **planilla 8** (`8_REMUNERACIÓN_CONTROL_CONTINGENCIAS`, hoja
  `RESUMEN` desde la fila 9: C tipo, D empresa, E recibe, F paga, G neto).
- **Destino** desde la fila 9: `B` tipo, `C:F` empresa / recibe / paga / SEN,
  **sin las filas con RECIBE y PAGA en 0** y con CO_ERNC escrito `CO ERNC`
  (`nombres_de_la_1`, 2026-12-27: así lo busca `RESUMEN!C12`); `A` y `G` fórmula, estiradas o
  cortadas; **`I:K`** empresa / paga / recibe (suma de todos los tipos) con
  tres fórmulas de matriz dinámica en `I9`, `J9`, `K9` (`UNIQUE`/`FILTER`/
  `SUMIF` sobre `I9#`, escritas con `Formula2`), sin vacíos ni empresas con
  total 0, y rangos `$C$9:$C$<última>` (antes fijos a 4346); se limpia todo
  `I9:K` hacia abajo para que derramen. `F3:G5` también al largo de la tabla.
- **Hoja `RESUMEN` (2026-12-27, `guardar_anterior`):** antes de traer los datos,
  `C10:C28` se copia como valor en `E10:E28` y `F10:F28` queda con `=E-C`
  (anterior menos nuevo). Una segunda copia dejaría `F` en 0, así que es la
  casilla «Actualizar RESUMEN», sin marcar de fábrica; sin ella no toca `E` ni `F`. Al final `revisar_resumen`
  avisa si `F` da 0 en todas las filas o si un tipo con monto quedó en 0.
- **4 y 8 por separado:** ventana chica con dos casillas. La que no se marca
  se conserva de la planilla 1, reconociendo sus filas por el tipo (columna B)
  contra los tipos de la planilla 4 (sus `B1`) y de la 8 (su columna C),
  comparando con `clave_mayusculas` (`CO ERNC` = `CO_ERNC`). Sin el archivo
  de la 8, es de la 8 todo lo que no sea de la 4. Filas de ninguna de las dos
  (formato viejo) se descartan y se avisa. Orden: la 4 y después la 8. La
  planilla 4 hace falta siempre (de ahí salen los tipos que se conservan).
- **Lectura** de las planillas 4 y 8 sin Excel (ZIP/XML; la 4 real de 27 MB en
  0,2 s); escritura de la 1 con xlwings, cálculo manual, recalcula y guarda.
- **Revisor 15 min:** botón «Actualizar data» en la fila de la planilla 1;
  nodo nuevo `a_8_cc` (`00 Entregables/8_REMUNERACIÓN_CONTROL_CONTINGENCIAS*`);
  claves de traspaso `p4`, `p8`, `cuadro_1`.
- **Pruebas:** `actualizadores/test_cuadro1.py`. Probado además contra los
  archivos reales de 2601 que mandó la usuaria (no versionados), con la
  escritura simulada.

### `Revisor_Relq/__15min__/Reemplazos REUC/ActualizaRemplazos.py` — sin correo ni Playwright (2026-10-30)

- Igual que el horario, **sin el correo del REUC**: no hay campo en la ventana,
  no se escribe solo en el login ni se recuerda en `reemplazos_reuc.json`
  (la clave `correo_reuc` que ya esté ahí queda, nadie la lee).
  El login se hace a mano en el navegador.
- **Descarga sin Playwright (2026-10-29):** Cloudflare detectaba el Chromium
  automatizado y la verificación fallaba. Ahora «Actualizar data REUC» abre el
  login en el **navegador por defecto**, pide Aceptar cuando la sesión está
  lista, abre los dos links de export ahí mismo y mira la carpeta Descargas
  (`carpeta_descargas()`, la del registro de Windows si se movió). Cuando
  `datos_reuc*.xlsx` y `datos_reuc_reemplazos*.xlsx` llegan y su tamaño deja de
  cambiar, los mueve a `__config__/Auxiliares REUC/` borrando los viejos.
  `descargar_reuc(carpeta_destino, log, espera_descarga_seg=300, carpeta_bajadas,
  abrir)`. Ya no hace falta `pip install playwright`. Si el navegador guarda en
  otra carpeta, se avisa y se mueve a mano. La horaria sigue con Playwright.
- **Reporte_SEC (2026-10-29):** el export de empresas (`exportar_reuc`) ahora
  se llama `Reporte_SEC_*.xlsx` (antes `datos_reuc_*.xlsx`); el de reemplazos
  sigue `datos_reuc_reemplazos_*.xlsx`. `procesar_datos` lee el `Reporte_SEC_*`
  más nuevo (mismas columnas: A razón social, C RUT, columna `Rut`). Al bajar
  uno nuevo se borran también los `datos_reuc_*` viejos de auxiliares.
- **Hoja de reemplazos:** ya no se exige `pyexcel_sheet1`. `hoja_con_columnas`
  toma la primera hoja que tenga `COLUMNAS_REEMPLAZOS` (Rut, Rut Reemplazante,
  Empresa, Reemplazada Por, Fin de Reemplazo); si ninguna, el error lista hojas
  y columnas del archivo.

### `Revisor_Relq/__15min__/actualizadores/Actualiza_Cuadro0.py` — sin tasa (2026-10-29)

- Igual que el horario, salvo que **la tasa (O2) no se pide ni se escribe**:
  queda la del Excel y el log anota su valor. Fuera `leer_tasa_guardada`,
  `guardar_tasa`, `paso_tasa`, el campo de la tasa y el del mes (que solo
  servía para guardarla); `op` es `{"guardar": bool}`. La clave
  `tasa_interes_por_mes` que ya esté en `config.json` queda, nadie la lee.
- Todas las ventanas de la versión 15 min (Revisor y actualizadores) **no
  tienen barra de progreso**: solo el tiempo y el estado.

### Revisor 15 min: planilla 9, V15 y entregables (2026-10-29)

- **Planilla 9** = `00 Entregables/9_Pagos_Retiros_AAMM_*.csv` (nodo
  `a_9_pagos`, `.csv`). **V13** (total A/B = D/E de su hoja VERIFICADORES) se
  sacó. `P9_TOTAL` = suma de J del csv.
- **V15**: pago por suministrador y tipo de pago, planilla 9 (csv, fila 2:
  E suministrador, H tipo, J pago) contra la planilla 1 (B tipo, C empresa,
  E PAGA), en magnitud y con `TOL_PAGO_EMPRESA`; **EDAC-BF fuera**
  (`excluir_conceptos`, nuevo en `pago_por_empresa`). Previas V14 y V12.
- **V15, total por tipo de pago (2026-11-23, `pago_por_concepto`):** la
  planilla 9 (csv, H tipo, J pago) sumada por tipo contra
  `01.SSCC_Recurso_Técnico` del 1_CUADROS (B concepto, E PAGA) sumada por
  concepto, en magnitud y con la tolerancia de V14 (`TOL_PAGO_EMPRESA` o
  `TOL_PAGO_REL` del monto, 2026-12-27; también el total de RESUMEN). Es la pareja de
  `pago_por_empresa`: las dos planillas prorratean distinto, así que por
  empresa pueden diferir y el total de cada tipo igual tiene que coincidir.
  Nombres con `clave_concepto` (`CO ERNC` = `CO_ERNC`); `equivalencias`:
  el C.Frec de la 9 es el SC_SSCC de la 1. Fuera SCMT y OTRO (van por otro
  camino, usuaria) y EDAC-BF; los tipos de un solo lado se informan, no fallan.
  No usa la hoja RESUMEN. Sale de la revisión de 2601 (CRA del cuadro de pago
  distinto del de la planilla 9).
- **V15, total de RESUMEN (2026-11-23):** `C10 + C11 + C12 + C14 + C15 + C16
  + C17:C25` = `P9_TOTAL_P1` (la 9 sin SCMT ni OTRO). `excel_col` acepta
  `excluir_filtro`: suma todo menos esos valores, para que un tipo nuevo de la
  9 entre igual. La horaria sigue con `C12 + C14 + C15 + C17:C25`.
- **Bitácora de la ventana (2026-12-27, `revisor/registro.py`):** qué se pinta
  (`clasificar_linea`: el título de una comprobación va con ≤ 4 espacios; más
  adentro, `>>` y `OK` son filas de su detalle y las que cuadran van sin color),
  el resumen «QUÉ FALLÓ» del final y los enlaces a cada comprobación. Pruebas:
  `revisor/test_registro.py`.
- **V14 (2026-12-26, `revisor/planilla4.py`, tipo `planilla4`):** la planilla 4
  contra sus orígenes, por empresa y tipo de pago. La 4 de 15 min no tiene
  VERIFICADORES: trae `PAGO_EMPRESAS_<tipo>` (B1 tipo; A empresa, B RECIBE,
  C PAGA), `PAGO_RETIRO` (A mes, E suministrador, H tipo, J pago),
  `PAGO_Configuracion` (SC_SSCC + CO por central) y `Configuracion Empresa`.
  Modos: `mes` (los retiros son del AAMM del nombre; el mes anterior solo en
  BESS), `totales`, `retiros` (PAGA contra `PAGO_RETIRO` y contra la 9),
  `configuracion`, `centrales` (RECIBE contra `pagos_varios`), `resumen`
  (3 Subastas juntas, 5 CRA, 6 REA y CO_ERNC, 11 BESS) y `cuadro1` (V15).
  Las tablas de los `RESUMEN` se ubican por los encabezados RECIBE/PAGA y la
  columna del total que usan V9, V10 y V11; si no se reconocen queda SIN DATOS,
  nunca OK. Tolerancia: 150 pesos o `TOL_PAGO_REL` (1e-7) del monto.
  Cuando V14 no cuadra, `revisor/diagnostico_planilla4.py` escribe al final un
  resumen de causas y qué hacer (reglas fijas; no cambia el resultado): retiros
  de otro mes, otro reparto de PAGA, cambio de dueño (busca la central en
  `pagos_varios` y su fila en `Configuracion Empresa`), totales distintos, y lo
  que queda sin explicar. Va en el log, en el registro (`resumen`) y en el detalle.
  Los cambios de dueño son `casos` (uno por central) y se pueden pasar igual con
  «Saltar casos» en la fila de V14. El `resultado` guardado sigue en NO CUADRA;
  `aprobado_igual` hace que `estado_verificador` dé OK solo si están todos en
  `saltados` y no hay otra causa (`impide`). Al volver a verificar se heredan los
  que no cambiaron, monto incluido. La fila queda en amarillo, «APROBADO MANUAL».
  En PAGA es caso un suministrador que cambia por otro (`cambios_de_suministrador`:
  cambio de nombre, o hasta un cuarto de las empresas y se compensan entre ellas).
  V15 (`cuadro1`) descuenta lo saltado que ya se corrigió en la planilla 1 y avisa
  con OJO lo que falta (`descontar_saltados`); el aviso no bloquea.
  V16 revisa si el cuadro 0 corrige lo saltado (`revisor/saltados.py`, clave
  `revisa_saltados_de` del verificador): las dos empresas del caso terminan en la
  misma y el reemplazo no arrastra plata que no se saltó. Queda en
  `revision_saltados` del registro de V16; con V16 aprobada y todo corregido, la
  fila de V14 pasa a verde. «ver nota» lo explica. Tampoco bloquea.
- **Entregables directo en `00 Entregables`** (Italo, 2026-12-28,
  `revisor/entregables.py`): ya no hay maestro y copia, ni «Traer maestro». Las
  planillas 3, 5 y 6 estaban en `04 Planilla 9` (quedan prorrata, Reporte_CRA y
  pagos_varios) y Cálculo_SobrecostosSSCC en `01 Sobrecostos` (quedan los SC_Cfrec);
  este va en `00 Entregables/01 Sobrecostos`. Se usan siempre los de ahí. Si
  afuera quedó uno más nuevo (o en entregables falta), la fila sale DESACTUALIZADO en
  amarillo y aparece «Traer», que lo copia; si son iguales o el de entregables es más
  nuevo no sale nada (Italo, 2026-12-29). Los nodos
  conservan los id `a_3_p9`, `a_5_p9`,
  `a_6_p9` y `a_calc_sscc_01`, porque con ellos está guardado el estado de los meses. Los
  actualizadores usan la misma `entregables.buscar`. Pruebas: `test_entregables.py`.
- **«Actualizar nombres»** (Italo, 2026-12-29, `revisor/nombres.py`): botón del
  recuadro del balance que deja los archivos de `00 Entregables` y su
  `01 Sobrecostos` con el proceso del balance abierto. Reemplaza el que haya (pre,
  def, R01P...), lo agrega si falta y no toca el AAMM ni el `_v2`. Pregunta una vez
  con la lista; nunca pisa otro archivo. Las entradas (`01 Sobrecostos`,
  `04 Planilla 9`) no se tocan. La fecha no cambia: las verificaciones siguen
  vigentes y la caché pasa al nombre nuevo. Pruebas: `test_nombres.py`.
- **«Comprimir entregables»** (Italo, 2026-12-29, `revisor/comprimir.py`): comprime
  todo `00 Entregables` (subcarpetas y el zip de antecedentes incluidos) ahí mismo, como
  «Balance SSCC mayo 2026 - Reliquidación 01 - Preliminar.zip»; mes, año, número y
  etapa salen del balance abierto (R01P, R02D...). Los «Balance SSCC ...» anteriores
  no van adentro ni se borran: el que había pasa a «... - v1.zip», v2, etc. Pruebas: `test_comprimir.py`.

### `Revisor_Relq/__15min__/actualizadores/ventana_chica.py` — ventana común (2026-10-30)

- **Qué hace:** la ventana chica de todos los actualizadores 15 min:
  Actualiza_datos, Pagos_Varios, Cuadro0, Cuadro1, SC_CO, Reorganiza_SC_Cfrec
  y ActualizaRemplazos. El Revisor no la usa. Tiene título y descripción,
  aviso «Mes AAMM · desde el Revisor», secciones con filas de archivo (solo el
  nombre; verde/rojo/gris «se crea»; clic abre la carpeta), casillas con nota,
  estado + tiempo, un log de 6 líneas y los botones.
- **Expone:** `VentanaChica(titulo, descripcion, traspaso, ancho, alto)` con
  `seccion`, `archivo(parent, etiqueta, var, crea, sangria)`, `casilla`,
  `otra_carpeta`, `nota`, `boton`, `log`/`estado`/`progreso` (se pueden llamar desde
  cualquier hilo), `correr(trabajo, fin, boton, hilo)` e `iniciar()`.
  `texto_archivo`, `abrir_carpeta` y `fmt_tiempo` son sueltas.
- **`correr`:** con `hilo=True`, el trabajo corre en un hilo y `fin` vuelve
  por la cola al hilo de la ventana. `hilo=False` es para Actualiza_datos,
  que maneja Excel desde el hilo principal como siempre. Si el trabajo levanta
  una excepción, la traza va al log y sale una ventana de error.
- **Se importa** con `sys.path` a `Revisor_Relq/__15min__/actualizadores`; si
  falta, `_morir` lo dice. Vive en esta versión y no en `__comun__/` porque
  usa tkinter.
- **Pruebas:** `actualizadores/test_ventana_chica.py`. Las de la ventana
  necesitan pantalla (`xvfb-run`); sin tkinter, `verificar.sh` las omite.

### `Revisor_Relq/Revisor_Reliquidacion_15min.py`

- **Qué hace:** es la consola del proceso. Arma el árbol de archivos del mes,
  verifica por fecha de modificación (copias contra sus maestros) y por valores
  (V9…V16, con cadena de dependencias entre verificaciones), y desde cada fila lanza
  el actualizador que corresponde.
- **Consume:** el árbol de `02 CASO RELIQUIDACION` + `FD/` (solo Excel y el
  parquet de retiros; ya no hay `.mdb`), `config.json` (`carpeta_base`,
  `ultimo_mes`, `carpetas_por_mes`, `_valores`).
- **Produce:** `__config__/AAAA/MM Mes/` — estado, caché y
  `_traspaso_actualizador.json`, que le pasa como único argumento al
  actualizador que lanza. El CSV del CPRT va a `00_Salidas/`.
- **Expone:** el JSON de traspaso (`origen`, `version`, `aamm`, `carpeta_reliq`,
  `planilla`, `rutas`, `nodo`, `clave_nodo`, `ruta_nodo`; el `origen` sigue
  siendo `"Revisor_Reliquidacion"`, es el contrato de `__comun__/traspaso.py`);
  `plan_traer_maestro(nodo, ruta_copia, ruta_maestro, carpeta_copia)` separado
  del ejecutor; `cache_directorios()` como context manager; `CENTRALES_EMBALSE`
  (27); `UMBRAL_DESCUADRE_CPRT` (**1000.0**, no 500) y `UMBRAL_PAR_SEGURO`
  (100.0); `TOLERANCIA` (1.0), `TOL_PAGO_EMPRESA` (150.0), `TOL_MTIME` (2 s);
  `NODOS` (**25**) y `VERIFICADORES` (**7**: V9, V10, V11, V12, V14, V15,
  V16). V8 se sacó el 2026-10-30: la hoja `SOBRECOSTOS TOTAL` no trae la
  información en 15 min y salía desaprobado. La usuaria va a dar la forma
  nueva de verificar Cálculo_SobrecostosSSCC.
- **Depende de:** los 5 scripts que lanza, pero solo por línea de comandos — no
  los importa. **Duplica `CENTRALES_EMBALSE` con `Actualiza_SC_CO.py`.**
- **División interna:** `revisor/archivos.py` contiene la búsqueda y el caché
  acotado de directorios; `revisor/estado.py` contiene estado mensual y caché
  persistente, con sus dependencias inyectadas. El archivo principal conserva
  todos los nombres históricos mediante imports o wrappers breves.
- **Lo que se sacó en el modo 15 minutos:** el tipo de nodo `diarios` (y con él
  `listar_diarios`, el botón «detalle» y la detección del mes por las fechas
  AAAAMMDD), el tipo de valor `mdb` y sus lectores Access, y los tipos de
  comprobación `sobrecosto_por_fila` (era V17) y `centrales_sin_dueno` (era
  V12). V7 quedó solo con `M5 = 0`; V8 sin el `EE6 = SCAGC` del tabulado; V13
  sin la suma del `Ocupar_este.mdb` y colgando de V9/V10/V11; V14 se rehízo
  (ver arriba) y cuelga de V12.
- **Log (2026-12-28):** `actualizar()` no escribe en la bitácora salvo que haya un
  problema; el resto se ve en el árbol y en el texto de estado. El árbol y la
  bitácora van en un `PanedWindow` (`self.paneles`).
- **Cuadros con nombre (2026-12-28, V9, V10 y V11):** el tipo de comprobación `cuadro`
  (se arma con `_cuadro()`) escribe Total Recibe, Total Paga y Neto con el título
  del cuadro de la planilla, montos en CLP sin decimales. Los textos del log no nombran
  celdas ni columnas, tampoco si falla (`test_textos.py`). `"seccion"` pone el rótulo de la hoja y `"breve"` deja en un
  renglón lo que cuadra. La V12 y la V15 usan lo mismo; en las que comparan por
  tipo o por empresa, si algo falla sale solo eso (`solo_lo_que_falla`).
- **Embalses nuevos (2026-10-30, `revisor/embalses.py`):** cuando V10 encuentra
  en un origen (SC o CO) una central «-número» que no está en
  `CENTRALES_EMBALSE`, al terminar la verificación se abre una ventana
  (`_preguntar_embalses`). Para cada central se elige «Sí, agregar», «No, no
  avisar más» o «Después». Se guarda en `__config__/centrales_embalse_15min.json`
  (`agregadas` / `ignoradas`, compartido por todos y escrito de forma atómica).
  Al arrancar, el Revisor suma las agregadas a `CENTRALES_EMBALSE` y carga las
  ignoradas en `CENTRALES_IGNORADAS`, que el chequeo `centrales_en_lista` ya
  no avisa. `Actualiza_SC_CO.py` también suma las agregadas a su lista, así
  que el embalse nuevo se trae a «SC y CO».
- **Detalles que importan:** la cadena del cuadro cero es ahora
  `V16 -> V15 -> V14` (y `V15 -> V13 -> V9/V10/V11`). El caché de
  directorios está apagado por omisión y solo se enciende dentro del `with`,
  porque `mtime()` se usa después para decidir si una verificación venció.
  `cache_directorios` es una clase, no una función: al salir deja
  `self.stats = (scans, hits)` para poder decir en la bitácora cuánto se ahorró.

### `Revisor_Relq/__15min__/revisor/cambio_hora.py` — cambio de hora del mes (2026-11-24)

- Copia de `Balance_SSCC/Script/nucleo/cambio_hora.py`, sin
  `hora_mes_correlativa` (pandas). Detecta los cambios con la zona
  `America/Santiago`; sin `tzdata` usa la regla de abril/septiembre.
  `describir_periodo(aamm)` es el texto del aviso (rojo si hay cambio) y suma
  `bloques_del_mes(aamm)`: 96 por día, ±4 por hora saltada o repetida (2976
  en un mes de 31 días; 2884 en abril de 2026; 2876 en septiembre).

### `Revisor_Relq/__15min__/actualizadores/Actualiza_Sobrecostos.py` — Cálculo_SobrecostosSSCC aparte (2026-10-30)

- **Qué hace:** la ventana propia de `00 Entregables/01 Sobrecostos/Cálculo_
  SobrecostosSSCC_AAMM_*.xlsm`, separada de la de las planillas 3, 5 y 6 a
  pedido de la usuaria. Tiene dos casillas: **FD** (hojas FD_* desde
  SSCC_Desempeno) y **SOBRECOSTOS** (A7:R desde el csv para Coyailen, con las
  fórmulas de S:EH al largo de lo pegado).
- **Motor:** no tiene uno propio. Importa `Actualiza_datos.py` y llama a
  `ejecutar_en_hilo(..., "sc", fd, sobrecostos)`, o sea a
  `ejecutar_actualizacion` con COM inicializado en el hilo.
- **Revisor:** el botón «Actualizar data» de `a_calc_sscc_01` lanza este
  script. Recibe del traspaso `calculo_sscc_maestro`, `sscc_desempeno` y
  `sc_cfrec_coyailen`.

### `Revisor_Relq/__15min__/actualizadores/Actualiza_datos.py`

- **«Guardar en otra carpeta» (2026-12-28):** la casilla de `ventana_chica`
  (`otra_carpeta`), también en Actualiza_Pagos_Varios. `guardar_en` abre el
  original de solo lectura y guarda el actualizado en la otra ruta; la persona lo
  copia a donde estaba. La carpeta se recuerda en `carpeta_guardar` del
  config. Si guardar falla (con o sin la casilla), el libro queda abierto en Excel
  con los cambios y se devuelve `(False, [ruta])`. Pruebas: `test_guardar_en.py`.

- **Desde 2026-10-30** la ventana es solo para las planillas 3, 5 y 6;
  Cálculo_SobrecostosSSCC tiene la suya (`Actualiza_Sobrecostos.py`).
  `ejecutar_actualizacion` sigue aceptando `"sc"`, que es lo que usa esa
  ventana. Corre en un hilo aparte (`ejecutar_en_hilo`, con
  `pythoncom.CoInitialize`), así que la ventana ya no se congela mientras
  trabaja.

- **SOBRECOSTOS desde SC sin FD (2026-10-29):** en Cálculo_SobrecostosSSCC,
  la casilla «Actualizar SOBRECOSTOS (desde SC sin FD para Coyailen)»
  (`hacer_otro` en `sc`) pega `01 Sobrecostos/SC_CfrecSinFD_AAMM_para_coyailen.csv`
  (salida de `Reorganiza_SC_Cfrec.py`) en la hoja `SOBRECOSTOS`, A7:R, solo
  los datos. Borra en A:R lo que sobre de la pegada anterior. Los números y
  las fechas van convertidos (`valor_csv`), no como texto. Clave de traspaso
  `sc_cfrec_coyailen`. Reemplaza al «Traer Consolidado» horario.
  Después extiende o recorta al mismo largo las fórmulas de **S:EH**
  (`ajustar_formulas_al_largo`, con la fila 7 de modelo). Las columnas sin
  fórmula en la fila 7 no se tocan.
- **Filtros en el destino (2026-10-29):** antes de pegar en cada hoja destino
  (FD_*, PRORRATA_RETIROS, «SC y CO») se limpia cualquier filtro aplicado,
  en la hoja o en sus tablas (`quitar_filtros`, en `Actualiza_SC_CO.py`; las
  flechas quedan y se anota en el log). Con un filtro puesto, el pegado en
  Cálculo_Sobrecostos dejó una fila con la fecha en todas las columnas.

- **Qué hace:** trae las hojas FD desde `SSCC_Desempeno*` y la prorrata de
  retiros, a `Cálculo_SobrecostosSSCC` y a las planillas 3, 5 y 6. Dos opciones:
  "Actualizar FD" y "Actualizar Prorrata" (esta última solo en 3/5/6). El "Traer
  Consolidado" del modo horario se sacó junto con el tabulado.
- **Consume:** `FD/SSCC_Desempeno*.xlsx|xlsm` (hojas `CT Diario`, `CPF Horario`,
  `CSF Horario`, `CTF Horario`, desde la fila 12);
  `04 Planilla 9/Prorrata_Retiros_*.xlsx`, hoja
  `PRORRATA_HORARIA_TABULAR`.
- **Produce:** escribe en `Cálculo_SobrecostosSSCC` (`FD_CT`, `FD_CPF`, `FD_CSF`,
  `FD_CTF`, `FD_CSF_Disponibilidad`, `FD_CTF_Disponibilidad`) y en las
  planillas 3/5/6 (`CPF_FD`, `CSF_FD`, `CTF_FD`, `FD_CPF`, `FD_CSF`, `FD_CTF`, `FD`,
  `PRORRATA_RETIROS`).
- **Expone:** el parámetro `planilla` con valores `sc`, `p3`, `p5`, `p6`; es como lo
  llama el revisor desde cada fila.
- **Depende de:** `config.json` (clave `carpeta_reliq`).
- **Planilla 3, FD en 15 minutos:** en `CPF_FD`, `CSF_FD` y `CTF_FD` el
  bloque pegado empieza en la **F** (`F:N`, `F:L`, `F:M`; antes `D:L`, `E:K`,
  `E:L`). El origen se lee igual. Las columnas de fórmula y del rótulo fijo
  (`CPF`/`CSF`/`CTF`) solo se limpian abajo, no se extienden: la planilla
  tiene que traerlas hasta donde lleguen los datos. Las planillas 5 y 6
  siguen con los mapeos de siempre (confirmado por la usuaria); el Cálculo
  SSCC todavía no se revisó.
- **Planilla 5, hoja "SC y CO" (2026-10-28):** casillas «Actualizar SC» y
  «Actualizar CO» con sus orígenes (`Cálculo_SobrecostosSSCC` maestro y
  `04 Planilla 9/Reporte_CRA_15min*.csv`, `buscar_reporte_cra`; con traspaso,
  `calculo_sscc_maestro` y `reporte_cra`). `ejecutar_actualizacion(...,
  hacer_sc_co=["SC", "CO"])` corre el motor de `Actualiza_SC_CO.py` después
  de FD y prorrata, sobre el mismo libro, y guarda una sola vez.
- **Detalles que importan:** la prorrata se transforma de tabla larga a matriz
  pivote y se pega desde `B8`; suministradores ordenados alfabéticamente,
  faltantes en 0. **Modo 15 minutos:** la columna A del origen es el bloque de
  15 minutos (hasta 2976 filas por mes, `MAX_FILAS_PRORRATA` = 2980 con el
  cambio de hora). Antes de pegar se borra `B8:EC` hasta la fila más larga entre
  la matriz vieja (columna B corrida) y la nueva — ya no hasta la 756 fija. Las
  columnas siguen siendo `B:EC` porque a la derecha las planillas 5 y 6 tienen
  bloques de montos. Si el origen trae 745 filas o menos avisa que parece
  horario; si trae más de 2980, corta. La hoja de origen es
  **`Prorrata 15min`** (antes `PRORRATA_HORARIA_TABULAR`), con las mismas
  columnas A/B/C desde la fila 2; se acepta también con otras mayúsculas,
  espacios o guiones bajos. V9/V10/V11 del Revisor 15 min leen la misma hoja. Los `.xlsm` destino tienen que estar cerrados.
  El motor `aplicar_mapeo` todavía acepta `filtro_col`, `detectar_fin_primera_vacia`
  y `ajustar_formulas`, que hoy no usa ningún mapeo (los usaba el del tabulado).

---

## Diferencias con el documento de dominio

`docs/ESTRUCTURA_CASO_RELIQUIDACION.md` se quedó atrás en estos puntos. **Manda el
código.** Corregir el documento cuando haya oportunidad:

| Dónde | Dice el documento | Dice el código |
|---|---|---|
| V16, comprobación 6 | `UMBRAL_DESCUADRE_CPRT` = 500 | **1000.0** — es el redondeo acumulado del reparto proporcional, que crece con la cantidad de empresas; en 2312, con 481 pares, dio 31,3 pesos |
| `Actualiza_Data_Access.py` | `CAPACIDADES` tiene 4 | **5**: falta listar `forzar_valores`. Y hay un `_verificar_capacidades()` que el documento no menciona |
| Caché de directorios | "27 nodos" | el árbol tiene **36** nodos (`NODOS`) |
| `Carga_Retiros.py` | `14_RETIROS_RELIQUIDACIÓN` con tilde | **`14_RETIROS_RELIQUIDACION`** sin tilde, igual que en `Prorratear.py` |
| `ActualizaRemplazos.py` | solo pega empresas y reemplazos | además **descarga del REUC con playwright**, busca los Balances SEN de PLABACOM y el `1_CUADROS_PAGO` en `T:\Facturacion`, y genera `Reemplazos_AAAAMMDD_SSCC.xlsx`. Escribe en la hoja `EMPRESAS`, no en una hoja sin nombrar |

---

## El módulo común

Vive en `Revisor_Relq/__comun__/`; acá se lo nombra sin la carpeta.

### `__comun__/salidas.py` — **hecho**

- **Qué hace:** centraliza la raíz de `00_Salidas` (la de `__config__` está en
  `config.py`, `carpeta_config()`) y la
  estructura `AAAA/MM Mes`, compartida por el Revisor y los comparadores.
- **Expone:** `raiz_salidas()`, `partir_aamm(aamm)`,
  `nombre_carpeta_mes(aamm)`, `carpeta_anio(dir_salidas, aamm)`,
  `carpeta_mes(dir_salidas, aamm, crear=False)`,
  `carpeta_comparador(dir_salidas, anio, nombre)` y
  `carpetas_legado(dir_salidas)`.
- **Reglas:** nunca lee ni escribe en carpetas planas AAMM antiguas; las detecta
  solo para avisar. Tolera variantes existentes como `7 Julio` o `07 julio`,
  y, también con `crear=True`, reutiliza esa variante para no partir el mes en dos carpetas.
- **Pruebas:** `__comun__/test_salidas.py`, solo stdlib.

### `__comun__/balance.py` — el balance del caso, **hecho** (2026-12-23)

- **Qué hace:** la lógica del recuadro «Balance del caso» de los **dos**
  Revisores (nació en el de 15 min, 2026-11-24), copiado de la ventana del
  BESS (`Balance_SSCC/Balance_BESS.py`): casillas **Año _ Mes _ Proceso**,
  nombre y ruta del balance (clic abre la carpeta), «Ir a este balance» (azul
  si ya tiene carpeta, apagado si no), «Examinar» (rojo si falta), «Bloquear
  caso», «Ver estado guardado» y «Reiniciar este balance». Sin tkinter: la
  ventana vive en `Revisor._armar_balance` y sus métodos, que están en los
  dos Revisores; un arreglo ahí va en ambos. El aviso de cambio de hora es
  solo del de 15 min.
- **Procesos:** `PROCESOS_FIJOS` = R01P y R01D. **Para sumar uno para todos se
  agrega ahí.** Se llamaban Reliquidación Preliminar y Definitiva: al abrir el
  Revisor, `renombrar_procesos` pasa lo guardado a los nombres nuevos. Cada
  usuario suma los suyos con «+ Agregar más...» (clave `procesos`), y los que
  ya tienen un balance guardado se siguen mostrando (el «Preliminar» y el
  «Definitivo» que fueron fijos en el de 15 min). El abierto va en `proceso`.
- **Una carpeta por balance:** `carpetas_por_balance`
  (`{"2601_R01D": ruta}`), en el nivel de arriba para el
  horario y en `modo_15min` para el de 15. `carpetas_por_mes` y `ultimo_mes`
  se siguen escribiendo. Una carpeta anotada solo por mes se ofrece como
  «guardada sin proceso» (`carpeta_sin_proceso`) y «Ir a este balance»
  pregunta si es la del proceso elegido.
- **Estado por balance:** `dir_config_balance(clave)` del Revisor =
  `__config__/AAAA/MM Mes/<Proceso>/` (sin proceso, la del mes, como antes).
  `Estado` y `CacheValores` reciben esa función; su `aamm` es la clave del
  balance. La **primera** vez que un balance toma una carpeta que era del mes,
  o de otro proceso del mismo mes, se **copia** su estado (`origen_del_estado`,
  `heredar_estado`); lo de origen no se toca. El
  `_traspaso_actualizador.json` sigue en la carpeta del mes.
- **Bloqueo:** `CASO_BLOQUEADO.txt` en la carpeta del caso (quién, cuándo).
  Con el caso bloqueado no se lanzan actualizadores (`lanzamiento.py` llama a
  `avisar_si_bloqueado`), no se trae ningún maestro ni se exporta el CPRT;
  verificar sí, porque solo lee.
- **Pruebas:** `__comun__/test_balance.py`.

### `__comun__/config.py` — **hecho**

- **Qué hace:** lee y escribe el `config.json`, indexado por `<equipo>_<usuario>`.
- **Expone:** `clave_equipo()`, `leer(ruta)`, `leer_todo(ruta)`,
  `guardar(ruta, data)`, `modificar(ruta, mutador)`, `escribir_json(ruta, data)`.
- **Reglas que no cambian:** solo se agregan o actualizan claves, nunca se borra
  nada ajeno; si el archivo existe pero no se puede interpretar **no se escribe**;
  la escritura es atómica (`.tmp` + `os.replace`).
- **Pruebas:** `__comun__/test_config.py`, 14 casos, solo stdlib.
- **Dos bugs que se arreglaron al juntar las copias:**
  1. `ActualizaRemplazos.py` escribía el archivo entero **sin `.tmp`**, y si el
     config existía pero estaba roto lo pisaba con `{}`. O sea: un `config.json`
     ilegible le borraba los ajustes a los otros nueve scripts.
  2. `get_usuario` tenía versiones con y sin `try/except`. Quedó la defensiva.
- **Migración:** los doce programas que manejan configuración ya delegan acá.
  Conservan sus nombres históricos como aliases o envoltorios breves, así que
  ningún punto de llamada cambió. `ActualizaRemplazos.py` sigue usando su JSON
  propio; compartir el motor no mezcla los datos.

| Script | Estado |
|---|---|
| Revisor, 9 actualizadores y 2 comparadores | migrados |

### `__comun__/traspaso.py` — **hecho**

- **Qué hace:** centraliza el sobre del JSON opcional que el Revisor pasa por
  `argv[1]`: origen, versión máxima y normalización de `rutas`.
- **Expone:** `ORIGEN`, `VERSION_ACTUAL`, `validar(data, version_max=...)`,
  `leer(ruta, version_max=...)` y `leer_argumento(argv, version_max=...)`.
- **Regla que no cambia:** cualquier argumento ausente, archivo inválido, JSON
  roto, origen ajeno o versión futura devuelve `None`; el actualizador continúa
  funcionando solo y busca sus archivos manualmente.
- **Pruebas:** `__comun__/test_traspaso.py`, 8 casos, solo stdlib.

### `__comun__/excel_xml.py` — **hecho**

- **Qué hace:** lee columnas calculadas de `.xlsx`/`.xlsm` escaneando el ZIP y
  XML, sin abrir Excel; ante un fallo devuelve `None` para conservar el fallback.
- **Lo usan:** Revisor y `Actualiza_Data_Access.py`, mediante aliases históricos.
- **`fila_fin`** (opcional, 2026-10-29): deja de leer al pasar esa fila. Lo
  usa `Actualiza_Pagos_Varios.py` para buscar encabezados sin recorrer la hoja.
- **Pruebas:** `__comun__/test_excel_xml.py`, con un OOXML sintético.

### `__comun__/csv_columnas.py` — **hecho** (2026-10-23)

- **Qué hace:** lee un `.csv` como `{COL: {fila: valor}}`, igual que
  `excel_xml.leer_columnas_rapido`, con la fila contada como en Excel.
  Separador `;`, `,` o tabulador; coma decimal con `;`; UTF-8 o cp1252.
- **Lo usan:** el `Actualiza_SC_CO.py` y el Revisor de la versión 15 minutos
  (CO desde `Reporte_CRA_15min`).
- **Pruebas:** `__comun__/test_csv_columnas.py`, con las filas reales del
  Reporte_CRA de diciembre 2025.

### `__comun__/texto.py` y `__comun__/archivos.py` — **hecho**

- **Qué hacen:** separan normalización suave de claves estrictas y centralizan
  temporales/copias de Windows. Conservan explícitamente las variantes antiguas
  para `None` y `0`, en vez de cambiar casos límite al migrar.
- **Pruebas:** `__comun__/test_texto.py` y `__comun__/test_archivos.py`.

### `__comun__/comparadores.py` — **hecho**

- **Qué hace:** infraestructura compartida por composición: caché `scandir`,
  estado/inclusión, respaldo y hojas ajenas, helpers
  de rutas/Access y puente `ColaTk` para que workers no toquen tkinter.
- **Regla:** no contiene SQL, columnas, vistas ni lectura de dominio; Access y
  Tabulado siguen siendo motores independientes.
- **Pruebas:** `__comun__/test_comparadores.py`, incluidas cola con hilo real,
  caché, copias, estado y respaldos.

### `_morir()` se queda duplicado a propósito

Cada ejecutable define su propio `_morir()` (ventana + `SystemExit(1)`) y hace
`from __comun__ import ...` **adentro de un `try/except ImportError`**. No se
puede centralizar: es justamente lo que avisa cuando lo que falta es
`__comun__/`. Lanzados por el Revisor con `pythonw` no hay consola, así que un
`ImportError` suelto mata el script en silencio y solo se ve que la ventana
nunca apareció.

### `Revisor_Relq/__Horario__/revisor/` — Fase 4, **implementada**

Paquete interno del Revisor. `Revisor_Reliquidacion.py` sigue siendo el único
punto de entrada y el archivo literal que localizan los hermanos; reexporta
todos los nombres históricos, así que nada de afuera cambió.

- **`revisor/archivos.py`:** búsqueda de carpetas/archivos y el caché de
  directorios (`cache_directorios`, `leer_dir`, `buscar_archivo`,
  `listar_diarios`, `mtime`, `tamano`, `fmt_fecha`, `fmt_monto`,
  `iguales_mtime`). **`TOL_MTIME` vive acá y en ningún otro lado.**
- **`revisor/estado.py`:** `Estado` y `CacheValores` con sus dependencias de
  disco inyectadas, más `leer_estado_mes`. El punto de entrada las subclasea
  para conservar los constructores sin argumentos de siempre.
- **`revisor/lectores.py`:** adaptadores de lectura Excel y MDB:
  columnas con fallback openpyxl/xlwings, escaneos y diagnósticos OOXML,
  resolución de hojas, armado de tablas, inspección Access y resolución cacheada
  de los valores configurados.
- **`revisor/verificaciones.py`:** motor de los tipos de comprobación usados por
  V4…V17. No importa la ventana; recibe sus dependencias desde el punto de entrada.
- **`revisor/lanzamiento.py`:** bloqueo de destinos Excel, armado del JSON de
  traspaso y lanzamiento de actualizadores, sin importar el punto de entrada.
- **Pruebas:** `revisor/test_archivos.py`, `revisor/test_estado.py` y
  `revisor/test_lectores.py` y `revisor/test_modulos_fase4.py`, que se
  corren igual que las de `__comun__`: `python Revisor_Relq/__Horario__/revisor/test_*.py`.

La extracción de la Fase 4 está completa. Falta probar el Revisor de punta a
punta en Windows con un mes real, Excel y Access. Ver
`docs/PLAN_MODULARIZACION_TOKENS.md`.

### Lo que sigue

El generador detecta **39 nombres de constante repetidos** (la tabla completa
está al final de `INTERFACES.md`). Es una detección sintáctica, y tres de esos
nombres **tienen que** seguir repetidos: `CONFIG_PATH` y `_RAIZ_COMUN` se
calculan desde la ubicación de cada ejecutable, y los dos `TRASPASO_*` ya son
aliases del contrato único, no valores duplicados.
Entre las duplicaciones todavía reales, las que más rinden son:

| Constante | En cuántos archivos | Qué es |
|---|---|---|
| `DIR_SCRIPT` | 7 | la carpeta del script |
| `CENTRALES_EMBALSE` | 2 | el caso documentado, el único que ya obligó a defenderse con una verificación |
| `SERVER`, `DRIVER`, `CHUNK`, `LARGO_TEXTO` | 2 | la conexión a SQL Server |

**El orden de migración no es `CENTRALES_EMBALSE`**, aunque sea el caso más famoso:
es el que menos riesgo tiene de quedar mal, porque V10 lo caza en los dos sentidos.
El lector de Excel por ZIP/XML y la infraestructura duplicada de comparadores ya
se migraron. La Fase 4 dividió internamente el Revisor y queda pendiente su
validación integral en Windows, la frontera de riesgo alto que el contenedor no
puede reproducir.

El orden y los límites de las fases siguientes quedaron en
`docs/PLAN_MODULARIZACION_TOKENS.md`. Aunque una pieza tenga varios consumidores,
se migra y verifica uno antes de avanzar al próximo.
