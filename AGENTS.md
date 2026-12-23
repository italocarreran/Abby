# AGENTS.md — cómo se trabaja en este repositorio

> Documento vivo. Si en una sesión se descubre algo que la siguiente necesita saber,
> se agrega acá antes de cerrar.
>
> Léelo completo. Es corto a propósito.

---

## 1. Qué es este repositorio

Los scripts en Python con los que se hace la **reliquidación de SSCC**: un revisor,
varios actualizadores, un prorrateador y cargadores de datos. Son interdependientes
y comparten un `config.json`.

El repositorio no existe para "guardar el código". Existe para que un asistente
pueda entender el sistema **sin leerlo entero**. De ahí sale la única regla que no
se negocia:

## 2. Regla de expansión

```
1. Leer MAPA.md                       (dos páginas: qué hace cada script)
2. Leer de INTERFACES.md SOLO las entradas que hacen falta
3. Abrir completo ÚNICAMENTE el archivo que se va a modificar
```

**Dónde vive el código:** `Revisor_Relq/` es la carpeta de trabajo principal,
pero comparte su raíz con otras carpetas necesarias:

- `Revisor_Reliquidacion.py` (horario) y `Revisor_Reliquidacion_15min.py` son
  los **únicos `.py` sueltos** en la raíz de `Revisor_Relq/`. Lo que ocupa cada
  uno está en `__Horario__/` y en `__15min__/`, con la misma forma adentro.
- `Revisor_Relq/__comun__/` es el módulo compartido. Los comparadores también lo
  usan, desde ahí.
- `Revisor_Relq/__config__/` contiene todos los JSON y datos intermedios.
- `actualizadores/` tiene los 8 que el Revisor lanza por botón.
- `Reemplazos REUC/` — con ese nombre exacto, espacio y mayúsculas, porque el
  Revisor lo busca literal — tiene el noveno.
- **`__Horario__/` y `__15min__/`** son dos versiones hermanas. Al trabajar en una,
  **no tocar la otra** salvo que se pida. Ver §7, «Dos versiones».

**`__config__/config.json` es compartido** entre el Revisor, los 8
actualizadores y los comparadores. `reemplazos_reuc.json` es propio del noveno,
igual que `__config__/Auxiliares REUC/`, donde ese script deja los `datos_reuc_*`
que descarga y busca los `Reemplazos forzados*`.
Los JSON mensuales, estado, rutas, parquet y vistas también viven bajo
`__config__/`, con la misma estructura anual/mensual que corresponda. No se
guarda ningún JSON ni dato intermedio en `00_Salidas/`: esa carpeta es solo para
resultados. Un script movido tiene que seguir resolviendo la raíz compartida.

**Carpeta de programas nueva:** sumarla a `CARPETAS_ALCANCE` de
`Revisor_Relq/Herramientas/Actualizar_desde_GitHub.py`, o el usuario no la recibe
al actualizar. Lo cubre `test_actualizar_github.py`, al lado.

**No abrir los archivos vecinos "para tener contexto".** Si de verdad hace falta uno
más, pedirlo explícitamente y decir por qué. Leer de más es exactamente el problema
que este repositorio resuelve.

Para el dominio (dónde vive cada dato: hoja, celda, columna, tabla) está
`docs/ESTRUCTURA_CASO_RELIQUIDACION.md`. Es largo: buscar la sección puntual con
grep o por su encabezado, no leerlo entero.

---

## 3. Cómo se entregan los cambios

**Este repositorio lo editan dos asistentes con acceso de escritura por git:
Claude y ChatGPT.** Ninguno de los dos ve lo que hace el otro en tiempo real.

La lista concreta de qué hacer al empezar, mientras se trabaja y antes de
cerrar está en **`REGLAS.md`** — es obligatoria, no un resumen de esta
sección. Se lee entera, siempre, antes que este archivo. No se duplica acá
para no tener dos copias de la misma lista desincronizándose con el tiempo.

**Pedido de la usuaria (2026-10-29): al terminar un cambio, fusionarlo
siempre a `main`** (sin esperar que lo pida), después de dejar
`scripts/verificar.sh` en `TODO OK`. La rama de trabajo queda fusionada y se
puede borrar; avisarle cuáles.

`BITACORA.md` es el registro de qué se hizo en cada sesión y qué quedó
pendiente — lo que un `git log` no cuenta. Toda sesión que cambia algo real
le agrega una entrada, según `REGLAS.md`.

**Scripts de apoyo** (`scripts/`, se corren desde la raíz del repositorio):

- `bash scripts/sincronizar.sh` — trae `main` al día y muestra qué llegó y de
  quién. Se corre al empezar cada turno (`REGLAS.md` 3 y 3b).
- `bash scripts/verificar.sh` — `generar_interfaces.py --check` más todos los
  tests, de una vez. Tiene que dar `TODO OK` antes de cerrar (`REGLAS.md` 5).
- `bash scripts/codex_setup.sh` — solo lo corre el entorno de Codex al armar
  el contenedor. No hace falta invocarlo a mano.

**Si sos Codex y estás en la web:** tu contenedor clonó el repositorio una sola
vez, cuando se creó la tarea, y no se actualiza solo nunca. Todo lo que Claude
o el usuario hayan subido después no existe para vos hasta que corras
`scripts/sincronizar.sh`. Hacelo antes de leer nada, en cada turno. Entregás
por el botón de la tarea (Create PR contra `main`), no por `git push`, y el
mensaje de tus commits empieza con `codex:`.

La configuración del entorno de Codex que hace posible todo esto —rama base,
setup script, acceso a internet— está en `docs/FLUJO_CLAUDE_CODEX.md`. Ese
documento es para el usuario; si algo del flujo no funciona, es el lugar donde
mirar antes de improvisar.

> **Si en algún momento se vuelve al flujo original** (el usuario sube y baja
> archivos por la web, sin que un asistente tenga push directo): entregar
> siempre el archivo completo, nunca un diff ni "reemplazá la línea 240 por
> esto" — el usuario lo descarga y lo corre tal cual, y editar a mano es donde
> se cuelan los errores. Y como el repo puede estar desactualizado respecto de lo
> que el usuario corre en su equipo, conviene preguntar si la versión del repo es
> la vigente antes de modificar un script, y recordarle subir lo que confirme que
> funciona.

---

## 4. Convenciones de los scripts

Estas ya están establecidas en el código existente. **Todo script nuevo las respeta.**

- **Ventana de escritorio (tkinter)** para elegir rutas y archivos, con selectores
  tipo "examinar", indicador visual de si el archivo requerido está o no, y click en
  la ruta para abrir la carpeta.
- **Las rutas se recuerdan entre ejecuciones** en `config.json`, indexado por
  `<host>_<usuario>`. Se escribe de forma **atómica** (`.tmp` + `os.replace`) y **no
  se escribe** si el archivo existe pero no se puede interpretar: mejor perder un
  ajuste que el archivo entero. Solo se agregan o actualizan claves propias, nunca
  se borra nada ajeno.
- **Log de progreso** con timer y barra, visible durante toda la corrida.
  **En la versión 15 minutos, sin barra** (usuaria, 2026-10-29): solo el
  tiempo corriendo y el texto de estado. Un script nuevo de 15 min no la pone.
- **Ventanas de los actualizadores 15 min: chicas** (usuaria, 2026-10-30). Todas,
  menos el Revisor (el del árbol de carpetas), se arman con
  `Revisor_Relq/__15min__/actualizadores/ventana_chica.py` (`VentanaChica`). Llevan
  un título y una línea de descripción, y los archivos se muestran por nombre
  (no la ruta), en verde si están y en rojo si faltan; un clic abre la carpeta.
  Hay casillas con una nota corta, un log chico y los botones justos: la
  acción, «Carpeta…» y «Salir». Las rutas completas van al log al correr. Un
  script nuevo de 15 min usa esa ventana, sin canvas con scroll, sin un
  LabelFrame por ruta y sin textos de instrucciones.
- **Colores fijos, sin opción de tema.** Hubo un piloto de tema claro/oscuro en
  los dos comparadores y **se sacó**: repintar recursivamente el árbol de widgets
  costaba más de lo que aportaba. Los colores de estado son los históricos y
  viven en el `COLORES` de cada comparador. No reintroducirlo sin medir.
- **Los `.xlsm` se modifican preservando las macros** (xlwings / COM). Los destinos
  tienen que estar cerrados antes de correr; al terminar el archivo queda guardado y
  abierto en Excel a propósito.
- **Leer sin abrir Excel cuando solo se lee**: abrir el `.xlsx`/`.xlsm` como ZIP y
  escanear el XML. Levantar Excel por COM en la unidad de red T: cuesta minutos por
  archivo. Si el escaneo falla o el archivo no es OOXML, se cae a xlwings solo.
  `cfg["lectura_rapida"] = False` fuerza el camino viejo. Los archivos que se
  **escriben** siguen yendo por xlwings.
- **Descartar copias de Windows** al buscar por patrón: nombres que terminen en
  `- copia`, `- copia (2)`, `- Copy`, `(2)`, y los temporales `~$`. Una copia más
  nueva le gana al original si no se filtran.
- **Modo SOLO MIRAR**, marcado por defecto, en todo script que escriba en una base
  de datos.
- **Comparar nombres normalizados** (sin tildes, sin espacios ni guiones bajos, en
  mayúsculas) siempre que se comparen centrales o empresas. `El Toro-1`, `EL_TORO-1`
  y `ELTORO-1` son la misma central. Ojo: la ñ no se arregla quitando tildes —
  descomponer `Año` da `ANO` y `Anio` da `ANIO`, hay que tratarlos como iguales.
- **Por COM las fórmulas se escriben en inglés y con coma**
  (`=LET(x,UNIQUE(VSTACK(...)),FILTER(...))`), aunque en pantalla se vean en español
  con punto y coma. Escribirlas en español por esa vía falla.
- **Limpiar antes de escribir.** Reliquidar es reciclar el cuadro de un mes pasado:
  los archivos llegan dimensionados para el mes anterior. Si el mes nuevo trae menos
  filas y no se limpia, quedan las viejas abajo y los totales salen inflados.
- **Los scripts de `Herramientas/` toman como Revisor la carpeta de arriba**, y
  comprueban que tenga `Revisor_Reliquidacion.py`; no dependen del nombre
  `Revisor_Relq`, que ya cambió. Excepción: el actualizador, porque las rutas de
  GitHub sí lo llevan.
- **El JSON de traspaso es opcional.** El revisor puede pasar
  `__config__/AAAA/MM Mes/_traspaso_actualizador.json` como único argumento; **sin argumento
  cada script tiene que seguir funcionando solo**, buscando los archivos por su
  cuenta. Es la vía de escape si el revisor no está.

Hay una skill del usuario, `ventana-xlwings-cl`, que tiene el patrón de ventana +
xlwings ya escrito. Usarla al crear un script nuevo en vez de reinventarlo.

---

## 5. Trampas conocidas (ya costaron caro una vez)

| Trampa | Regla |
|---|---|
| `CENTRALES_EMBALSE` está duplicada en `Actualiza_SC_CO.py` y `Revisor_Reliquidacion.py` | Al tocarla hay que cambiarla en **los dos**, con el nombre exacto del origen. V10 caza la desincronización en ambos sentidos, pero se ve como descuadre de monto. |
| Capacidad nueva en `Actualiza_Data_Access.py` | Sumarla a `CAPACIDADES` (hoy son **5**). Si no, el script que la importa se cae con un `TypeError` raro en vez de decir "copiá el archivo actualizado". Peor si la capacidad es un **filtro**: no falla nada y entran datos de más. Hay un `_verificar_capacidades()` que comprueba al arrancar que lo declarado exista de verdad; ya hizo falta dos veces. |
| Columnas que no llevan fórmula | La `Q` de la hoja #3 del cuadro cero y la `AC` de la hoja "SC y CO" están vacías **a propósito**. Nunca hacer un AutoFill corrido que las pise: hay que tratar los bloques por separado. El actualizador y el verificador usan la misma partición. |
| La `D` de la hoja #3 | Va contra la tabla `A:C`, **no** contra `K`. `K` junta las empresas de `A` y de `F`, así que casi siempre es más larga. |
| `Clave Año_Mes` del origen de la planilla 9 | Viene mal (siempre `23xx`). Se pisa con el mes sacado del **nombre de los archivos**. |
| Orden de los pasos de `Actualiza_Cuadro0.py` | Es la cadena de dependencias, no una preferencia. Correrlos por separado deja el libro a medio calcular **sin ninguna señal**. |
| `Actualiza_Cuadro0.py` con cálculo automático | Va en **manual** de punta a punta, con recálculo explícito en los cuatro puntos donde hace falta. `L5`/`M5` son `SUMAR.SI` de columna entera repetidos por empresa. |
| Sufijo de revisión distinto entre archivos | Un `.mdb` en `R01P` con el resto en `R01D` no es error del árbol, pero suele explicar descuadres de monto. |
| Copiar un maestro a su copia | `shutil.copy2`, que conserva la fecha. Con `copy()` a secas el revisor la sigue marcando en amarillo, porque compara por fecha. |
| El `~$` de Excel | No sirve para saber si un libro está abierto: Excel lo deja huérfano cuando se cae. Comprobar que se pueda escribir abriéndolo en `r+b`. |
| "Arreglar" el subrayado de `from __comun__ import ...` tocando el código | Ese subrayado (`reportMissingImports`) es **solo del analizador**: Pylance no ejecuta el `sys.path.insert`, así que no ve la carpeta. El programa corre perfecto. Se arregla con `python.analysis.extraPaths` en el `.vscode/settings.json` de cada carpeta — que ya está puesto. Copiar `__comun__/` adentro de cada programa, o volver a duplicar el código para que "no moleste", rompe la única regla que sostiene todo esto: lo compartido vive en **un solo** lugar. |
| Un `from __comun__ ...` o `from revisor ...` sin `try/except ImportError` | Va **siempre** adentro de la guarda que llama a `_morir()`/`_morir_import()`, y esa función tiene que estar definida antes. Lanzado con `pythonw` no hay consola: un `ImportError` suelto mata el script en silencio y solo se ve que la ventana no aparece. Por eso `_morir()` no puede mudarse a `__comun__/`: es lo que avisa cuando `__comun__/` es lo que falta. **Ya se rompió tres veces.** |
| Sacar una función a `__comun__/` y "simplificarla" de paso | La versión extraída tiene que dar **exactamente** lo mismo que la vieja para toda entrada, incluidos los casos que parecen muertos. `color_de` perdió el estado `desactualizado` y el gris por omisión; `mes_incluido` cambió la clave en la que se guarda la marca y dejó de leer los `estado.json` que ya existían. Ninguna de las dos falla: mienten en silencio. Comparar vieja contra nueva con una batería de entradas antes de dar por buena la extracción. |
| Un ayudante que se muda y su llamador que se queda | Al sacar código a `revisor/*.py`, comprobar que el punto de entrada siga **resolviendo todos los nombres que usa**. `_suma_rango_openpyxl` se fue a `lectores.py` y `leer_valor_excel` se quedó usándolo: como el uso estaba dentro de un `try/except`, no reventaba — caía al camino de Excel por COM. El número salía **bien**, así que no se notaba, pero cada rango abría Excel en la T:, que es justo lo que el camino rápido existe para evitar. Lo cubre `revisor/test_modulos_fase4.py`. |
| Un wrapper que repite el valor por omisión en vez de reenviar el argumento | Al dejar un método delegando en `revisor/*.py`, los argumentos se **reenvían** (`indice=indice`), nunca se reescribe el default (`indice=0`). No falla ni avisa: `_lanzar_actualizador` con `indice=0` fijo hacía que el **segundo botón de cinco filas** lanzara el script de la primera (el botón "Prorratear" de los tres `.mdb` abría el actualizador de data), y `_armar_traspaso` con `nid=None` dejaba el JSON sin `nodo`, que es justo lo que el script necesita para saber desde qué fila lo llamaron. Lo cubre `revisor/test_modulos_fase4.py`. |
| Una constante definida arriba y **también** importada más abajo | El import gana y la definición de arriba queda muerta: editarla no hace nada, en silencio. Le pasó a `TOL_MTIME`, que estaba en el bloque de tolerancias del Revisor y otra vez en `revisor/archivos.py`. Al sacar algo a un módulo, borrar la definición vieja y dejar en su lugar un comentario que diga dónde vive ahora. |
| Extraer código a un módulo y perder los comentarios en el camino | El *qué* se lee del código; el *porqué* no. Al mover `estado.py` se perdieron el `OJO: aca la comparacion es EXACTA, sin la tolerancia de TOL_MTIME` y el porqué del caché de directorios — justo lo que evita que alguien "unifique" las dos comparaciones de fecha y reviva un bug. Los comentarios viajan con el código. |
| Armar la carpeta de un mes o de un comparador (`00_Salidas/AAAA/MM Mes`, `_comparador*`) a mano en vez de vía `__comun__/salidas.py` | El Revisor y los dos comparadores tienen que estar **exactamente de acuerdo** en cómo se llama esa carpeta. Si un script arma la ruta por su cuenta, lee o escribe en el lugar equivocado **sin ningún error visible** — el mismo tipo de bug que `CENTRALES_EMBALSE`, a propósito evitado acá centralizando la lógica en un solo módulo. |

---

## 6. INTERFACES.md se genera, no se escribe

```
python generar_interfaces.py            # regenera INTERFACES.md
python generar_interfaces.py --check    # sale con 1 si quedó desactualizado
python generar_interfaces.py --esqueleto-mapa   # bloques para los .py que faltan en MAPA.md
python Revisor_Relq/__comun__/test_config.py   # pruebas del módulo común
python Revisor_Relq/__Horario__/revisor/test_estado.py   # pruebas internas del Revisor
```

Solo biblioteca estándar, Python 3.9+. **Correrlo después de cualquier cambio de
firma** y subir el `INTERFACES.md` resultante junto con el `.py`.

El generador está ajustado a cómo documentan estos scripts, así que **conviene
seguir el mismo estilo** para que siga saliendo bien:

- **Encabezado arriba de todo**, docstring o bloque `#`: los dos se usan igual. De
  ahí sale la descripción del archivo (las primeras líneas, hasta el primer
  subtítulo en MAYÚSCULAS).
- **Banners para separar secciones**, en cualquiera de los dos estilos que ya usás:
  la fila sola (`# ===== TÍTULO =====` entre líneas de guiones) o el texto adentro
  (`# ── Título ──────`). El generador los reconoce y los muestra como divisores, no
  como descripción de la función que viene abajo.
- **Comentario justo encima** de una función o constante cuando no hay docstring:
  eso es lo que se usa como descripción.

Además avisa de dos cosas que conviene mirar: constantes definidas en más de un
archivo (la clase de error de `CENTRALES_EMBALSE`) y archivos `.py` que todavía no
tienen bloque en `MAPA.md`.

---

## 7. Decisiones ya tomadas

- **No usar servidores MCP de indexado de código** (`codebase-memory` y similares):
  corren sobre una copia local del repositorio, que el usuario no tiene, y su índice
  queda en una sola máquina y un solo cliente. El usuario trabaja con dos asistentes
  en paralelo y los dos tienen que ver el mismo estado. `MAPA.md` e `INTERFACES.md`
  cumplen la misma función y viven dentro del repositorio.
- **El módulo común se migra por partes, nunca de golpe.** Una pieza a la vez, un
  script a la vez, verificando que sigue corriendo antes de seguir con el próximo.
- **`__comun__/config.py` ya está**, con 14 pruebas en `__comun__/test_config.py`.
  Los doce programas ya están migrados y conservan sus nombres de siempre (`leer_config`,
  `guardar_config`, `_modificar_config`, `escribir_json`, `get_usuario`) como
  aliases o envoltorios de dos líneas, así que **ningún punto de llamada cambia**.
- **`__comun__/traspaso.py` es el contrato único del argumento opcional del
  Revisor.** Centraliza origen, versión y validación; los nueve actualizadores
  conservan `leer_traspaso()` como wrapper y deben seguir funcionando sin
  argumento. Las claves particulares de `rutas` siguen siendo de cada script.
- **La lectura OOXML vive en `__comun__/excel_xml.py`.** Revisor y Data Access
  conservan aliases con sus nombres históricos; no volver a copiar el escáner.
- **Normalización y copias viven en `__comun__/texto.py` y `archivos.py`.** Hay
  variantes históricas explícitas para `None`/`0`; elegir la función por contrato,
  no reemplazar todo por una sola “normalizar”.
- **En los comparadores, `pintar()` no toca el disco.** Todo lo que la ventana
  necesita saber del disco lo calcula `instantanea_mes()` en el hilo de fondo y
  queda en `self.instant`; `pintar()` solo mueve widgets. Antes cada click
  —marcar un mes, expandirlo— repetía decenas de `is_file()` contra el NAS y las
  lecturas del esquema de cada parquet: marcar una casilla tardaba lo mismo que
  la búsqueda completa. Si se agrega algo que consulta el disco, va en la
  instantánea, y quien cambie el estado de un mes llama a
  `refrescar_instantaneas()` **desde el hilo de fondo** antes de repintar.
- **Los comparadores comparten solo infraestructura en
  `__comun__/comparadores.py`.** Se usa composición (`ColaTk`, caché, estado,
  respaldo); sus motores Access/Tabulado y reglas de Excel permanecen separados.
- **`__comun__/`, `__config__/` y `00_Salidas/` viven adentro de `Revisor_Relq/`** (pedido de
  Italo, 2026-12-23). Python solo agrega al `sys.path` la carpeta del propio
  script, así que antes de importar se agrega `Revisor_Relq/`:
  `sys.path.insert(0, str(DIR_SCRIPT.parents[1]))`. Ver cómo lo hace
  `__Horario__/actualizadores/Actualiza_SC_CO.py`.
- **La ruta de `__config__/` sale de `_cfg.carpeta_config()` y la de
  `00_Salidas/` de `_sal.raiz_salidas()`, nunca armadas a mano.** Si quien
  actualizó todavía tiene la carpeta afuera, usan esa; un script que la arme por
  su cuenta leería otra, sin ningún error. La única copia de la regla de
  `__config__/` está en `Revisor_Relq/Herramientas/Actualizar_desde_GitHub.py`, que no puede importar
  `__comun__/`.
- **Al migrar una pieza, la versión que queda en `__comun__/` es la más defensiva de
  las que había**, y las diferencias se anotan en el docstring del módulo. No
  "elegir la del archivo más nuevo": hay que mirarlas todas.
- **`docs/ESTRUCTURA_CASO_RELIQUIDACION.md` entra tal cual y es la referencia de
  dominio.** No hay que rehacerlo. Si algo del dominio cambia, se corrige ahí, no en
  una copia.
- **Donde el código y el documento de dominio difieren, manda el código.** Ya hay
  cinco diferencias detectadas, anotadas en `MAPA.md` → "Diferencias con el
  documento de dominio". Al corregir el documento, borrar la fila de esa tabla.

---

- **Dos versiones en el mismo repositorio (2026-10-22).** La reliquidación
  pasa a calcular algunas cosas en bloques de 15 minutos. Desde el
  2026-12-23 las dos viven en `Revisor_Relq/` (pedido de Italo): los dos
  Revisores sueltos y lo de cada uno en `__Horario__/` y `__15min__/`. Las dos
  comparten `__comun__/`, `__config__/`, `00_Salidas/` y los comparadores, igual
  que en el PC de la usuaria. Primero se hizo en un repositorio aparte
  (`Revisor_Reliq_15min`), después en `Revisor_Relq_15min/`, y se mudó acá para tener **un solo `__comun__/`**.
  Reglas:
  - **Un cambio en `__comun__/` afecta a las dos versiones.** Correr
    `scripts/verificar.sh`, que prueba las dos.
  - **Todo lo que la versión 15 min guarda en `config.json` y
    `reemplazos_reuc.json` va dentro de la clave `"modo_15min"`** (con la misma
    forma que el archivo entero). La horaria sigue usando el nivel de arriba.
    Se resuelve en los envoltorios de cada script (`SECCION_CONFIG`), no en
    `__comun__/`. Un script nuevo de 15 min tiene que copiar esos envoltorios
    y sumarse a `revisor/test_seccion_config.py`.
  - Las carpetas por mes no se separan: un mes es de un solo modo.
  - En 15 min no existen detalles diarios, CCA, 02 Consolidado_Tabulado ni
    Access; no reintroducirlos copiando desde la horaria.
  - `CENTRALES_EMBALSE` ahora está en **cuatro** archivos (Revisor y SC_CO de
    cada versión). `generar_interfaces.py` busca constantes repetidas dentro
    de cada versión, no entre ellas (`VERSIONES`).
  - Los comparadores siguen siendo de la horaria.

## 8. Al empezar y al cerrar cada sesión

El checklist obligatorio — `git log`, `BITACORA.md`, `git pull` al empezar;
`INTERFACES.md`, `MAPA.md`, la entrada en `BITACORA.md`, commit y push al
cerrar — está en **`REGLAS.md`**. Se sigue siempre, sin excepción; no se
repite acá.
