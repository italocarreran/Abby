<!-- ARCHIVO GENERADO POR generar_interfaces.py — NO EDITAR A MANO -->
<!-- Para regenerarlo: python generar_interfaces.py -->

# INTERFACES — firmas y contratos

Firmas de funciones, clases y constantes de cada `.py` del repositorio, **sin los
cuerpos**. Sirve para conectar código nuevo con el existente sin abrir los archivos
completos.

> **Regla de expansión.** Leer `MAPA.md` → leer acá solo las entradas que hacen falta
> → abrir completo **únicamente** el archivo que se va a modificar. No abrir los
> archivos vecinos "para tener contexto". Si de verdad hace falta uno más, pedirlo
> explícitamente y decir por qué.

Convenciones de esta página:

- Del encabezado de cada archivo se muestran las primeras líneas; el resto está
  arriba de todo en el `.py`.
- Las funciones que empiezan con `_` son internas del archivo.
- Cuando una función no tiene docstring se muestra el comentario que tenga encima.
- Los `— TÍTULO —` son los banners de sección del propio archivo.
- Los valores de las constantes largas salen resumidos; el valor exacto está en el
  archivo.


## Índice

- [`Revisor_Relq/__comun__/archivos.py`](#revisor_relq__comun__archivospy) — 39 líneas — Reglas compartidas para descartar temporales y copias de Windows.
- [`Revisor_Relq/__comun__/balance.py`](#revisor_relq__comun__balancepy) — 391 líneas — El balance del caso: AÑO_MES_PROCESO.
- [`Revisor_Relq/__comun__/comparadores.py`](#revisor_relq__comun__comparadorespy) — 358 líneas — Infraestructura compartida por los dos comparadores.
- [`Revisor_Relq/__comun__/config.py`](#revisor_relq__comun__configpy) — 136 líneas — Lectura y escritura del config.json, indexado por <equipo>_<usuario>.
- [`Revisor_Relq/__comun__/csv_columnas.py`](#revisor_relq__comun__csv_columnaspy) — 104 líneas — Lectura de un .csv por letra de columna y fila, como si fuera una hoja.
- [`Revisor_Relq/__comun__/excel_xml.py`](#revisor_relq__comun__excel_xmlpy) — 194 líneas — Lectura rápida de columnas OOXML sin abrir Excel.
- [`Revisor_Relq/__comun__/salidas.py`](#revisor_relq__comun__salidaspy) — 154 líneas — Rutas compartidas de ``00_Salidas``, y su forma ``AAAA/MM Mes``.
- [`Revisor_Relq/__comun__/texto.py`](#revisor_relq__comun__textopy) — 51 líneas — Normalización compartida de nombres del dominio y de rutas.
- [`Revisor_Relq/__comun__/traspaso.py`](#revisor_relq__comun__traspasopy) — 50 líneas — Contrato compartido del JSON que el Revisor pasa a los actualizadores.
- [`Revisor_Relq/Herramientas/Actualizar_desde_GitHub.py`](#revisor_relqherramientasactualizar_desde_githubpy) — 514 líneas — Actualizar_desde_GitHub.py
- [`Revisor_Relq/Herramientas/Comparador_Etapas.py`](#revisor_relqherramientascomparador_etapaspy) — 2473 líneas — Comparador_Etapas.py
- [`Revisor_Relq/Herramientas/Comparador_Tabulado.py`](#revisor_relqherramientascomparador_tabuladopy) — 1767 líneas — Comparador_Tabulado.py
- [`Revisor_Relq/Herramientas/Consolidado_tabulado.py`](#revisor_relqherramientasconsolidado_tabuladopy) — 744 líneas
- [`Revisor_Relq/Herramientas/Exporta_Retiros.py`](#revisor_relqherramientasexporta_retirospy) — 535 líneas — Exporta_Retiros.py
- [`Revisor_Relq/Herramientas/Paga-Recibe_planilla01.py`](#revisor_relqherramientaspaga-recibe_planilla01py) — 242 líneas
- [`Revisor_Relq/Revisor_Reliquidacion.py`](#revisor_relqrevisor_reliquidacionpy) — 4088 líneas — Revisor de entregables - CASO RELIQUIDACION
- [`Revisor_Relq/Revisor_Reliquidacion_15min.py`](#revisor_relqrevisor_reliquidacion_15minpy) — 4096 líneas — Revisor de entregables - CASO RELIQUIDACION (15 minutos)
- [`Revisor_Relq/__15min__/Reemplazos REUC/ActualizaRemplazos.py`](#revisor_relq__15min__reemplazos-reucactualizaremplazospy) — 1610 líneas — ActualizaRemplazos.py
- [`Revisor_Relq/__15min__/actualizadores/Actualiza_Cuadro0.py`](#revisor_relq__15min__actualizadoresactualiza_cuadro0py) — 700 líneas — Actualiza Cuadro 0 (0_CUADROS_RELIQUIDACION SSCC)
- [`Revisor_Relq/__15min__/actualizadores/Actualiza_Cuadro1.py`](#revisor_relq__15min__actualizadoresactualiza_cuadro1py) — 685 líneas — Actualiza la hoja "01.SSCC_Recurso_Técnico" de 1_CUADROS_PAGO_SSCC (15 MIN)
- [`Revisor_Relq/__15min__/actualizadores/Actualiza_Pagos_Varios.py`](#revisor_relq__15min__actualizadoresactualiza_pagos_variospy) — 954 líneas — Arma pagos_varios_AAMM.csv desde las planillas 3, 5 y 6 — VERSION 15 MIN
- [`Revisor_Relq/__15min__/actualizadores/Actualiza_SC_CO.py`](#revisor_relq__15min__actualizadoresactualiza_sc_copy) — 984 líneas — Actualiza la hoja "SC y CO" de la planilla 5_ — VERSION 15 MINUTOS
- [`Revisor_Relq/__15min__/actualizadores/Actualiza_Sobrecostos.py`](#revisor_relq__15min__actualizadoresactualiza_sobrecostospy) — 152 líneas — Actualiza Cálculo_SobrecostosSSCC — VERSION 15 MIN
- [`Revisor_Relq/__15min__/actualizadores/Actualiza_datos.py`](#revisor_relq__15min__actualizadoresactualiza_datospy) — 1346 líneas
- [`Revisor_Relq/__15min__/actualizadores/Reorganiza_SC_Cfrec.py`](#revisor_relq__15min__actualizadoresreorganiza_sc_cfrecpy) — 503 líneas — Reorganiza SC_CfrecSinFD_AAMM.csv para Coyailen — VERSION 15 MIN
- [`Revisor_Relq/__15min__/actualizadores/ventana_chica.py`](#revisor_relq__15min__actualizadoresventana_chicapy) — 350 líneas — Ventana chica comun de los actualizadores — VERSION 15 MIN
- [`Revisor_Relq/__15min__/revisor/archivos.py`](#revisor_relq__15min__revisorarchivospy) — 192 líneas — Búsqueda de carpetas y archivos con caché acotada a una relectura.
- [`Revisor_Relq/__15min__/revisor/cambio_hora.py`](#revisor_relq__15min__revisorcambio_horapy) — 252 líneas — Cambios de hora de Chile, detectados solos a partir del AAMM.
- [`Revisor_Relq/__15min__/revisor/comprimir.py`](#revisor_relq__15min__revisorcomprimirpy) — 97 líneas — «Comprimir entregables»: ``00 Entregables`` en un .zip con el nombre del balanc…
- [`Revisor_Relq/__15min__/revisor/diagnostico_planilla4.py`](#revisor_relq__15min__revisordiagnostico_planilla4py) — 402 líneas — Resumen en palabras de por que no cuadra V14 (modo 15 minutos).
- [`Revisor_Relq/__15min__/revisor/embalses.py`](#revisor_relq__15min__revisorembalsespy) — 75 líneas — Centrales de embalse que se agregaron (o descartaron) desde el Revisor.
- [`Revisor_Relq/__15min__/revisor/entregables.py`](#revisor_relq__15min__revisorentregablespy) — 64 líneas — Donde estan los entregables que usan los actualizadores.
- [`Revisor_Relq/__15min__/revisor/estado.py`](#revisor_relq__15min__revisorestadopy) — 183 líneas — Persistencia del estado de verificaciones y del caché de valores.
- [`Revisor_Relq/__15min__/revisor/lanzamiento.py`](#revisor_relq__15min__revisorlanzamientopy) — 246 líneas — Traspaso y lanzamiento de los actualizadores desde el Revisor.
- [`Revisor_Relq/__15min__/revisor/lectores.py`](#revisor_relq__15min__revisorlectorespy) — 715 líneas — Adaptadores de lectura Excel usados por los verificadores del Revisor.
- [`Revisor_Relq/__15min__/revisor/nombres.py`](#revisor_relq__15min__revisornombrespy) — 93 líneas — «Actualizar nombres»: que los entregables terminen en el proceso del balance.
- [`Revisor_Relq/__15min__/revisor/planilla4.py`](#revisor_relq__15min__revisorplanilla4py) — 684 líneas — V14 (modo 15 minutos): la planilla 4 contra las planillas de donde sale.
- [`Revisor_Relq/__15min__/revisor/registro.py`](#revisor_relq__15min__revisorregistropy) — 261 líneas — La bitacora de la ventana (modo 15 minutos): colores, resumen de lo que fallo
- [`Revisor_Relq/__15min__/revisor/saltados.py`](#revisor_relq__15min__revisorsaltadospy) — 123 líneas — V16 (modo 15 minutos): ¿el cuadro 0 corrige los casos que se saltaron en V14?
- [`Revisor_Relq/__15min__/revisor/verificaciones.py`](#revisor_relq__15min__revisorverificacionespy) — 1715 líneas — Motor de las comprobaciones V4…V17 del Revisor.
- [`Revisor_Relq/__Horario__/Reemplazos REUC/ActualizaRemplazos.py`](#revisor_relq__horario__reemplazos-reucactualizaremplazospy) — 2069 líneas — ActualizaRemplazos.py
- [`Revisor_Relq/__Horario__/actualizadores/Actualiza_Access_P9.py`](#revisor_relq__horario__actualizadoresactualiza_access_p9py) — 1093 líneas — Actualiza el Access de la planilla 9
- [`Revisor_Relq/__Horario__/actualizadores/Actualiza_Cuadro0.py`](#revisor_relq__horario__actualizadoresactualiza_cuadro0py) — 1002 líneas — Actualiza Cuadro 0 (0_CUADROS_RELIQUIDACION SSCC)
- [`Revisor_Relq/__Horario__/actualizadores/Actualiza_Data_Access.py`](#revisor_relq__horario__actualizadoresactualiza_data_accesspy) — 1418 líneas — Actualiza la tabla [Sobrecostos] de un Access .mdb consolidando la informacion
- [`Revisor_Relq/__Horario__/actualizadores/Actualiza_Energia.py`](#revisor_relq__horario__actualizadoresactualiza_energiapy) — 775 líneas — Actualizar Energia
- [`Revisor_Relq/__Horario__/actualizadores/Actualiza_SC_CO.py`](#revisor_relq__horario__actualizadoresactualiza_sc_copy) — 878 líneas — Actualiza la hoja "SC y CO" de la planilla 5_
- [`Revisor_Relq/__Horario__/actualizadores/Actualiza_datos.py`](#revisor_relq__horario__actualizadoresactualiza_datospy) — 1312 líneas
- [`Revisor_Relq/__Horario__/actualizadores/Carga_Retiros.py`](#revisor_relq__horario__actualizadorescarga_retirospy) — 848 líneas — Carga Retiros_h.parquet a SQL Server
- [`Revisor_Relq/__Horario__/actualizadores/Prorratear.py`](#revisor_relq__horario__actualizadoresprorratearpy) — 894 líneas — Prorratear: del Access a SQL Server
- [`Revisor_Relq/__Horario__/revisor/archivos.py`](#revisor_relq__horario__revisorarchivospy) — 214 líneas — Búsqueda de carpetas y archivos con caché acotada a una relectura.
- [`Revisor_Relq/__Horario__/revisor/estado.py`](#revisor_relq__horario__revisorestadopy) — 174 líneas — Persistencia del estado de verificaciones y del caché de valores.
- [`Revisor_Relq/__Horario__/revisor/lanzamiento.py`](#revisor_relq__horario__revisorlanzamientopy) — 254 líneas — Traspaso y lanzamiento de los actualizadores desde el Revisor.
- [`Revisor_Relq/__Horario__/revisor/lectores.py`](#revisor_relq__horario__revisorlectorespy) — 802 líneas — Adaptadores de lectura Excel usados por los verificadores del Revisor.
- [`Revisor_Relq/__Horario__/revisor/verificaciones.py`](#revisor_relq__horario__revisorverificacionespy) — 1663 líneas — Motor de las comprobaciones V4…V17 del Revisor.


---

## `Revisor_Relq/__comun__/archivos.py`

> Reglas compartidas para descartar temporales y copias de Windows.
>
> No contiene patrones de planillas ni recorre por sí solo el árbol del caso: cada
> programa conserva su caché y su búsqueda de dominio. Este módulo decide qué
> nombres nunca deben ganar por fecha y elige el más reciente entre entradas ya
> obtenidas por el consumidor.

**Importa:** `pathlib`, `re`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `PATRON_COPIA` | `re.compile('(-\\s*cop(?:ia\|y)(?:\\s*\\(\\d+\\))?\|\\(\\d+\\))\\s*$', re.IGNORECASE)` |  |

### Funciones

#### `def es_temporal(nombre)`

Detecta temporales de Excel y entradas ocultas usadas como auxiliares.

#### `def es_copia(nombre)`

Detecta ``- copia``, ``- Copy``, sus numeradas y el sufijo ``(N)``.

#### `def preferir_originales(entradas, nombre=lambda entrada: entrada.name)`

Descarta copias si existe al menos un original; si no, conserva todas.

#### `def mas_reciente(entradas, mtime=lambda entrada: entrada.stat().st_mtime)`

Devuelve la entrada más reciente o ``None`` sin volver a recorrer carpetas.


---

## `Revisor_Relq/__comun__/balance.py`

> El balance del caso: AÑO_MES_PROCESO.
>
> Lo usan los dos Revisores (el horario y el de 15 minutos) para el recuadro
> «Balance del caso», que es el de la ventana del BESS
> (``Balance_SSCC/Balance_BESS.py``): tres casillas que se leen
> «2026_Enero_R01D», la ruta del balance al lado y los
> botones «Ir a este balance», «Examinar» y «Bloquear caso».
>
> Lo que cambia por dentro:
>
> * **Los procesos** son los de ``PROCESOS_FIJOS``. Para sumar uno para todos
>   basta con agregarlo ahi; cada usuario puede sumar los suyos (Definitivo,
>   R02P...) con «+ Agregar más...».
> * **Una carpeta por balance**, no por mes: la reliquidacion preliminar y la
>   definitiva del mismo mes son dos casos. Se recuerdan en
>
> *(el encabezado sigue arriba de todo en el archivo)*

**Importa:** `__comun__`, `pathlib`, `shutil`, `time`, `unicodedata`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `ANO_INICIAL` | `2025` |  |
| `MESES` | `tupla de 12 elementos: 'Enero', 'Febrero', 'Marzo', …` |  |
| `PROCESOS_FIJOS` | `('R01P', 'R01D')` | Los que estan siempre, en los dos Revisores (Italo, 2026-12-23). |
| `PROCESOS_RENOMBRADOS` | `{'Reliquidación Preliminar': 'R01P', 'Reliquidación Definitiva': 'R01D'}` |  |
| `OPCION_AGREGAR_PROCESO` | `'+ Agregar más...'` |  |
| `CLAVE_PROCESOS` | `'procesos'` |  |
| `CLAVE_CARPETAS` | `'carpetas_por_balance'` |  |
| `ARCHIVO_BLOQUEO` | `'CASO_BLOQUEADO.txt'` |  |

### Funciones

#### `def anos_disponibles(ano_actual=None, extra=())`

['2025', '2026', ...] hasta el año de hoy, mas los años de 'extra'
(los de balances ya recordados) aunque sean de antes de ANO_INICIAL.

#### `def aamm_de(ano, mes)`

('2026', 'Enero') -> '2601'. '' si falta algo o no es valido.

#### `def ano_mes_de(aamm)`

'2601' -> ('2026', 'Enero'). ('', '') si no es un AAMM.

#### `def nombre_balance(ano, mes, proceso)`

'2026_Enero_Definitivo' (lo que falte no se escribe).

#### `def clave_balance(aamm, proceso)`

'2601_Definitivo'; solo '2601' si no hay proceso.

#### `def partir_clave(clave)`

'2601_Definitivo' -> ('2601', 'Definitivo'); '2601' -> ('2601', '').

#### `def nombre_de_clave(clave)`

'2601_Definitivo' -> '2026_Enero_Definitivo'.

#### `def limpiar_proceso(texto)`

El nombre de un proceso: letras, numeros, guiones y espacios simples (es
tambien el nombre de una carpeta). '' si no queda nada.

#### `def procesos_de(cfg)`

Los fijos, los que agrego este usuario y los que ya tienen un balance
guardado (asi lo anotado con un nombre que dejo de ser fijo, como el
«Definitivo» que tuvo el de 15 min, se sigue pudiendo abrir).

#### `def con_proceso_nuevo(cfg, texto)`

(proceso, lista_para_guardar_o_None). La lista es None si el proceso
ya estaba (no hay que escribir nada); proceso '' si el texto no sirve.

#### `def proceso_en_el_nombre(ruta, procesos=PROCESOS_FIJOS)`

El proceso que dice el nombre de la carpeta, o '' si no dice ninguno
(o dice mas de uno). Se mira la carpeta y la de arriba: la del caso
suele llamarse siempre «02 CASO RELIQUIDACION».

#### `def carpetas_de(cfg)`

#### `def carpeta_del_balance(cfg, aamm, proceso)`

La carpeta de ese balance si ya tiene una y todavia existe; '' si no.
Una carpeta anotada solo por mes (``carpetas_por_mes``, de antes de que
hubiera proceso) sirve si su nombre dice ese proceso.

#### `def carpeta_sin_proceso(cfg, aamm)`

La carpeta anotada solo por mes que todavia no es de ningun balance, o
''. No dice de que proceso es: el que llama tiene que preguntarlo. Si su
nombre dice un proceso no se ofrece aca (ver carpeta_del_balance).

#### `def misma_carpeta(a, b)`

True si las dos rutas son la misma carpeta (resolviendo).

#### `def balance_de_la_carpeta(cfg, ruta)`

La clave del balance que ya usa esa carpeta ('2601_Preliminar'), o ''.

#### `def carpetas_con(cfg, clave, ruta)`

``carpetas_por_balance`` con 'ruta' anotada para 'clave'. Una carpeta
es de un solo balance: si otro la tenia, la pierde.

#### `def dir_balance(dir_config_mes, clave, crear=False)`

``__config__/AAAA/MM Mes/<Proceso>`` (o la del mes si no hay proceso).
``dir_config_mes`` es la del Revisor, que vive en ``__comun__/salidas.py``:
la carpeta del mes no se arma a mano (ver AGENTS.md).

#### `def origen_del_estado(cfg, clave, ruta)`

De donde copia su estado el balance 'clave' al tomar la carpeta 'ruta':
la clave del otro proceso del mismo mes que la tenia, el AAMM si era la del
mes, o '' si no corresponde. Hay que llamarla ANTES de anotar la carpeta.

Solo la primera vez: con el balance ya anotado no se hereda, porque si no
«Reiniciar este balance» reviviria lo viejo al releer.

#### `def heredar_estado(dir_config_mes, clave, origen, archivos)`

Copia a la carpeta del balance 'clave' los archivos de estado de
'origen' (ver origen_del_estado) que todavia no tenga. No borra ni mueve
nada. Devuelve los nombres copiados.

#### `def renombrar_procesos(cfg, dir_config_mes, archivos)`

Pasa lo guardado con los nombres de antes (PROCESOS_RENOMBRADOS) a los
de ahora. Devuelve las claves de cfg que cambian, para guardarlas; {} si no
hay nada que pasar. El estado se copia: la carpeta de antes queda.

Si el balance ya tiene carpeta con los dos nombres no se elige por el
usuario: el de antes queda en la lista, tal cual.

#### `def ruta_bloqueo(carpeta_base)`

#### `def info_bloqueo(carpeta_base)`

{"quien", "cuando", "motivo"} si el caso esta bloqueado; None si no
(o si no hay carpeta).

#### `def bloquear(carpeta_base, quien, motivo='')`

Deja el archivo de bloqueo. Devuelve su ruta.

#### `def desbloquear(carpeta_base)`

Borra el archivo de bloqueo. True si habia uno.


---

## `Revisor_Relq/__comun__/comparadores.py`

> Infraestructura compartida por los dos comparadores.
>
> No conoce Access, consolidados, SQL ni columnas. Reúne únicamente el puente de
> cola hacia tkinter y estado mensual puro, para que los motores de dominio sigan
> separados y los workers nunca toquen widgets.

**Importa:** `__comun__`, `datetime`, `os`, `pathlib`, `queue`, `shutil`, `subprocess`, `sys`

### Clases

#### `class Entrada`

Archivo o carpeta con metadatos obtenidos en el mismo ``scandir``.

- `def __init__(self, nombre, ruta, es_dir, mtime, size)`

#### `class CacheDirectorios`

Una consulta de red por carpeta y reutilización hasta ``limpiar``.

- `def __init__(self)`
- `def limpiar(self)`
- `def listar(self, carpeta)`
- `def huella_entrada(self, ruta)`

#### `class CachePorArchivo`

Recuerda un cálculo caro por archivo mientras el archivo no cambie.

Leer el esquema de un parquet abre el archivo y parsea su pie; la ventana
lo hacía decenas de veces por cada repintado. La firma (mtime + tamaño)
sale de un ``stat`` local, que es barato, y cambia sola cuando el archivo
se reescribe: por eso no hace falta invalidar nada a mano después de
consolidar.

A diferencia de ``CacheDirectorios``, esta caché NO se limpia en cada
refresco: la firma ya la mantiene honesta.

- `def __init__(self, calcular)`
- `def limpiar(self)`
- `def firma(self, ruta)`

#### `class ColaTk`

Cola de mensajes cuyo ``bombear`` se ejecuta siempre en el hilo de Tk.

- `def __init__(self, root, intervalo_ms=100)`
- `def conectar(self, txt, var_estado, barra)` — Conecta widgets una vez construida la ventana e inicia el bombeo.
- `def log(self, mensaje)`
- `def progreso(self, **opciones)`
- `def estado(self, texto)`
- `def llamar(self, funcion, *args)`
- `def bombear(self)` — Aplica mensajes pendientes y vuelve a programarse con ``after``.

### Funciones

#### `def abrir_en_explorador(ruta, es_archivo=True)`

Abre la carpeta existente más cercana sin ejecutar el archivo.

#### `def subcarpeta(padre, nombre_buscado, listar)`

Busca coincidencia exacta normalizada y luego coincidencia contenida.

#### `def buscar_mdb(carpeta, patron, listar)`

MDB/ACCDB original más reciente usando el listado cacheado del llamador.

#### `def huella(ruta, huella_entrada)`

#### `def tabla_por_nombre(nombres, candidatos, normalizar=texto.clave)`

#### `def una_fila(cursor, defecto=None)`

#### `def meses_del_anio(anio)`

Devuelve los doce AAMM para un año escrito con dos o cuatro dígitos.

#### `def mes_incluido(estado, aamm)`

Indica si el mes entra al consolidado anual; por omisión entra.

La marca vive DENTRO del registro del mes (``estado[aamm]["incluir"]``), que
es donde la escriben los ``estado.json`` que ya existen en el equipo de la
usuaria. Moverla a un diccionario aparte no rompe nada visible: simplemente
deja de encontrar las exclusiones viejas y todos los meses vuelven a entrar
al anual sin aviso.

#### `def fijar_incluido(estado, aamm, valor)`

#### `def color_de(estado, colores)`

Traduce el estado semántico a la paleta activa.

Son cinco casos, no tres: "desactualizado" es amarillo como "pendiente"
(el mes está, hay que rehacerlo) y NO rojo, que significa que falta el
archivo. Cualquier estado desconocido cae en gris, no en rojo.

#### `def fmt_tiempo(segundos)`

#### `def ahora()`

#### `def cargar_estado(ruta, leer_json)`

#### `def guardar_estado(ruta, estado, escribir_json)`

#### `def firma_vistas(meses, path_vista)`

#### `def es_hoja_propia(nombre, hojas_fijas)`

Reconoce resúmenes y hojas mensuales ``AAMM``/``AAMM_N``.

#### `def hojas_ajenas(destino, openpyxl, es_propia, log=print)`

Lista hojas que el comparador no puede pisar; falla de forma conservadora.

#### `def respaldar(destino, carpeta, log=print, conservar=5)`

Copia con metadatos y conserva los últimos respaldos del mismo libro.


---

## `Revisor_Relq/__comun__/config.py`

> Lectura y escritura del config.json, indexado por <equipo>_<usuario>.
>
> Esto estaba copiado en los 10 scripts, con cuatro variantes de
> `_modificar_config` y cuatro de `get_usuario` que se fueron separando entre si.
> Las diferencias eran casi todas cosmeticas (docstrings, type hints, nombres de
> variable) salvo dos, que aca quedan resueltas para todos:
>
>   * `ActualizaRemplazos.py` escribia el archivo entero SIN pasar por un .tmp, y
>     si el config existia pero no se podia interpretar lo pisaba con {}. O sea:
>     un config.json roto le borraba los ajustes a todos los demas scripts. Ahora
>     usa la misma regla que el resto, que es no escribir.
>   * `get_usuario` tenia versiones con y sin try/except. Queda la defensiva.
>
> REGLAS QUE NO CAMBIAN, porque el archivo es compartido:
>
> *(el encabezado sigue arriba de todo en el archivo)*

**Importa:** `__future__`, `json`, `os`, `pathlib`, `socket`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `CARPETA` | `Path(__file__).resolve().parents[1] / '__config__'` | __config__ vive adentro de Revisor_Relq/ desde el 2026-12-23 (pedido de Italo). |
| `CARPETA_ANTERIOR` | `Path(__file__).resolve().parents[2] / '__config__'` |  |

### Funciones

#### `def carpeta_config(nueva=None, anterior=None) -> Path`

La carpeta ``__config__`` que se usa: la de adentro de Revisor_Relq.

Si todavia no existe pero esta la de antes, al lado, se usa esa: asi quien
actualiza no pierde sus ajustes hasta que la mueva. No se mueve sola porque
otro programa u otro usuario puede tenerla en uso.

#### `def clave_equipo() -> str`

Devuelve `<equipo>_<usuario>`, que es como se indexa el config.json.

No lanza: si el nombre del equipo no se puede averiguar devuelve
"desconocido", porque quedarse sin ajustes es mejor que no arrancar.

#### `def escribir_json(ruta, data) -> None`

Escritura atomica: primero un .tmp y despues os.replace.

Evita dejar el archivo truncado si algo falla a medio camino. Se usa
tambien para el JSON de traspaso del revisor, no solo para el config.

#### `def leer_todo(ruta) -> dict`

El config.json completo, con todos los equipos. {} si no se puede leer.

#### `def leer(ruta) -> dict`

El bloque del equipo actual. {} si no hay archivo o esta roto.

#### `def modificar(ruta, mutador) -> bool`

Lee el config entero, lo modifica con `mutador(todo)` y lo reescribe.

`mutador` recibe el dict completo (todos los equipos), no solo el bloque
propio, porque algunos scripts anidan claves por mes.

Devuelve True si se escribio. Devuelve False sin tocar el archivo si existe
pero no se puede interpretar o no es un dict: es un archivo compartido y
pisarlo le borraria los ajustes a los demas scripts.

#### `def guardar(ruta, data: dict) -> bool`

Agrega o actualiza claves en el bloque del equipo actual.


---

## `Revisor_Relq/__comun__/csv_columnas.py`

> Lectura de un .csv por letra de columna y fila, como si fuera una hoja.
>
> Nace con la versión 15 minutos: el CO de la hoja "SC y CO" de la planilla 5
> sale de ``Reporte_CRA_15min_AAMM.csv`` y no de un Excel. Lo usan
> ``Revisor_Relq/__15min__/actualizadores/Actualiza_SC_CO.py`` (para pegarlo) y el
> Revisor 15 min (V10, para compararlo), así que vive acá y no copiado en los dos.
>
> Devuelve lo mismo que ``excel_xml.leer_columnas_rapido``: ``{COL: {fila: valor}}``,
> con la fila contada como en Excel (el encabezado es la fila 1). Las celdas
> vacías no aparecen. Ante un archivo que no se puede leer devuelve ``None``.
>
> Formato del Reporte_CRA real (ver Balance_SSCC, ``docs/Estructura_Archivos_
> Reales.md`` §D.1): UTF-8, separador ``;``, punto decimal. Igual se toleran
> ``,`` o tabulador como separador, coma decimal cuando el separador es ``;``
> y archivos guardados en cp1252.
>
> *(el encabezado sigue arriba de todo en el archivo)*

**Importa:** `csv`, `pathlib`, `re`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `_RE_ENTERO` | `re.compile('[-+]?\\d+')` |  |
| `_RE_DECIMAL` | `re.compile('[-+]?(\\d+\\.\\d*\|\\.\\d+\|\\d+)([eE][-+]?\\d+)?')` |  |

### Funciones

#### `def letra_columna(n)`

1 -> A, 27 -> AA.

#### `def valor_csv(texto, separador=';')`

Texto de una celda -> int, float, str o None (vacía).

Con separador ``;`` se acepta la coma como decimal ("3,5"). Un número con
ceros a la izquierda se deja como número igual que haría Excel ("0038" -> 38).

#### `def leer_filas_csv(ruta)`

(filas, separador): todas las filas como listas de texto, o (None, None).

#### `def leer_columnas_csv(ruta, columnas=None, fila_inicio=1, log=None)`

``{COL: {fila: valor}}`` de las columnas pedidas (todas si ``None``).


---

## `Revisor_Relq/__comun__/excel_xml.py`

> Lectura rápida de columnas OOXML sin abrir Excel.
>
> Concentra la implementación idéntica que tenían el Revisor y
> ``Actualiza_Data_Access.py``. Solo lee resultados calculados; nunca evalúa el
> nodo de fórmula. Ante un formato no soportado, una hoja ausente o un error de
> lectura devuelve ``None`` para que el consumidor conserve su fallback actual a
> xlwings/COM.
>
> Diferencia resuelta al juntar las dos copias: ``col_letra_a_num`` venia sin
> filtro en ``Actualiza_Data_Access.py`` y con ``if "A" <= c <= "Z"`` en el
> Revisor. Queda la del Revisor, que es la defensiva; solo cambia el resultado
> si al rango le llegan digitos o simbolos, cosa que no pasa con un rango de
> columnas real. Cada consumidor conserva ademas su propio ``col_letra_a_num``
> publico, que no cambio.

**Importa:** `__comun__`, `pathlib`, `re`, `xml`, `zipfile`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `NS_XL` | `'{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'` |  |
| `NS_REL` | `'{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'` |  |
| `_ENT_XML` | `{'lt': '<', 'gt': '>', 'quot': '"', 'apos': "'", 'amp': '&'}` |  |
| `_RE_ENT` | `re.compile('&(?:#(\\d+)\|#[xX]([0-9a-fA-F]+)\|(lt\|gt\|quot\|apos\|amp));')` |  |

### Funciones

#### `def es_zip_excel(ruta)`

Indica si la extensión puede contener un libro OOXML.

#### `def ubicar_hoja_xml(z, hoja)`

Devuelve ``(ruta_xml, hojas)``; acepta nombre normalizado o ``#N``.

#### `def expandir_columnas(rango)`

Convierte ``CF:CI`` en ``[CF, CG, CH, CI]``.

#### `def desescapar_xml(valor)`

Desescapa entidades XML, incluidas referencias numéricas dec/hex.

#### `def leer_columnas_rapido(ruta, hoja, columnas, fila_inicio, log, fila_fin=None)`

Lee columnas calculadas como ``{COL: {fila: valor}}`` o devuelve None.

fila_fin: si viene, deja de leer al pasar esa fila (las filas vienen en
orden en el XML). Sirve para mirar solo los encabezados de una hoja grande.


---

## `Revisor_Relq/__comun__/salidas.py`

> Rutas compartidas de ``00_Salidas``, y su forma ``AAAA/MM Mes``.
>
> Centraliza la conversion de AAMM a ``AAAA/MM Mes`` para que el Revisor y los
> comparadores lean y escriban exactamente en el mismo lugar. Las carpetas planas
> del formato anterior solo se detectan para avisar: nunca se reutilizan.

**Importa:** `pathlib`, `re`, `typing`, `unicodedata`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `MESES` | `tupla de 12 elementos: 'Enero', 'Febrero', 'Marzo', …` |  |
| `CARPETA` | `Path(__file__).resolve().parents[1] / '00_Salidas'` | Vive adentro de Revisor_Relq/. |
| `CARPETA_ANTERIOR` | `Path(__file__).resolve().parents[2] / '00_Salidas'` |  |

### Funciones

#### `def raiz_salidas(nueva=None, anterior=None) -> Path`

La carpeta ``00_Salidas`` que se usa: la de adentro de Revisor_Relq.

Misma regla que ``config.carpeta_config``: si todavia no existe pero esta la
de antes, al lado, se usa esa, para no partir los resultados en dos.

#### `def partir_aamm(aamm) -> Optional[Tuple[str, int]]`

Convierte ``'2407'`` en ``('2024', 7)``; None si no es AAMM valido.

#### `def nombre_carpeta_mes(aamm) -> Optional[str]`

Devuelve el nombre canonico ``MM Mes``; None si AAMM no es valido.

#### `def carpeta_anio(dir_salidas, aamm) -> Optional[Path]`

Devuelve ``00_Salidas/AAAA``; None si AAMM no es valido.

#### `def carpeta_mes(dir_salidas, aamm, crear=False) -> Path`

Devuelve la ruta mensual nueva, o una variante ya existente.

Con ``crear=True`` crea siempre la ruta canonica ``AAAA/MM Mes``. Para un
valor no valido (incluido ``sin_mes``) conserva la ruta plana historica.
Las carpetas planas AAMM del formato anterior nunca se devuelven.

#### `def normalizar_anio(anio) -> Optional[str]`

Convierte ``'24'`` o ``'2024'`` en ``'2024'``; None si no se reconoce.

La ventana de los comparadores acepta el anio escrito de las dos formas
(``meses_del_anio`` ya lo hace), asi que la carpeta tiene que salir igual
en los dos casos. Sin esto, escribir "25" armaria ``00_Salidas/25/``.

#### `def carpeta_comparador(dir_salidas, anio, nombre) -> Path`

Devuelve una carpeta de comparador dentro del anio indicado.

Acepta el anio con 2 o 4 digitos. Lanza ValueError si no se reconoce: es
preferible fallar fuerte a dejar los parquet de un anio en una carpeta con
otro nombre, que despues nadie encuentra.

#### `def carpetas_legado(dir_salidas) -> List[Path]`

Lista las carpetas planas AAMM del formato anterior que aun existen.


---

## `Revisor_Relq/__comun__/texto.py`

> Normalización compartida de nombres del dominio y de rutas.
>
> Expone dos contratos distintos a propósito: ``suave`` conserva separadores y
> sirve para nombres de hoja/carpeta; ``clave`` elimina espacios y guiones bajos
> para comparar centrales, empresas, conceptos o encabezados. Los guiones medios
> y signos se conservan porque sí distinguen unidades y conceptos.

**Importa:** `re`, `unicodedata`

### Funciones

#### `def sin_tildes(texto)`

Convierte a texto sin marcas diacríticas; ``None`` equivale a vacío.

#### `def suave(texto)`

Sin tildes, espacios colapsados y en minúsculas.

#### `def suave_textual(texto)`

Variante histórica que convierte también ``None`` en el texto ``none``.

#### `def suave_requerido(texto)`

Variante histórica que exige un ``str`` y falla con ``None``.

#### `def clave(texto, mayusculas=False)`

Sin tildes, espacios ni guiones bajos; conserva guiones medios/signos.

#### `def clave_mayusculas(texto)`

Variante histórica usada para centrales, empresas y conceptos.

#### `def clave_columna(texto)`

Clave mayúscula que además equipara ``Año`` con ``Anio``.


---

## `Revisor_Relq/__comun__/traspaso.py`

> Contrato compartido del JSON que el Revisor pasa a los actualizadores.
>
> El argumento es opcional: si falta, no apunta a un archivo valido, el JSON esta
> roto, viene de otro origen o usa una version futura, se devuelve ``None`` para
> que el ejecutable conserve su modo manual. Las claves particulares dentro de
> ``rutas`` siguen siendo responsabilidad de cada actualizador.

**Importa:** `json`, `pathlib`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `ORIGEN` | `'Revisor_Reliquidacion'` |  |
| `VERSION_ACTUAL` | `1` |  |

### Funciones

#### `def validar(data, version_max=VERSION_ACTUAL)`

Devuelve un traspaso normalizado o ``None`` si no cumple el contrato.

#### `def leer(ruta, version_max=VERSION_ACTUAL)`

Lee y valida ``ruta``; nunca lanza por errores de entrada o de archivo.

#### `def leer_argumento(argv, version_max=VERSION_ACTUAL)`

Lee ``argv[1]`` o devuelve ``None`` para continuar en modo manual.


---

## `Revisor_Relq/Herramientas/Actualizar_desde_GitHub.py`

> Actualizar_desde_GitHub.py
>
> Trae los cambios del repositorio de GitHub (Abby) a esta carpeta, sin Git y
> sin copiar a mano desde el zip. Es la misma herramienta de Balance_SSCC,
> apuntando a este repositorio.
>
>     python Revisor_Relq/Herramientas/Actualizar_desde_GitHub.py
>
> Actualiza la carpeta que tiene adentro a Revisor_Relq/, y solo lo que hace
> falta para correr: lo que esta en Revisor_Relq/. Quedan fuera las notas (.md), docs/, scripts/, las pruebas
> (test_*.py), los ajustes de VS Code y lo que esta suelto en la raiz.
>
> 1. Se elige la rama en la lista desplegable (se carga sola al abrir; por
>    defecto "main"; las "claude/..." son las de trabajo). Al elegir la rama se
>    revisa sola; al abrir no se revisa nada hasta elegirla o apretar
>
> *(el encabezado sigue arriba de todo en el archivo)*

**Importa:** `io`, `json`, `pathlib`, `queue`, `ssl`, `threading`, `time`, `tkinter`, `urllib`, `zipfile`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `DUENO` | `'italocarreran'` |  |
| `REPO` | `'Abby'` |  |
| `RAMA_POR_DEFECTO` | `'main'` |  |
| `AQUI` | `carpeta_proyecto(Path(__file__).resolve().parent)` |  |
| `CARPETAS_ALCANCE` | `('Revisor_Relq',)` | Lo que se actualiza: las carpetas de los programas. |
| `EXTENSIONES_FUERA` | `('.md',)` | Lo que viene en esas carpetas y no hace falta para correr. |
| `PREFIJOS_FUERA` | `('test_',)` |  |
| `CARPETAS_PROTEGIDAS` | `{'__config__', '00_salidas', '__pycache__', '.git', '.vscode', '.venv', 'venv'}` | Lo que nunca se escribe aunque viniera en el zip: configuracion, resultados y carpetas de herramientas. |

### Clases

#### `class Ventana`

- `def __init__(self, raiz)`
- `def cargar_ramas(self)` — La lista desplegable de ramas, cargada en segundo plano al abrir.
- `def revisar(self)`
- `def alternar(self, ruta)`
- `def actualizar(self)`

### Funciones

#### `def carpeta_proyecto(esta)`

La que tiene adentro a Revisor_Relq/, segun donde este este archivo:
en Revisor_Relq/Herramientas/, en la Herramientas/ de antes (al lado) o
suelto.

#### `def carpeta_config()`

El __config__ de este proyecto, con la misma regla de
__comun__/config.py: el de adentro de Revisor_Relq/, o el de antes, al
lado, si todavia no se movio.

#### `def ruta_ajustes()`

#### `def leer_ajustes()`

#### `def guardar_ajustes(datos)`

#### `def listar_ramas()`

Las ramas del repo, con main primero.

#### `def bajar_zip(rama)`

#### `def archivos_del_zip(contenido)`

{ruta relativa con '/': bytes}, sin la carpeta raiz del zip.

#### `def en_alcance(relativa)`

Lo necesario para correr: las carpetas de los programas, sin notas ni pruebas.

#### `def comparar(remotos, aqui=None)`

{ruta: "Nuevo" | "Modificado"} de lo que cambio, dentro del alcance.

#### `def aplicar(remotos, rutas, aqui=None)`

Escribe las rutas encima de lo que hay (sin respaldo).

#### `def main()`


---

## `Revisor_Relq/Herramientas/Comparador_Etapas.py`

> Comparador_Etapas.py
>
> Consolida los sobrecostos horarios de los .mdb de las tres etapas del proceso
> (Definitivo, Reliquidacion Preliminar, Reliquidacion Definitiva) para los 12
> meses de un anio, y exporta un Excel de comparacion con el detalle horario por
> central (una hoja por mes).
>
> Por cada mes y etapa hay DOS Access:
>     slot "sscc" -> 03b ENTRADA_SOB_SSCC_AAMM_*.mdb   (tipos SCCF, CO, CCA)
>     slot "sob"  -> 03b ENTRADA_SOB_AAMM_*.mdb        (tipos SCMT, SCPC)
>
> De cada .mdb se leen:
>     - tabla Sobrecostos  (Clave Anio_Mes, Tipo_sobrecosto, Central, Hora Mensual, Sobrecosto)
>     - tabla Central_Empresa_Actualizada, y si no existe, Central_Empresa
>
> *(el encabezado sigue arriba de todo en el archivo)*

**Importa:** `datetime`, `faulthandler`, `importlib`, `json`, `os`, `pathlib`, `queue`, `re`, `socket`, `subprocess`, `sys`, `threading`, `time`, `tkinter`, `traceback`, `unicodedata`, `warnings`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `REQUISITOS` | `['pyodbc', 'pandas', 'pyarrow', 'duckdb', 'xlsxwriter', 'openpyxl']` | Dependencias externas Se comprueban antes de importarlas: si falta alguna se avisa en una ventana y se sale, en vez de reventar con un ModuleNotFoundError pelado. |
| `FALTAN` | `[n for n in REQUISITOS if _falta(n)]` |  |
| **— Constantes —** | | |
| `APP_TITULO` | `'Comparador de etapas — Def / Rpre / Rdef'` |  |
| `BASE` | `Path(__file__).resolve().parent` |  |
| `DIR_REVISOR` | `BASE.parent` |  |
| `CONFIG_RAIZ` | `_cfg.carpeta_config()` |  |
| `CONFIG_PATH` | `CONFIG_RAIZ / 'config.json'` |  |
| `SALIDAS` | `_sal.raiz_salidas()` |  |
| `LOG_ARCHIVO` | `CONFIG_RAIZ / '_comparador_etapas.log'` | Registro a archivo: lo que la ventana muestra, mas cualquier caida El log de la ventana muere con la ventana. |
| `TOPE_LOG` | `2 * 1024 * 1024` |  |
| `CLAVE_JSON_PROPIA` | `'comparador_etapas'` | Clave nueva y propia dentro del JSON de traspaso del revisor. |
| `NOMBRE_JSON_MES` | `'_traspaso_actualizador.json'` |  |
| `ETAPAS` | `['def', 'rpre', 'rdef']` |  |
| `ETIQUETA` | `{'def': 'Def', 'rpre': 'Rpre', 'rdef': 'Rdef'}` |  |
| `SLOTS` | `['sscc', 'sob']` |  |
| `ETIQUETA_SLOT` | `{'sscc': 'SOB_SSCC', 'sob': 'SOB'}` |  |
| `PAT_SSCC` | `re.compile('ENTRADA[\\s_]*SOB[\\s_]*SSCC', re.IGNORECASE)` | Patrones de nombre de archivo Sin anclar al inicio: en el Definitivo los archivos NO empiezan con "03b", asi que lo que identifica a cada uno es el trozo ENTRADA_SOB(_SSCC), donde sea que aparezca en… |
| `PAT_SOB` | `re.compile('ENTRADA[\\s_]*SOB(?![\\s_]*SSCC)', re.IGNORECASE)` |  |
| `PAT_COPIA` | `_archivos.PATRON_COPIA` |  |
| `PAT_REMUN` | `re.compile('^4[\\s_]*REMUNERACI[OÓ]N[\\s_]*SC[\\s_]*CO', re.IGNORECASE)` | Maestro del propietario vigente: T:\Facturacion\<AAAA>\<MM Mes>\{02 Definitivo\|01 Preliminar}\SSCC\ 4_REMUNERACION_SC_CO_AAMM_*.xlsx\|xlsm -> hoja "Configuracion Empresa", A y B |
| `PAT_ANIO_DIR` | `re.compile('^(20\\d{2})$')` |  |
| `PAT_MES_DIR` | `re.compile('^(\\d{1,2})\\b')` |  |
| `RAMAS_FACT` | `['02 Definitivo', '01 Preliminar']` |  |
| `HOJA_CONFIG_EMPRESA` | `'Configuracion Empresa'` |  |
| `COLORES` | `dict de 6 claves: 'enlace', 'rojo', 'amarillo', …` | Los colores historicos, fijos. |
| `MAPA_SOB` | `dict de 7 claves: 'claveaniomes', 'claveanomes', 'clavea_omes', …` | Nombres de columna que se buscan en la tabla Sobrecostos (normalizados) |
| `MAPA_CEN` | `{'central': 'central', 'empresa': 'empresa'}` |  |
| `_CACHE_DIRECTORIOS` | `_comp.CacheDirectorios()` | Acceso a disco con cache (clave para que esto no tarde minutos en el NAS) En una carpeta de red cada consulta es un viaje por la red. |
| `_CACHE_DIR` | `_CACHE_DIRECTORIOS.datos` |  |
| `TRAMOS_DEF` | `lista de 3 elementos: ('Sobrecostos', ('Sobrecosto',)), ('02 Definitivo', ('Definitivo',)), ('Auxiliares', ('Auxiliar', 'Auxiliares Definitivo')), …` | Tramos de <CMgReales>\AAMM\Sobrecostos\02 Definitivo\Auxiliares. |
| `SUB_POR_SLOT` | `dict de 2 claves: 'sscc', 'sob', …` | Subcarpetas del arbol de reliquidacion donde vive cada .mdb |
| `COLUMNAS_VISTA` | `lista de 23 elementos: 'aamm', 'central', 'empresa', …` | Si se agrega una columna a la vista, las vistas ya escritas en disco quedan viejas. |
| `COLUMNAS_EXCEL` | `lista de 21 elementos: ('central', 'Central'), ('empresa', 'Empresa'), ('tipo', 'Tipo'), …` |  |
| `COL_DELTAS` | `(7, 8, 9)` |  |
| `COL_NUM` | `(4, 5, 6, 7, 8, 9)` |  |
| `COL_HORA` | `3` |  |
| `LIMITE_FILAS_HOJA` | `1048000` |  |
| `FAMILIAS` | `[('SSCC', ['CCA', 'CO', 'SCCF']), ('Energia', ['SCMT', 'SCPC'])]` | Tipos de sobrecosto de cada familia, en el orden en que se muestran |
| `HOJAS_PROPIAS_FIJAS` | `['RESUMEN SSCC', 'RESUMEN ENERGIA', 'PROPIETARIOS']` | Hojas que genera este programa. |
| `CAB_RESUMEN` | `['', 'Def', 'Rpre', 'Rdef', 'Rpre - Def', 'Rdef - Rpre', 'Rdef - Def']` |  |
| `CAB_PROP` | `lista de 10 elementos: 'Mes', 'Central', 'Emp Def', …` |  |
| `SQL_PROP` | `"\n SELECT DISTINCT central, emp_def, emp_rpre, emp_rdef, empresa_actual,\n empresa_cambi…` |  |

### Clases

#### `class _Perezoso`

Carga un modulo la PRIMERA vez que se usa, no al arrancar.

pandas, pyarrow y duckdb tardan varios segundos en importarse cuando el
antivirus corporativo revisa cada archivo del paquete, y ese costo se
pagaba antes de dibujar la ventana. Con esto la ventana aparece de
inmediato y el costo se paga recien al consolidar, donde ademas se ve
en la barra de progreso.

Se comporta como el modulo: pd.DataFrame, duckdb.connect, etc.

- `def __init__(self, nombre)`

**— Ventana —**

#### `class App`

- `def __init__(self, root)`
- `def log(self, msg)`
- `def set_progreso(self, **kw)`
- `def set_estado(self, txt)`
- `def tick(self)`
- `def botones(self, activos)`
- `def lanzar(self, funcion, **kw)` — Corre en hilo aparte para que la ventana no se congele.
- `def elegir_cmg(self)`
- `def elegir_fact(self)`
- `def actualizar_actual(self, forzar=False)`
- `def pintar_actual(self)`
- `def elegir_carpeta(self, aamm, etapa)` — Una sola carpeta y de ahi salen los dos .mdb.
- `def elegir_mdb(self, aamm, etapa, slot)`
- `def refrescar(self, solo=None)` — Busca los archivos en segundo plano, para no congelar la ventana.
- `def construir_filas(self, meses)`
- `def cambiar_inclusion(self, m)` — Marcar/desmarcar un mes para el consolidado anual.
- `def alternar(self, m)`
- `def refrescar_instantaneas(self, meses=None)` — Rehace lo que pintar() va a leer.
- `def pintar(self)` — Solo mueve widgets: todo lo que sabe del disco sale de instant.
- `def meses_visibles(self)`
- `def confirmar_todo(self)`
- `def consolidar(self, meses=None, forzar=False)`
- `def rearmar_vista(self, meses=None)`
- `def exportar(self)` — Excel por mes en 00_Salidas/AAAA/MM Mes + consolidado anual directo en AAAA.

### Funciones

#### `def cdir(anio)`

#### `def dir_parquet(anio)`

#### `def dir_sob_raiz(anio)`

#### `def dir_cen_raiz(anio)`

#### `def dir_vistas(anio)`

#### `def dir_actual(anio)`

#### `def actual_parquet(anio)`

#### `def estado_path(anio)`

#### `def rutas_path(anio)`

#### `def abrir_log_archivo()`

Abre el registro (append) y engancha faulthandler y los excepthook.

#### `def escribir_log_archivo(msg)`

#### `def leer_json(path, defecto=None)`

#### `def leer_config()`

#### `def guardar_config(data)`

#### `def huella(ruta)`

#### `def subcarpeta(padre, nombre_buscado)`

#### `def buscar_mdb(carpeta, patron)`

**— Resolucion de rutas de los .mdb —**

#### `def ruta_json_mes(aamm)`

#### `def rutas_desde_json_mes(aamm)`

Lee el JSON de traspaso del mes. Devuelve (rdef, rpre) como dicts.

#### `def guardar_rpre_en_json_mes(aamm, slot, ruta, log=print)`

Agrega la ruta Rpre al JSON del mes bajo una clave propia.

Solo agrega/actualiza `comparador_etapas`; nunca toca `rutas`, `planilla`
ni ninguna otra clave, asi que los demas scripts siguen leyendo lo mismo.

#### `def buscar_mdb_arbol(base, patron, profundidad=4)`

Ultimo recurso: baja por el arbol buscando el .mdb que calce.

Se limita la profundidad y se saltan las carpetas de detalles diarios, que
son las caras en un disco de red.

#### `def carpeta_definitivo(raiz_cmg, aamm)`

Devuelve (carpeta_auxiliares | None, hasta_donde_se_llego).

El segundo valor es para mostrarlo en la ventana: si la estructura cambio,
conviene ver en que tramo se corto en lugar de un "sin ruta" pelado.

#### `def mdb_presentes(base, tope=6, profundidad=3)`

Nombres de los .mdb que hay bajo una carpeta, para poder diagnosticar.

Cuando el patron no calza con nada, saber que archivos hay ahi es lo unico
que permite entender por que.

#### `def mdb_en_carpeta(carpeta, log=print)`

Encuentra los dos .mdb a partir de UNA carpeta.

Sirve igual para la carpeta `02 CASO RELIQUIDACION` (busca en
`01 Sobrecostos` y `01.a Sobrecostos de Energia`) y para una carpeta
`Auxiliares` donde los dos estan juntos. Si no los ve donde deberian,
baja por el arbol como ultimo recurso.

Devuelve ({slot: ruta}, diagnostico).

#### `def resolver_rutas(aamm, raiz_cmg, rutas_manuales)`

({etapa: {slot: ruta|None}}, {etapa: diagnostico}) para un mes.

Prioridad, de menor a mayor: autodeteccion > JSON del mes >
carpeta elegida a mano > archivo elegido a mano.

**— Lectura de los .mdb —**

#### `def driver_access()`

#### `def conectar(ruta_mdb)`

#### `def tablas(con)`

#### `def mapear_columnas(cols, mapa)`

{nombre_real: nombre_canonico} segun el mapa normalizado.

#### `def leer_sobrecostos(ruta_mdb, aamm, log=print)`

DataFrame con clave_aamm, tipo, central, hora_mes, sobrecosto.

#### `def leer_centrales(ruta_mdb, log=print)`

DataFrame con central, empresa, tabla_origen.

Busca Central_Empresa_Actualizada; si no esta, Central_Empresa.

#### `def carpetas_facturacion(raiz)`

[(anio, mes_num, carpeta_mes)] de la mas nueva a la mas vieja.

#### `def buscar_maestro_actual(raiz_fact, log=print)`

El 4_REMUNERACION_SC_CO mas nuevo disponible.

Recorre anio y mes de mas nuevo a mas viejo; dentro de cada mes prueba
primero `02 Definitivo\SSCC` y despues `01 Preliminar\SSCC`. El primero
que encuentre gana. Devuelve (ruta, etiqueta) o (None, None).

#### `def buscar_archivo(carpeta, patron, extensiones)`

Mas reciente que calce, descartando copias de Windows.

#### `def leer_config_empresa(ruta, log=print)`

Hoja 'Configuracion Empresa', columnas A y B, datos desde la fila 2.

#### `def consolidar_actual(anio, raiz_fact, est, forzar=False, log=print)`

Deja el propietario vigente en parquet. Idempotente por huella.

#### `def cargar_estado(anio)`

#### `def guardar_estado(anio, est)`

#### `def estado_etapa(est, aamm, etapa, rutas)`

'falta' | 'pendiente' | 'desactualizado' | 'ok'

#### `def color_de(estado)`

#### `def estado_mes(ests)`

Resume las tres etapas ya calculadas. Antes las volvia a calcular:
pintar() terminaba preguntando dos veces por cada .mdb de la red.

#### `def instantanea_mes(est, aamm, rutas)`

Todo lo que pintar() necesita saber del disco, resuelto de una vez.

pintar() se llama en cada click —marcar un mes, terminar una etapa— y
antes preguntaba al disco en cada vuelta: un is_file() por .mdb sobre la
carpeta de red, y dos veces, porque estado_mes repetia la vuelta entera.
Eran mas de cien viajes por repintado y en el NAS marcar una casilla
tardaba lo mismo que la busqueda completa. Ahora el disco se lee aca,
SIEMPRE desde el hilo de fondo, y la ventana pinta con lo que quedo
guardado en memoria.

**— Consolidacion -> parquet —**

#### `def dir_sob(aamm, etapa)`

#### `def dir_cen(aamm, etapa)`

#### `def path_vista(aamm)`

#### `def dir_resultados_anuales(anio)`

00_Salidas/AAAA, directo bajo el anio: 00_Salidas solo tiene resultados,
el estado y los datos intermedios del comparador viven en __config__.

#### `def path_excel_mes(aamm)`

El Excel propio del mes, en su carpeta 00_Salidas/AAAA/MM Mes.

#### `def path_excel_anual(anio_aa)`

El consolidado con todos los meses disponibles, directo bajo el anio.

#### `def firma_vistas(meses)`

#### `def consolidar_etapa(aamm, etapa, rutas, est, log=print)`

Lee los 2 .mdb de una etapa y reescribe SOLO su particion.

#### `def etapas_consolidadas(aamm)`

#### `def construir_vista(aamm, log=print)`

Pivotea las etapas del mes en una tabla ancha y la deja en cache.

#### `def vista_completa(aamm)`

True si la vista existe y trae todas las columnas que se esperan hoy.

#### `def asegurar_vista(aamm, log=print)`

Rearma la vista del mes si falta o si quedo con el formato viejo.

#### `def es_hoja_propia(nombre, meses=None)`

#### `def datos_resumen(con, pvs_por_mes, familia_tipos)`

Bloques del resumen: por cada mes, una fila por tipo mas el total.

Devuelve [(aamm, [(etiqueta, def, rpre, rdef, d1, d2, d3), ...]), ...]

#### `def datos_hoja_mes(con, pvs, claves, filtro, orden=True)`

Cursor con las filas del detalle de un mes.

#### `def exportar_excel(destino, meses, solo_dif, tolerancia, log=print, preservar=True)`

Escribe el libro de comparacion.

Si el archivo ya existe y alguien agrego hojas propias, se conservan: se
reescriben unicamente las hojas que genera este programa.

#### `def hojas_ajenas(destino, log=print)`

#### `def escribir_desde_cero(destino, vistas, solo_dif, tolerancia, log)`

Camino rapido: el archivo no existe o no tiene hojas de nadie mas.

#### `def escribir_preservando(destino, vistas, solo_dif, tolerancia, ajenas, log)`

Reescribe solo las hojas propias, dejando intactas las de los demas.

Es mas lento que escribir de cero porque hay que cargar el libro entero en
memoria, pero es la unica forma de no borrar el trabajo de otra persona.

#### `def respaldar(destino, anio, log=print)`

#### `def main()`


---

## `Revisor_Relq/Herramientas/Comparador_Tabulado.py`

> Comparador_Tabulado.py
>
> Compara, por central y hora, el SOBRECOSTO junto con las tres variables que lo
> explican -- Generacion, CV y CMg -- entre las tres etapas del proceso
> (Definitivo, Reliquidacion preliminar, Reliquidacion definitiva), leyendo el
> archivo "02 Consolidado_Tabulado" de cada etapa.
>
> Es un programa INDEPENDIENTE de Comparador_Etapas.py (el de los .mdb). Comparte
> la misma carpeta base y el mismo estilo de ventana, pero su almacenamiento y
> sus Excel son propios, asi que se pueden correr por separado sin pisarse.
>
> De la hoja "Sobrecostos" se leen las columnas A:E, G, I:J y W. La fila 2 es el
> encabezado, los datos parten en la 3.
>
> Cada fila del Excel se identifica con FECHA, HORA DEL DIA y HORA MENSUAL. La
>
> *(el encabezado sigue arriba de todo en el archivo)*

**Importa:** `datetime`, `importlib`, `json`, `os`, `pathlib`, `queue`, `re`, `socket`, `subprocess`, `sys`, `threading`, `time`, `tkinter`, `traceback`, `unicodedata`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `REQUISITOS` | `['pandas', 'pyarrow', 'duckdb', 'xlsxwriter', 'openpyxl']` | Dependencias externas Se comprueban antes de importarlas: si falta alguna se avisa en una ventana y se sale, en vez de reventar con un ModuleNotFoundError pelado. |
| `FALTAN` | `[n for n in REQUISITOS if _falta(n)]` |  |
| `TIENE_CALAMINE` | `not _falta('python_calamine')` | python_calamine es OPCIONAL: acelera varias veces la lectura de los .xlsm. |
| **— Constantes —** | | |
| `APP_TITULO` | `'Comparador de consolidados tabulados — Def / Rpre / Rdef'` |  |
| `BASE` | `Path(__file__).resolve().parent` |  |
| `DIR_REVISOR` | `BASE.parent` |  |
| `CONFIG_RAIZ` | `_cfg.carpeta_config()` |  |
| `CONFIG_PATH` | `CONFIG_RAIZ / 'config.json'` |  |
| `SALIDAS` | `_sal.raiz_salidas()` |  |
| `NOMBRE_JSON_MES` | `'_traspaso_actualizador.json'` |  |
| `CLAVE_JSON_PROPIA` | `'comparador_etapas'` |  |
| `ETAPAS` | `['def', 'rpre', 'rdef']` |  |
| `ETIQUETA` | `{'def': 'Def', 'rpre': 'Rpre', 'rdef': 'Rdef'}` |  |
| `SLOTS` | `['sscc', 'sob']` |  |
| `ETIQUETA_SLOT` | `{'sscc': 'SOB_SSCC', 'sob': 'SOB'}` |  |
| `PAT_SSCC` | `re.compile('ENTRADA[\\s_]*SOB[\\s_]*SSCC', re.IGNORECASE)` |  |
| `PAT_SOB` | `re.compile('ENTRADA[\\s_]*SOB(?![\\s_]*SSCC)', re.IGNORECASE)` |  |
| `PAT_COPIA` | `_archivos.PATRON_COPIA` |  |
| `COLORES` | `dict de 6 claves: 'enlace', 'rojo', 'amarillo', …` | Los colores historicos, fijos. |
| `LIMITE_FILAS_HOJA` | `1048000` |  |
| **— lectura del Consolidado_Tabulado —** | | |
| `NOMBRE_CARPETA_DETALLES` | `'Detalles diarios'` |  |
| `EXT_CONSOL` | `('.xlsm', '.xlsx', '.xlsb')` |  |
| `COLS_CONSOL` | `dict de 9 claves: 'A', 'B', 'C', …` | Columnas de la hoja "Sobrecostos", por letra. |
| `FILA_ENCABEZADO_CONSOL` | `2` |  |
| `_CACHE_DIRECTORIOS` | `_comp.CacheDirectorios()` | Acceso a disco con cache (clave para que esto no tarde minutos en el NAS) En una carpeta de red cada consulta es un viaje por la red. |
| `_CACHE_DIR` | `_CACHE_DIRECTORIOS.datos` |  |
| `HOJAS_PROPIAS_FIJAS` | `['RESUMEN']` | Hojas que genera este programa; cualquier otra es de alguien mas. |
| `TRAMOS_DEF` | `lista de 3 elementos: ('Sobrecostos', ('Sobrecosto',)), ('02 Definitivo', ('Definitivo',)), ('Auxiliares', ('Auxiliar', 'Auxiliares Definitivo')), …` | Tramos de <CMgReales>\AAMM\Sobrecostos\02 Definitivo\Auxiliares. |
| `IDX_CONSOL` | `{_col_a_indice(l): nom for l, nom in COLS_CONSOL.items()}` |  |
| `COLUMNAS_DATOS` | `lista de 11 elementos: 'central', 'tipo', 'fecha', …` | Columnas del parquet por etapa. |
| `COLUMNAS_VISTA` | `lista de 27 elementos: 'aamm', 'central', 'tipo', …` |  |
| `CAB` | `lista de 26 elementos: 'Central', 'Tipo', 'Fecha', …` |  |
| `_ORDEN` | `COLUMNAS_VISTA[1:]` | Posiciones dentro de la fila que se escribe (COLUMNAS_VISTA sin "aamm", que es el nombre de la hoja). |
| `I_FECHA` | `_ORDEN.index('fecha')` |  |
| `I_HORA_DIA` | `_ORDEN.index('hora_dia')` |  |
| `I_HORA_MES` | `_ORDEN.index('hora_mes')` |  |
| `I_NUM_INI` | `_ORDEN.index('sc_def')` |  |
| `I_NUM_FIN` | `_ORDEN.index('usd')` |  |
| `I_DETALLE` | `_ORDEN.index('detalle')` |  |
| `I_DIFERENCIAS` | `tuple((_ORDEN.index(c) for c in ('d_rpre_def', 'd_rdef_rpre', 'd_rdef_def')))` |  |
| `I_BANDERAS` | `tuple((_ORDEN.index(c) for c in ('cambia_gen', 'cambia_cv', 'cambia_cmg', 'formula_mismat…` |  |

### Clases

#### `class _Perezoso`

Carga un modulo la PRIMERA vez que se usa, no al arrancar.

pandas, pyarrow y duckdb tardan varios segundos en importarse cuando el
antivirus corporativo revisa cada archivo del paquete, y ese costo se
pagaba antes de dibujar la ventana. Con esto la ventana aparece de
inmediato y el costo se paga recien al consolidar, donde ademas se ve
en la barra de progreso.

Se comporta como el modulo: pd.DataFrame, duckdb.connect, etc.

- `def __init__(self, nombre)`

**— Ventana —**

#### `class App`

- `def __init__(self, root)`
- `def log(self, msg)`
- `def set_progreso(self, **kw)`
- `def set_estado(self, txt)`
- `def tick(self)`
- `def botones(self, activos)`
- `def lanzar(self, funcion, **kw)`
- `def elegir_cmg(self)`
- `def elegir_archivo(self, aamm, etapa)`
- `def elegir_carpeta(self, aamm, etapa)` — Apuntar directo a una carpeta 'Detalles diarios'.
- `def olvidar_manual(self, aamm, etapa)`
- `def refrescar(self, solo=None)` — Busca los archivos en segundo plano, para no congelar la ventana.
- `def construir_filas(self, meses)`
- `def cambiar_inclusion(self, m)`
- `def alternar(self, m)`
- `def refrescar_instantaneas(self, meses=None)` — Rehace lo que pintar() va a leer.
- `def pintar(self)` — Solo mueve widgets: todo lo que sabe del disco sale de instant.
- `def meses_visibles(self)`
- `def tolerancia(self)`
- `def confirmar_todo(self)`
- `def consolidar(self, meses=None, forzar=False)`
- `def rearmar_vista(self, meses=None)`
- `def exportar(self)`

### Funciones

#### `def cdir(anio)`

#### `def dir_parquet(anio)`

#### `def dir_vistas(anio)`

#### `def estado_path(anio)`

#### `def rutas_path(anio)`

#### `def cdir_mdb(anio)`

Carpeta del comparador de .mdb: se consulta en modo solo lectura.

#### `def rutas_mdb_path(anio)`

#### `def leer_json(path, defecto=None)`

#### `def leer_config()`

#### `def guardar_config(data)`

#### `def huella(ruta)`

#### `def subcarpeta(padre, nombre_buscado)`

#### `def buscar_mdb(carpeta, patron)`

#### `def es_hoja_propia(nombre, meses=None)`

#### `def hojas_ajenas(destino, log=print)`

#### `def respaldar(destino, anio, log=print)`

#### `def cargar_estado(anio)`

#### `def guardar_estado(anio, est)`

#### `def firma_vistas(meses)`

#### `def color_de(estado)`

#### `def carpeta_definitivo(raiz_cmg, aamm)`

Devuelve (carpeta_auxiliares | None, hasta_donde_se_llego).

El segundo valor es para mostrarlo en la ventana: si la estructura cambio,
conviene ver en que tramo se corto en lugar de un "sin ruta" pelado.

**— Resolucion de rutas del Consolidado_Tabulado —**

#### `def ruta_json_mes(aamm)`

#### `def rutas_desde_json_mes(aamm)`

(rdef, rpre) con las rutas de los .mdb que dejo el otro programa.

#### `def rutas_manuales_mdb(anio)`

Las carpetas que el usuario ya eligio en el comparador de .mdb.

Se leen en modo solo lectura: este programa nunca escribe ese archivo.

#### `def excel_en_detalles(carpeta, log=print)`

El Consolidado_Tabulado de una carpeta 'Detalles diarios'.

NO se exige un nombre exacto: se toma el unico Excel que haya. Si hay
varios, se descartan las copias ("- copia", "- Copy", "(2)") y los
temporales de Excel, y se prefiere el que mencione "Consolidado" o
"Tabulado"; a igualdad, el mas reciente.

#### `def detalles_junto_al_mdb(ruta_mdb)`

La carpeta 'Detalles diarios' que corresponde a un .mdb de SSCC.

Se busca primero DENTRO de la carpeta del .mdb (caso Rpre/Rdef, donde
cuelga de '01 Sobrecostos') y despues como HERMANA (caso Definitivo,
donde el .mdb esta en 'Auxiliares' y 'Detalles diarios' esta al lado).
Asi la misma funcion sirve para las tres etapas sin ramificar.

#### `def mdb_sscc_de_etapa(aamm, etapa, raiz_cmg, manual_mdb)`

Ubica el .mdb de SSCC de una etapa, que es el ancla de la busqueda.

#### `def resolver_rutas(aamm, raiz_cmg, manuales, manual_mdb)`

({etapa: ruta|None}, {etapa: diagnostico}) del Consolidado_Tabulado.

#### `def leer_consolidado_tabulado(ruta, log=print)`

DataFrame: central, tipo, dia, hora_dia, sobrecosto, gen, cv, cmg, usd.

Usa python_calamine si esta disponible (varias veces mas rapido que
openpyxl en archivos grandes, que es el "truquito" para que esto no se
demore como los .mdb por red); si no esta instalado, cae a openpyxl.

#### `def hora_mensual(dia, hora_dia, acumulado_por_dia_dict)`

hora_mes = horas de los dias 1..dia-1 + hora_dia.

acumulado_por_dia_dict: {dia: horas_acumuladas_antes_de_ese_dia}, calculado
sobre las horas que realmente trae el archivo (asi un dia de 23 o 25
horas por cambio de hora no desalinea los dias siguientes: el archivo
manda, no el calendario).

#### `def acumulado_por_dia(df, archivo='archivo', mes='mes desconocido', log=print)`

Calcula acumulados y avisa si la secuencia horaria puede desalinearse.

#### `def dir_datos(aamm, etapa)`

#### `def path_vista(aamm)`

#### `def dir_resultados_anuales(anio)`

00_Salidas/AAAA, directo bajo el anio: 00_Salidas solo tiene resultados,
el estado y los datos intermedios del comparador viven en __config__.

#### `def path_excel_mes(aamm)`

#### `def path_excel_anual(aa)`

#### `def datos_completos(aamm, etapa)`

El parquet de esa etapa, ¿trae todas las columnas de hoy?

Los parquet escritos por una version anterior no tienen fecha ni
hora_dia; se tratan como desactualizados para que se vuelvan a
consolidar en vez de reventar al armar la vista.

#### `def estado_etapa(est, aamm, etapa, rutas)`

#### `def instantanea_mes(est, aamm, rutas)`

Todo lo que pintar() necesita saber del disco, resuelto de una vez.

pintar() se llama en cada click —marcar un mes, terminar una etapa— y
antes preguntaba al disco en cada vuelta: un is_file() por etapa sobre la
carpeta de red, mas el esquema del parquet. Eran decenas de viajes por
repintado y en el NAS marcar una casilla tardaba lo mismo que la busqueda
completa. Ahora el disco se lee aca, SIEMPRE desde el hilo de fondo, y la
ventana pinta con lo que quedo guardado en memoria.

#### `def consolidar_etapa(aamm, etapa, ruta, est, log=print)`

#### `def etapas_consolidadas(aamm)`

#### `def vista_completa(aamm)`

#### `def construir_vista(aamm, tol=0.01, log=print)`

Pivotea SC/Gen/CV/CMg de las etapas disponibles y arma las banderas.

'cambia_X' es cierto si esa variable difiere en mas de `tol` (proporcion,
ej. 0.01 = 1%) entre alguna pareja de etapas que si estan consolidadas.
'formula_mismatch' es cierto si en alguna etapa Sobrecosto no calza con
(CV-CMg)*Gen*USD mas alla de la tolerancia.

#### `def asegurar_vista(aamm, tol=0.01, log=print)`

#### `def exportar_excel(destino, meses, solo_dif, tolerancia, log=print, preservar=True)`

Igual espiritu que exportar_excel: solo pisa sus propias hojas.

#### `def main()`


---

## `Revisor_Relq/Herramientas/Consolidado_tabulado.py`

**Importa:** `pandas`, `pathlib`, `subprocess`, `sys`, `tkinter`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `DIR_REVISOR` | `Path(__file__).resolve().parents[1]` | __comun__/ vive en la carpeta de arriba (Revisor_Relq/). |
| `CONFIG_PATH` | `_cfg.carpeta_config() / 'config.json'` |  |
| `INSTRUCCIONES` | `''` | ── Instrucciones/comentario para mostrar en la UI (opcional) ────────────── Deja vacío ("") para ocultar el recuadro. |
| **— Versiones por defecto —** | | |
| `VERSION_V1_DEFAULT` | `'v1'` |  |
| `VERSION_V2_DEFAULT` | `'v2'` |  |

### Funciones

#### `def leer_config() -> dict`

#### `def guardar_config(data: dict)`

#### `def abrir_en_explorador(ruta: str, es_archivo: bool=False)`

#### `def extraer_aamm(ruta: str) -> str | None`

#### `def carpeta_salida_default(ruta_v1: str) -> Path | None`

#### `def Consolidado_Tabulado(ruta_v1, ruta_v2, carpeta_salida=None, nombre_v1=VERSION_V1_DEFAULT, nombre_v2=VERSION_V2_DEFAULT)`

#### `def generar_html(df_sscc, df_baen, nombre_v1, nombre_v2, ruta_salida: Path)`

#### `def abrir_ventana()`


---

## `Revisor_Relq/Herramientas/Exporta_Retiros.py`

> Exporta_Retiros.py
> Lee Retiros_h.parquet (12M+ filas) y exporta a Excel SOLO lo que se filtra,
> usando DuckDB para no cargar el parquet completo a memoria.
>
> Filtros: Suministrador, Tipo, Barra, rango de Hora Mensual.
> Salidas: hoja de resumen agregado (+ perfil horario y detalle opcionales).
>
> Requisitos: pip install duckdb pandas openpyxl

**Importa:** `duckdb`, `pandas`, `pathlib`, `subprocess`, `sys`, `threading`, `time`, `tkinter`, `traceback`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `MAX_FILAS_EXCEL` | `1048575` |  |
| `UMBRAL_CSV` | `200000` |  |
| `DIR_REVISOR` | `Path(__file__).resolve().parents[1]` | __comun__/ vive en la carpeta de arriba (Revisor_Relq/). |
| `CONFIG_PATH` | `_cfg.carpeta_config() / 'config.json'` |  |
| `SECCION` | `'Exporta_Retiros'` |  |
| **— motor —** | | |
| `AGRUPACIONES` | `dict de 11 claves: 'Suministrador', 'Suministrador + Tipo', 'Suministrador + Barra', …` |  |

### Funciones

#### `def leer_config()`

#### `def guardar_config(data)`

#### `def abrir_en_explorador(ruta, es_archivo=False)`

#### `def actualizar_color_label(lbl, valor, es_archivo=False)`

#### `def fmt_tiempo(seg)`

#### `def q(col)`

Cita un nombre de columna para SQL.

#### `def sql_in(col, vals)`

#### `def construir_where(sums, tipos, barras, h_ini, h_fin)`

#### `def abrir_con(ruta)`

#### `def valores_unicos(con, col)`

#### `def consulta_resumen(con, where, dims, unidad)`

#### `def consulta_perfil(con, where, unidad)`

#### `def consulta_detalle(con, where, limite)`

#### `def contar(con, where)`

#### `def autoajustar(ws, df)`

**— GUI —**

#### `def main()`


---

## `Revisor_Relq/Herramientas/Paga-Recibe_planilla01.py`

**Importa:** `pandas`, `pathlib`, `sys`, `tkinter`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `DIR_REVISOR` | `Path(__file__).resolve().parents[1]` | __comun__/ vive en la carpeta de arriba (Revisor_Relq/). |
| `CONFIG_PATH` | `_cfg.carpeta_config() / 'config.json'` |  |
| `INSTRUCCIONES` | `"Selecciona los archivos del Caso base y el publicado.\nOJO: el orden es importante y afe…` | ── Instrucciones/comentario para mostrar en la UI (opcional) ────────────── Deja vacío ("") para ocultar el recuadro. |
| **— Versiones por defecto —** | | |
| `VERSION_PUBLI_DEFAULT` | `'Publicado'` |  |
| `VERSION_BASE_DEFAULT` | `'Caso base'` |  |

### Funciones

#### `def leer_config() -> dict`

#### `def guardar_config(data: dict)`

#### `def extraer_aamm(ruta_publi: str) -> str | None`

Espera nombre tipo: 1_CUADROS_PAGO_SSCC_AAMM_def
Extrae la parte AAMM (4 dígitos numéricos en posición 4 del split por '_').

#### `def carpeta_salida_default(ruta_publi: str) -> Path | None`

#### `def Paga_Caso_base(ruta_base, ruta_publi, carpeta_salida=None, version_publi=VERSION_PUBLI_DEFAULT, version_base=VERSION_BASE_DEFAULT)`

#### `def abrir_ventana()`


---

## `Revisor_Relq/Revisor_Reliquidacion.py`

> Revisor de entregables - CASO RELIQUIDACION
> Ventana que replica la estructura de carpetas de "02 CASO RELIQUIDACION" y permite:
>
>   * ACTUALIZAR  -> ubica todos los archivos, compara copias contra su maestro por
>                    fecha y hora de modificacion (pinta AMARILLO las copias
>                    desactualizadas, ROJO lo que falta) y revisa la vigencia de
>                    las verificaciones de valores.
>   * VERIFICAR   -> boton por archivo que compara sumas de sobrecostos entre
>                    archivos (.xlsm / .mdb) y deja registrada la verificacion
>                    con su fecha y las fechas de modificacion de sus dependencias.
>
> Requisitos:  pip install xlwings openpyxl pyodbc
> Para .mdb se necesita el "Microsoft Access Driver (*.mdb, *.accdb)" con la misma
> arquitectura (32/64 bits) que el Python que ejecuta el script.

**Importa:** `csv`, `datetime`, `json`, `os`, `pathlib`, `queue`, `re`, `shutil`, `socket`, `subprocess`, `sys`, `threading`, `time`, `tkinter`, `traceback`, `unicodedata`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `DIR_RAIZ_CODIGO` | `Path(__file__).resolve().parent` |  |
| `DIR_VERSION` | `Path(__file__).resolve().parent / '__Horario__'` | Lo propio de esta version (revisor/, actualizadores/, Reemplazos REUC/) vive en __Horario__/. |
| `TOLERANCIA` | `1.0` |  |
| `UMBRAL_DESCUADRE_CPRT` | `1000.0` | Residuo maximo aceptado en el descuadre del cuadro de pago (CPRT!I3). |
| `TOL_SOBRECOSTO_FILA` | `1.0` | Diferencia maxima aceptada en UNA fila al recalcular el sobrecosto desde sus componentes. |
| `TOL_PAGO_EMPRESA` | `150.0` | Diferencia maxima aceptada al comparar el pago por empresa y concepto entre la planilla 1 y la 9 (o la 4). |
| `TOTALES_PRORRATA` | `(1.0, 100.0)` | Las filas de prorrata suman el 100%, escrito como 1 o como 100 segun la planilla. |
| `TOL_PRORRATA` | `0.0001` |  |
| `TOL_PRORRATA_SUMA` | `0.0001` | Diferencia maxima al comparar la suma por suministrador de la prorrata de una planilla contra el Prorrata_Retiros. |
| `RE_UNIDAD_CENTRAL` | `re.compile('-\\d+\\s*$')` | Una central que termina en "-numero" es una unidad, y las unidades son lo que tienen los embalses. |
| `CENTRALES_EMBALSE` | `lista de 27 elementos: 'CANUTILLAR-1', 'CANUTILLAR-2', 'ELTORO-1', …` | Centrales de embalse OJO: esta lista esta TAMBIEN en Actualiza_SC_CO.py. |
| `VALORES` | `dict de 56 claves: 'TOTAL_SSCC', 'TOTAL_CO', 'TOTAL_CCA', …` |  |
| `VERIFICADORES` | `dict de 14 claves: 'V8', 'V9', 'V10', …` |  |
| `XL` | `('.xlsm', '.xlsx', '.xlsb')` |  |
| `DB` | `('.mdb', '.accdb')` |  |
| `DD` | `('Detalles diarios', 'Detalle diario', 'Detalle diarios', 'Detalles diario')` | La carpeta de detalles se llama distinto segun el modulo ("Detalles diarios" en Sobrecostos, "Detalle diario" en CO y CCA). |
| `NODOS` | `lista de 36 elementos: dict(id='c_fd', tipo='carpeta', pref='', texto='../FD/          « ORIGEN — fuera de 02 CASO RELIQUIDACION »'), dict(id='a_sscc_desempeno', tipo='archivo', pref='    └── ', texto='SSCC_Desempeno*.xlsx\|xlsm   (origen de las hojas FD)', carpeta=['FD'], sube=True, solo_info=True, patron='^sscc_desempeno', ext=XL, espejo=None), dict(id='c_ent', tipo='carpeta', pref='├── ', texto='00 Entregables/'), …` |  |
| `NODO_POR_ID` | `{n['id']: n for n in NODOS}` |  |
| `ACTUALIZADORES` | `dict de 10 claves: 'a_calc_sscc_01', 'a_3_p9', 'a_retiros_parq', …` | Botón "Actualizar data": qué script lanza cada archivo maestro Solo va en los MAESTROS, que son los que el usuario edita. |
| `CLAVES_TRASPASO` | `dict de 16 claves: 'a_sscc_desempeno', 'a_cons_tab', 'a_prorrata', …` | Traduccion de los id del arbol a las claves del JSON de traspaso, que son las que esperan los actualizadores. |
| `ARCHIVO_TRASPASO` | `'_traspaso_actualizador.json'` |  |
| `TRASPASO_VERSION` | `_traspaso.VERSION_ACTUAL` |  |
| `ACCIONES_INTERNAS` | `{'a_0_cuadros': [('Exportar CPRT', '_exportar_cprt')]}` | Acciones que corren DENTRO del revisor, sin lanzar otro proceso. |
| `C_OK` | `'#1a7f1a'` | colores |
| `C_FALTA` | `'#c00000'` |  |
| `C_AMARILLO` | `'#ffe600'` |  |
| `C_VENCIDA` | `'#ff9900'` |  |
| `C_GRIS` | `'#777777'` |  |
| `ANO_INICIAL_HORARIO` | `2020` | Primer año que ofrece la casilla de año del balance. |
| `C_NEUTRO` | `'SystemButtonFace'` |  |
| `DIR_SCRIPT` | `Path(__file__).resolve().parent` |  |
| `DIR_CONFIG` | `_cfg.carpeta_config()` |  |
| `CONFIG_PATH` | `DIR_CONFIG / 'config.json'` |  |
| `DIR_SALIDAS` | `_sal.raiz_salidas()` |  |
| `CACHE` | `CacheValores()` |  |
| `ESTADO` | `Estado()` |  |
| `C_LOG_MALO` | `'#c00000'` | Coloreado del log y del detalle Los mensajes ya vienen rotulados: ">>" es fallo, "OK" es bien, "?" es sin datos y ".." es "trabajando". |
| `C_LOG_DUDA` | `'#b45309'` |  |
| `C_LOG_BIEN` | `'#1d6b1d'` |  |
| `_PALABRAS_MALO` | `tupla de 13 elementos: 'FALTA ', 'FALTA EL ARCHIVO', 'NO CUADRA', …` | Palabras que pintan la linea sin importar el bloque en que caiga. |
| `_PALABRAS_DUDA` | `tupla de 10 elementos: 'OJO', 'AMARILLO', 'ADVERTENCIA', …` | Ojo: aca NO van "omitidas" ni "descartadas". |
| `HOJA_CPRT` | `'CPRT'` | Exportar el CPRT a csv El cuadro cero trae en su hoja "CPRT" el cuadro de pago ya armado. |
| `CPRT_FILAS_META` | `5` |  |
| `CPRT_FILA_ENCABEZADO` | `6` |  |
| `CPRT_N_CAMPOS` | `7` | El csv lleva 7 campos: A:F mas UNA columna de monto. |
| `CPRT_COL_MONTO` | `8` |  |
| `CPRT_ROTULO_DESDE_G` | `True` | El ROTULO de esa columna se sigue tomando de la G, o sea que el encabezado dice "Monto" y no "Monto retenido". |
| `CPRT_CODIF` | `'cp1252'` |  |
| `UMBRAL_PAR_SEGURO` | `100.0` | El cuadro de pagos: la matriz y la tabla dinamica CuadroPago arma en 01.SSCC_Recurso_Tecnico una matriz cruzada: N8 = "Pagan" O8:..8 = las empresas que RECIBEN N9:N.. |

### Clases

#### `class Estado(_Estado)`

Compatibilidad histórica con las dependencias del punto de entrada.

- `def __init__(self)` — Por balance (año_mes_proceso), no por mes: ver __comun__/balance.py.

#### `class CacheValores(_CacheValores)`

Compatibilidad histórica con las dependencias del punto de entrada.

- `def __init__(self)`

#### `class Revisor`

- `def __init__(self, root)`
- `def log(self, msg='')`
- `def examinar(self)` — Elige la carpeta 02 CASO RELIQUIDACION del balance de las casillas.
- `def ir_a_mes(self)` — «Ir a este balance»: abre la carpeta que ya tiene el balance elegido en las casillas, con su estado guardado.
- `def avisar_si_bloqueado(self)` — True (y lo avisa) si el caso abierto esta bloqueado.
- `def alternar_bloqueo(self)` — Bloquea o desbloquea el caso abierto (pregunta antes).
- `def actualizar(self, motivo=None, solo_ids=None)` — Relee la carpeta: reubica los archivos, repinta fechas y recalcula la vigencia de las verificaciones.
- `def estado_verificador(self, vid, _visitados=None)` — OK | VENCIDA | NO CUADRA | NO SE PUDO | SIN VERIFICAR.
- `def configurar_valores(self)` — Ventana para indicar donde esta cada valor, sin editar el codigo.
- `def reiniciar_mes(self)` — Borra el estado y los valores guardados del balance ABIERTO, para partir limpio.
- `def ver_detalle_verificacion(self, vid)` — Totales, comprobaciones y bitácora de la última corrida.
- `def ver_estado_mes(self)` — Abre el estado guardado del balance elegido en las casillas.
- `def verificar(self, vid)`
- `def verificar_todo(self)`

### Funciones

#### `def dir_mes(aamm, crear=False)`

00_Salidas/AAAA/MM Mes, adentro de Revisor_Relq.

La logica vive en __comun__/salidas.py porque los comparadores tienen que armar
exactamente la misma ruta; si se separan, uno lee donde el otro no escribe.

#### `def dir_config_mes(aamm, crear=False)`

__config__/AAAA/MM Mes para estado, cache y traspasos internos.

#### `def dir_config_balance(clave, crear=False)`

__config__/AAAA/MM Mes/<Proceso>: el estado y el cache de UN balance
('2601_Definitivo'). Sin proceso ('2601') es la del mes, como antes.
Ver __comun__/balance.py.

#### `def leer_config()`

#### `def guardar_config(data)`

#### `def leer_valores_cfg()`

La ubicacion de los valores es estructural, no por usuario: va en la
clave compartida '_valores' de config.json.

#### `def guardar_valores_cfg(clave, campos)`

#### `def aplicar_valores_cfg()`

#### `def abrir_en_explorador(ruta, es_archivo=False)`

#### `def detectar_aamm(rutas, diarios)`

Deduce el AAMM reliquidado. Primero del sufijo _AAMM_ de los nombres de
archivo (se queda con el mas repetido); si no, de las fechas AAAAMMDD de
los detalles diarios. Devuelve (aamm, motivo) o (None, motivo).

#### `def firma_verificador(vid)`

Huella corta y estable de COMO esta definida una verificacion.

Existe para que un resultado guardado con una definicion vieja no se muestre
nunca como si fuera del chequeo actual. Si se cambian las hojas, columnas,
filas o comprobaciones de un verificador, la huella cambia y el registro
anterior se descarta en vez de quedar mostrando datos de rangos que ya no se
leen (por ejemplo columnas que ni existen en la definicion nueva).

#### `def partir_signo(clave)`

En las listas de comprobaciones una clave puede llevar '-' delante para
entrar con signo cambiado.  '-P4_L6' -> ('P4_L6', -1.0)

#### `def huella_spec(spec)`

Firma de QUE se lee de un archivo. Si cambia la hoja, la celda, la
columna o el filtro, la huella cambia y el cache no aplica.

#### `def leer_estado_mes(clave)`

Lee el estado de cualquier balance ('2601_Definitivo', o '2601' sin
proceso) sin tocar el estado en uso.

#### `def configurar_tags_log(widget)`

Deja el widget listo para recibir lineas con color.

#### `def clasificar_linea(linea, bloque=None)`

(tag, bloque_nuevo) para una linea del log.

bloque recuerda si venimos de un ">>" o de un "OK", para que las lineas
indentadas que siguen hereden el color. Devolver el bloque permite pintar
de a una linea (log en vivo) o una lista entera (ventana de detalle).

#### `def insertar_con_color(widget, lineas, bloque=None)`

Inserta lineas ya coloreadas. Devuelve el bloque en que quedo.

#### `def exportar_cprt(ruta_xlsm, ruta_csv, log)`

Escribe el csv del CPRT. Devuelve (n_filas_datos, n_con_retencion).

#### `def columnas_de_fila(ruta, hoja, fila, log)`

Letras de las columnas que tienen algo en esa fila, en orden.

Existe para no poner un tope fijo de columnas. La matriz del cuadro de pagos
tiene una columna por cada empresa que RECIBE, y eso cambia todos los meses:
con un tope escrito a mano, el mes que se pase se pierden receptores en
silencio y las verificaciones reportan faltantes que en realidad estan ahi.

#### `def leer_matriz_pago(ruta, hoja, log, fila_enc=8, col_ini='N')`

Lee la matriz cruzada. Devuelve dict con:
    pagan     : {nombre: fila}
    reciben   : {nombre: columna}
    montos    : {(pagador, receptor): monto}
    ultima_fila / ultima_col  (numero de columna)
o None si no se pudo leer.

Se descartan la fila y la columna de totales: CuadroPago escribe un "Total"
al final de cada lado, y esos no son pares de pago.

#### `def leer_nombre_definido(ruta, nombre)`

El rango al que apunta un nombre definido, tal como esta guardado.
Puede venir en A1 ($N$8:$T$89) o en R1C1 localizado (F8C14:F84C22).

#### `def celdas_de_rango(texto)`

(fila_fin, col_fin) del final de un rango, sea A1 o R1C1 localizado.
Devuelve None si no se entiende.

#### `def plan_traer_maestro(nodo, ruta_copia, ruta_maestro, diarios_copia, diarios_maestro, carpeta_copia)`

Arma la lista de operaciones, sin tocar el disco.

Devuelve (acciones, avisos). Cada accion es
    ("copiar"|"reemplazar"|"borrar", origen_o_None, destino, etiqueta)

Se separa del ejecutor a proposito: asi se puede mostrar al usuario exactamente
que se va a hacer ANTES de hacerlo, y se puede probar sin borrar nada.

#### `def ids_de_verificacion(vid)`

Nodos del arbol que un verificador necesita leer.

Se usa para releer del disco SOLO lo que hace falta antes de verificar. La
lectura completa recorre todas las carpetas de diarios, que en un disco de
red es lo que se lleva el tiempo, y para verificar un archivo no aporta nada.

Se juntan de todos lados para no dejar ninguno afuera: el archivo propio, los
"depende", los archivos que nombra cada comprobacion (incluidos los anidados
en referencia/lado_a/lado_b) y los de los VALORES que use.

#### `def ids_de_verificaciones(vids)`

Union de los nodos que necesitan varios verificadores, con sus previas.

#### `def ultimo_significativo(datos, columna)`

(fila, valor) del ultimo dato util de una columna, omitiendo vacios,
ceros y errores. (None, None) si no hay ninguno.

#### `def leer_valor_por_etiqueta(ruta, hoja, col_etiqueta, texto, col_valor, fila_inicio, log)`

Busca la fila cuya col_etiqueta diga `texto` y devuelve el numero que hay
en col_valor de esa misma fila. Sirve para tablas que cambian de largo: no
importa en que fila quede el "Total general", se lo busca por el rotulo.
Si aparece mas de una vez se usa la ULTIMA.

#### `def leer_valor_excel(ruta, hoja, celda, log)`

Lee una celda o la suma de un rango. Tres caminos, del mas rapido al mas
lento: streaming del XML, openpyxl, y por ultimo Excel via xlwings.

#### `def obtener_hojas(ruta)`

#### `def listar_hojas(ruta, log)`

#### `def conexion_mdb(ruta)`

#### `def listar_tablas_mdb(ruta, log)`

#### `def obtener_tablas_columnas(ruta)`

#### `def desglose_por_tipo(ruta, tabla, columna, columna_tipo, where, log)`

#### `def leer_valor_mdb(ruta, tabla, columna, where, log)`

#### `def obtener_valor(clave, rutas, log, usar_cache=True)`

#### `def main()`


---

## `Revisor_Relq/Revisor_Reliquidacion_15min.py`

> Revisor de entregables - CASO RELIQUIDACION (15 minutos)
> Ventana que replica la estructura de carpetas de "02 CASO RELIQUIDACION" y permite:
>
>   * ACTUALIZAR  -> ubica todos los archivos, pinta ROJO lo que falta y
>                    revisa la vigencia de las verificaciones de valores.
>   * VERIFICAR   -> boton por archivo que compara sumas de sobrecostos entre
>                    archivos (.xlsm / .xlsx) y deja registrada la verificacion
>                    con su fecha y las fechas de modificacion de sus dependencias.
>
> Modo 15 minutos: no hay detalles diarios, CCA, 02 Consolidado_Tabulado ni
> bases Access. El arbol, las verificaciones y los actualizadores ya no los
> incluyen.
>
> Requisitos:  pip install xlwings openpyxl

**Importa:** `csv`, `datetime`, `json`, `os`, `pathlib`, `queue`, `re`, `socket`, `subprocess`, `sys`, `threading`, `time`, `tkinter`, `traceback`, `unicodedata`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `DIR_RAIZ_CODIGO` | `Path(__file__).resolve().parent` |  |
| `DIR_VERSION` | `Path(__file__).resolve().parent / '__15min__'` | Lo propio de esta version (revisor/, actualizadores/, Reemplazos REUC/) vive en __15min__/. |
| `TOLERANCIA` | `1.0` |  |
| `UMBRAL_DESCUADRE_CPRT` | `1000.0` | Residuo maximo aceptado en el descuadre del cuadro de pago (CPRT!I3). |
| `TOL_PAGO_EMPRESA` | `150.0` | Diferencia maxima aceptada al comparar el pago por empresa y concepto entre la planilla 1 y la 9 (o la 4). |
| `TOL_PAGO_REL` | `1e-07` | La misma diferencia, en proporcion al monto, para la planilla 4 de 15 minutos. |
| `TOTALES_PRORRATA` | `(1.0, 100.0)` | Las filas de prorrata suman el 100%, escrito como 1 o como 100 segun la planilla. |
| `TOL_PRORRATA` | `0.0001` |  |
| `TOL_PRORRATA_SUMA` | `0.0001` | Diferencia maxima al comparar la suma por suministrador de la prorrata de una planilla contra el Prorrata_Retiros. |
| `RE_UNIDAD_CENTRAL` | `re.compile('-\\d+\\s*$')` | Una central que termina en "-numero" es una unidad, y las unidades son lo que tienen los embalses. |
| `CENTRALES_EMBALSE` | `lista de 27 elementos: 'CANUTILLAR-1', 'CANUTILLAR-2', 'ELTORO-1', …` | Centrales de embalse OJO: esta lista esta TAMBIEN en Actualiza_SC_CO.py. |
| `CENTRALES_IGNORADAS` | `set()` | Las que se agregaron o descartaron desde la ventana que abre V10 al ver una central "-numero" nueva (revisor/embalses.py, __config__/ centrales_embalse_15min.json). |
| `VALORES` | `dict de 38 claves: 'PV_SUBASTAS', 'PV_CRA', 'PV_CO_ERNC', …` |  |
| `_P4_SUBASTAS` | `['CPF(+)', 'CPF(-)', 'CSF(+)', 'CSF(-)', 'CTF(+)', 'CTF(-)']` | Tipos de pago de la planilla 4 que salen de la planilla 3. |
| `_RES_P3` | `lista de 1 elementos: {'tipo': 'Subastas', 'col': 'U', 'suma': _P4_SUBASTAS, 'horaria': True, 'fija': {'empresa': 'T', 'recibe': 'U', 'paga': 'V', 'fila': 9}}, …` | Las tablas del RESUMEN de la 3, la 5 y la 6 (Italo, 2026-12-26: son las de la horaria). |
| `_RES_P5` | `lista de 1 elementos: {'tipo': 'CRA', 'col': 'D', 'fija': {'empresa': 'C', 'recibe': 'D', 'paga': 'E', 'fila': 9}}, …` |  |
| `_RES_P6` | `lista de 2 elementos: {'tipo': 'REA', 'col': 'E', 'fija': {'empresa': 'D', 'recibe': 'E', 'paga': 'F', 'fila': 9}}, {'tipo': 'CO_ERNC', 'col': 'L', 'fija': {'empresa': 'K', 'recibe': 'L', 'paga': 'M', 'fila': 9}}, …` |  |
| `RESUMEN_SECCION` | `{'Hoja SC y CO': 'datos, centrales y fórmulas al día'}` | Las hojas que quedan en un solo renglon si todas sus comprobaciones cuadran (Italo, 2026-12-28). |
| `_CONTRA_P9` | `'Contra la planilla 9 (sin SCMT ni OTRO)'` |  |
| `VERIFICADORES` | `dict de 7 claves: 'V9', 'V10', 'V11', …` |  |
| `XL` | `('.xlsm', '.xlsx', '.xlsb')` |  |
| `NODOS` | `lista de 21 elementos: dict(id='c_fd', tipo='carpeta', pref='', texto='../FD/          « ORIGEN — fuera de 02 CASO RELIQUIDACION »'), dict(id='a_sscc_desempeno', tipo='archivo', pref='    └── ', texto='SSCC_Desempeno*.xlsx\|xlsm   (origen de las hojas FD)', carpeta=['FD'], sube=True, solo_info=True, patron='^sscc_desempeno', ext=XL), dict(id='c_ent', tipo='carpeta', pref='├── ', texto='00 Entregables/'), …` |  |
| `NODO_POR_ID` | `{n['id']: n for n in NODOS}` |  |
| `ACTUALIZADORES` | `dict de 8 claves: 'a_calc_sscc_01', 'a_3_p9', 'a_5_p9', …` | Botón "Actualizar data": qué script lanza cada archivo maestro Solo va en los archivos que el usuario edita. |
| `CLAVES_TRASPASO` | `dict de 14 claves: 'a_sscc_desempeno', 'a_prorrata', 'a_calc_sscc_01', …` | Traduccion de los id del arbol a las claves del JSON de traspaso, que son las que esperan los actualizadores. |
| `ARCHIVO_TRASPASO` | `'_traspaso_actualizador.json'` |  |
| `TRASPASO_VERSION` | `_traspaso.VERSION_ACTUAL` |  |
| `ACCIONES_INTERNAS` | `{'a_0_cuadros': [('Exportar CPRT', '_exportar_cprt')]}` | Acciones que corren DENTRO del revisor, sin lanzar otro proceso. |
| `C_OK` | `'#1a7f1a'` | colores |
| `C_FALTA` | `'#c00000'` |  |
| `C_AMARILLO` | `'#ffe600'` |  |
| `C_VENCIDA` | `'#ff9900'` |  |
| `C_GRIS` | `'#777777'` |  |
| `C_NEUTRO` | `'SystemButtonFace'` |  |
| `DIR_SCRIPT` | `Path(__file__).resolve().parent` |  |
| `DIR_CONFIG` | `_cfg.carpeta_config()` |  |
| `CONFIG_PATH` | `DIR_CONFIG / 'config.json'` |  |
| `DIR_SALIDAS` | `_sal.raiz_salidas()` |  |
| `SECCION_CONFIG` | `'modo_15min'` | Modo 15 minutos: config.json se comparte con la version horaria, que vive en la misma raiz con el mismo __comun__/ y el mismo __config__/. |
| `CLAVE_ALTO_LOG` | `'alto_bitacora'` |  |
| `CACHE` | `CacheValores()` |  |
| `ESTADO` | `Estado()` |  |
| `HOJA_CPRT` | `'CPRT'` | Exportar el CPRT a csv El cuadro cero trae en su hoja "CPRT" el cuadro de pago ya armado. |
| `CPRT_FILAS_META` | `5` |  |
| `CPRT_FILA_ENCABEZADO` | `6` |  |
| `CPRT_N_CAMPOS` | `7` | El csv lleva 7 campos: A:F mas UNA columna de monto. |
| `CPRT_COL_MONTO` | `8` |  |
| `CPRT_ROTULO_DESDE_G` | `True` | El ROTULO de esa columna se sigue tomando de la G, o sea que el encabezado dice "Monto" y no "Monto retenido". |
| `CPRT_CODIF` | `'cp1252'` |  |
| `UMBRAL_PAR_SEGURO` | `100.0` | El cuadro de pagos: la matriz y la tabla dinamica CuadroPago arma en 01.SSCC_Recurso_Tecnico una matriz cruzada: N8 = "Pagan" O8:..8 = las empresas que RECIBEN N9:N.. |

### Clases

#### `class Estado(_Estado)`

Compatibilidad histórica con las dependencias del punto de entrada.

- `def __init__(self)` — Por balance (año_mes_proceso), no por mes: ver __comun__/balance.py.

#### `class CacheValores(_CacheValores)`

Compatibilidad histórica con las dependencias del punto de entrada.

- `def __init__(self)`

#### `class Revisor`

- `def __init__(self, root)`
- `def log(self, msg='')` — El bloque se guarda entre llamadas porque el log llega de a una linea: asi las lineas indentadas heredan el color del "…
- `def examinar(self)` — Elige la carpeta 02 CASO RELIQUIDACION del balance de las casillas.
- `def ir_a_mes(self)` — «Ir a este balance»: abre la carpeta que ya tiene el balance elegido en las casillas, con su estado guardado.
- `def avisar_si_bloqueado(self)` — True (y lo avisa) si el caso abierto esta bloqueado.
- `def alternar_bloqueo(self)` — Bloquea o desbloquea el caso abierto (pregunta antes).
- `def actualizar(self, motivo=None, solo_ids=None)` — Relee la carpeta: reubica los archivos, repinta fechas y recalcula la vigencia de las verificaciones.
- `def actualizar_nombres(self)` — Deja los nombres de los entregables con el proceso del balance abierto (pre, def, R01P...
- `def comprimir_entregables(self)` — Todo 00 Entregables en un .zip con el nombre del balance abierto, ahi mismo; el .zip anterior se conserva como v1, v2..…
- `def estado_verificador(self, vid, _visitados=None)` — OK | VENCIDA | NO CUADRA | NO SE PUDO | SIN VERIFICAR.
- `def configurar_valores(self)` — Ventana para indicar donde esta cada valor, sin editar el codigo.
- `def reiniciar_mes(self)` — Borra el estado y los valores guardados del balance ABIERTO, para partir limpio.
- `def ver_nota_saltados(self, vid)` — La nota chica de la fila: que se salto y como quedo corregido.
- `def ver_detalle_verificacion(self, vid)` — Totales, comprobaciones y bitácora de la última corrida.
- `def ver_estado_mes(self)` — Abre el estado guardado del balance elegido en las casillas.
- `def verificar(self, vid)`
- `def verificar_todo(self)`
- `def saltar_casos(self, vid)` — Ventana para saltarse, central por central, los cambios de dueno que se corrigen en la planilla final.

### Funciones

#### `def dir_mes(aamm, crear=False)`

00_Salidas/AAAA/MM Mes, adentro de Revisor_Relq.

La logica vive en __comun__/salidas.py porque los comparadores tienen que armar
exactamente la misma ruta; si se separan, uno lee donde el otro no escribe.

#### `def dir_config_mes(aamm, crear=False)`

__config__/AAAA/MM Mes para estado, cache y traspasos internos.

#### `def dir_config_balance(clave, crear=False)`

__config__/AAAA/MM Mes/<Proceso>: el estado y el cache de UN balance
('2601_Definitivo'). Sin proceso ('2601') es la del mes, como antes.
Ver __comun__/balance.py.

#### `def leer_config()`

#### `def guardar_config(data)`

#### `def leer_valores_cfg()`

La ubicacion de los valores es estructural, no por usuario: va en la
clave compartida '_valores', DENTRO de la seccion de esta version (ver
SECCION_CONFIG). Los '_valores' de afuera son los de la horaria.

#### `def guardar_valores_cfg(clave, campos)`

#### `def aplicar_valores_cfg()`

#### `def abrir_en_explorador(ruta, es_archivo=False)`

#### `def detectar_aamm(rutas)`

Deduce el AAMM reliquidado del sufijo _AAMM_ de los nombres de archivo
(se queda con el mas repetido). Devuelve (aamm, motivo) o (None, motivo).
En el modo horario habia un segundo intento con las fechas AAAAMMDD de los
detalles diarios; en el modo 15 minutos esos archivos no existen.

#### `def firma_verificador(vid)`

Huella corta y estable de COMO esta definida una verificacion.

Existe para que un resultado guardado con una definicion vieja no se muestre
nunca como si fuera del chequeo actual. Si se cambian las hojas, columnas,
filas o comprobaciones de un verificador, la huella cambia y el registro
anterior se descarta en vez de quedar mostrando datos de rangos que ya no se
leen (por ejemplo columnas que ni existen en la definicion nueva).

#### `def partir_signo(clave)`

En las listas de comprobaciones una clave puede llevar '-' delante para
entrar con signo cambiado.  '-P4_L6' -> ('P4_L6', -1.0)

#### `def huella_spec(spec)`

Firma de QUE se lee de un archivo. Si cambia la hoja, la celda, la
columna o el filtro, la huella cambia y el cache no aplica.

#### `def leer_estado_mes(clave)`

Lee el estado de cualquier balance ('2601_Definitivo', o '2601' sin
proceso) sin tocar el estado en uso.

#### `def exportar_cprt(ruta_xlsm, ruta_csv, log)`

Escribe el csv del CPRT. Devuelve (n_filas_datos, n_con_retencion).

#### `def columnas_de_fila(ruta, hoja, fila, log)`

Letras de las columnas que tienen algo en esa fila, en orden.

Existe para no poner un tope fijo de columnas. La matriz del cuadro de pagos
tiene una columna por cada empresa que RECIBE, y eso cambia todos los meses:
con un tope escrito a mano, el mes que se pase se pierden receptores en
silencio y las verificaciones reportan faltantes que en realidad estan ahi.

#### `def leer_matriz_pago(ruta, hoja, log, fila_enc=8, col_ini='N')`

Lee la matriz cruzada. Devuelve dict con:
    pagan     : {nombre: fila}
    reciben   : {nombre: columna}
    montos    : {(pagador, receptor): monto}
    ultima_fila / ultima_col  (numero de columna)
o None si no se pudo leer.

Se descartan la fila y la columna de totales: CuadroPago escribe un "Total"
al final de cada lado, y esos no son pares de pago.

#### `def leer_nombre_definido(ruta, nombre)`

El rango al que apunta un nombre definido, tal como esta guardado.
Puede venir en A1 ($N$8:$T$89) o en R1C1 localizado (F8C14:F84C22).

#### `def celdas_de_rango(texto)`

(fila_fin, col_fin) del final de un rango, sea A1 o R1C1 localizado.
Devuelve None si no se entiende.

#### `def ids_de_verificacion(vid)`

Nodos del arbol que un verificador necesita leer.

Se usa para releer del disco SOLO lo que hace falta antes de verificar. En
un disco de red la lectura completa del arbol se lleva su tiempo, y para
verificar un archivo no aporta nada.

Se juntan de todos lados para no dejar ninguno afuera: el archivo propio, los
"depende", los archivos que nombra cada comprobacion (incluidos los anidados
en referencia/lado_a/lado_b) y los de los VALORES que use.

#### `def ids_de_verificaciones(vids)`

Union de los nodos que necesitan varios verificadores, con sus previas.

#### `def ultimo_significativo(datos, columna)`

(fila, valor) del ultimo dato util de una columna, omitiendo vacios,
ceros y errores. (None, None) si no hay ninguno.

#### `def leer_valor_por_etiqueta(ruta, hoja, col_etiqueta, texto, col_valor, fila_inicio, log)`

Busca la fila cuya col_etiqueta diga `texto` y devuelve el numero que hay
en col_valor de esa misma fila. Sirve para tablas que cambian de largo: no
importa en que fila quede el "Total general", se lo busca por el rotulo.
Si aparece mas de una vez se usa la ULTIMA.

#### `def leer_valor_excel(ruta, hoja, celda, log)`

Lee una celda o la suma de un rango. Tres caminos, del mas rapido al mas
lento: streaming del XML, openpyxl, y por ultimo Excel via xlwings.

#### `def obtener_hojas(ruta)`

#### `def listar_hojas(ruta, log)`

#### `def obtener_valor(clave, rutas, log, usar_cache=True)`

#### `def main()`


---

## `Revisor_Relq/__15min__/Reemplazos REUC/ActualizaRemplazos.py`

> ActualizaRemplazos.py
>
> Entradas (por ahora, en la carpeta desde donde se ejecuta el script):
> "Reemplazos forzados.xlsx"                                      Copiar del ultimo mes reliquidado y confirmar
> "datos_reuc_reemplazos_*.xlsx"                                  descargar de la pag REUC
> "Reporte_SEC_*.xlsx"                                            descargar de la pag REUC (antes datos_reuc_*)
> "Cuadros de Pago_Balances_SEN_*_Simplificado_def.xlsb"          de PLABACOM, el más actualizado
> "1_CUADROS_PAGO_SSCC_*.xlsm"                                    del disco T, el más actualizado
>
> Archivo destino (se selecciona en la ventana):
> "0_CUADROS_RELIQUIDACIÓN SSCC_*.xlsm"  -> el del mes que estamos trabajando.
>
> El programa:
>   1. Genera el archivo de salida "Reemplazos_AAAAMMDD_SSCC.xlsx" (igual que antes).
>   2. Escribe directamente en la hoja EMPRESAS del archivo destino:
>
> *(el encabezado sigue arriba de todo en el archivo)*

**Importa:** `datetime`, `json`, `os`, `pandas`, `pathlib`, `re`, `shutil`, `socket`, `subprocess`, `sys`, `time`, `tkinter`, `traceback`, `unicodedata`, `xlwings`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `_RAIZ_COMUN` | `Path(__file__).resolve().parents[2]` | Implementaciones compartidas; los envoltorios conservan la interfaz historica. |
| `DIR_CONFIG` | `_cfg.carpeta_config()` | La carpeta de auxiliares vive en __config__/, junto al resto de los datos intermedios del sistema, y es compartida por todos los usuarios. |
| `NOMBRE_AUXILIARES` | `'Auxiliares REUC'` |  |
| `CARPETA_AUXILIARES` | `DIR_CONFIG / NOMBRE_AUXILIARES` |  |
| `CARPETA_AUXILIARES_LEGADO` | `Path(__file__).resolve().parents[3] / 'Revisor_Relq_15min' / 'Reemplazos REUC' / 'Auxilia…` | Donde estaba antes: al lado del .py. |
| `CONFIG_PATH` | `DIR_CONFIG / 'reemplazos_reuc.json'` |  |
| `SECCION_CONFIG` | `'modo_15min'` | Modo 15 minutos: reemplazos_reuc.json se comparte con la version horaria, que vive en la misma raiz con el mismo __comun__/ y el mismo __config__/. |
| `TRASPASO_ORIGEN` | `_traspaso.ORIGEN` | UTILIDADES TRASPASO DESDE EL REVISOR El Revisor escribe un JSON en __config__/AAAA/MM Mes/ y pasa su ruta como argv[1]. |
| `TRASPASO_VERSION_MAX` | `_traspaso.VERSION_ACTUAL` |  |
| **— BÚSQUEDA EN DISCO COMPARTIDO (PLABACOM) —** | | |
| `RAIZ_PLABACOM_DEFAULT` | `'T:\\Facturacion\\Plabacom'` |  |
| `PATRON_BALANCES` | `'balances_sen.*simplificado.*\\.xlsb$'` | Se compara contra el nombre normalizado (minúsculas, sin tildes). |
| **— BÚSQUEDA CONJUNTA: BALANCES SEN + 1_CUADROS_PAGO_SSCC —** | | |
| `RAIZ_FACTURACION_DEFAULT` | `'T:\\Facturacion'` |  |
| `NARANJO` | `'#d97706'` |  |
| `PATRON_SSCC` | `'1_cuadros_pago_sscc.*\\.xlsm$'` |  |
| `MESES_ES` | `lista de 12 elementos: 'enero', 'febrero', 'marzo', …` |  |
| **— Verificación de coherencia nombre de archivo vs carpeta —** | | |
| `MESES_ABR` | `dict de 13 claves: 'ene', 'feb', 'mar', …` |  |
| **— DESCARGA DESDE REUC (con el navegador de siempre) —** | | |
| `URL_REUC_EMPRESAS` | `'https://reuc.coordinador.cl/maestro_usuarios/empresas/exportar_reuc?&text_search='` |  |
| `URL_REUC_REEMPLAZADAS` | `'https://reuc.coordinador.cl/maestro_usuarios/empresas/export_reemplazadas_data?&text_sea…` |  |
| `PATRONES_AUXILIARES` | `('Reporte_SEC*.xlsx', 'datos_reuc*.xlsx', 'Reemplazos forzados*.xlsx')` | Lo que la carpeta de auxiliares tiene que contener; sirve para saber si en la carpeta vieja quedo algo de verdad y no solo basura suelta. |
| `URL_REUC_LOGIN` | `'https://reuc.coordinador.cl/login/'` | La descarga la hace TU navegador de siempre (no uno automatizado). |
| `_GUID_DESCARGAS` | `'{374DE290-123F-4565-9164-39C4925E467B}'` | GUID de la carpeta "Descargas" en el registro de Windows (puede estar movida). |
| `_EXT_PARCIALES` | `('.crdownload', '.partial', '.part', '.tmp', '.download')` | Lo que deja el navegador mientras el archivo todavia se esta bajando. |
| `_DESTINOS_REUC` | `dict de 2 claves: 'reuc', 'reemplazos', …` | clase -> (prefijo del nombre final, patrones a borrar, fragmento que no se borra) Al bajar un Reporte_SEC se borran tambien los datos_reuc_* viejos (el nombre anterior del mismo export), pero nunca l… |
| `COLUMNAS_REEMPLAZOS` | `('Rut', 'Rut Reemplazante', 'Empresa', 'Reemplazada Por', 'Fin de Reemplazo')` |  |

### Funciones

#### `def leer_config()`

#### `def guardar_config(data)`

#### `def leer_traspaso(argv)`

#### `def abrir_en_explorador(ruta, es_archivo=False)`

#### `def buscar_archivo(ruta, patron)`

Busca por glob y devuelve el más reciente (ignora temporales ~$).

#### `def extraer_fecha(texto)`

Busca una fecha tipo AAAAMMDD dentro de un string.

#### `def extraer_fecha_aamm(texto)`

Extrae fecha AAMM.

#### `def fecha_aaaammdd_a_ddmmaaaa(aaaammdd)`

'20260722' -> '22-07-2026'. Si no calza el formato, devuelve tal cual.

#### `def col_letra_a_num(letra)`

#### `def subcarpeta_que_contiene(carpeta, *fragmentos)`

Devuelve la primera subcarpeta cuyo nombre normalizado contiene TODOS
los fragmentos dados. Tolera tildes, mayúsculas y espacios de más.

#### `def meses_hacia_atras(desde=None, cantidad=36)`

Genera tuplas (año, mes) desde el mes actual hacia atrás.

#### `def archivos_que_matchean(carpeta, patron)`

#### `def archivo_en_carpeta_resultados(carpeta_version, aamm, patron_regex, log=None)`

Dentro de "<version>/Publicar/01 Resultados_AAMM_.../" busca el archivo.
Si no lo encuentra por esa ruta, hace una búsqueda recursiva de respaldo
dentro de la carpeta de la versión. Devuelve la ruta o None.

#### `def buscar_plabacom(raiz=RAIZ_PLABACOM_DEFAULT, patron_regex=PATRON_BALANCES, meses=36, log=None)`

Recorre T:\Facturacion\Plabacom\<AAAA>\<AAMM>\<02 Definitivo | 01 Preliminar>
         \Publicar\01 Resultados_AAMM_...\<archivo>

Va del mes más reciente hacia atrás. En cada mes prueba primero
"02 Definitivo" y luego "01 Preliminar". Devuelve (ruta, descripcion) o
(None, mensaje de error).

log: callback opcional para ver el detalle del recorrido.

#### `def carpeta_mes_facturacion(raiz_facturacion, y, m)`

T:\Facturacion\<AAAA>\<MM Mes>   (ej: 2026\06 Junio)
Acepta que la carpeta se llame por número, por nombre, o ambos.

#### `def buscar_sscc_en_version(carpeta_version, patron_regex=PATRON_SSCC, log=None)`

Dentro de "<version>/SSCC/" busca 1_CUADROS_PAGO_SSCC_*.xlsm.

#### `def aamm_desde_nombre(nombre)`

Intenta sacar el AAMM del nombre del archivo. Reconoce dos formatos:
  - "..._2606_..."          -> 2606
  - "..._jun26_..."         -> 2606
Devuelve None si no logra determinarlo.

#### `def sufijo_desde_nombre(nombre)`

Devuelve 'def', 'pre' o None según el sufijo del archivo.

#### `def verificar_coherencia(ruta, aamm_carpeta, version_carpeta)`

Compara el nombre del archivo contra la carpeta donde está.
Devuelve una lista de avisos (vacía si todo calza).

#### `def buscar_par_mensual(raiz_facturacion=RAIZ_FACTURACION_DEFAULT, meses=36, log=None)`

Busca los DOS archivos exigiendo que vengan del MISMO mes y del MISMO
proceso (Definitivo o Preliminar):

    Balances SEN : <raiz>\Plabacom\<AAAA>\<AAMM>\<version>\Publicar\01 Resultados_...
    SSCC         : <raiz>\<AAAA>\<MM Mes>\<version>\SSCC

Recorre del mes más reciente hacia atrás. En cada mes prueba Definitivo y
después Preliminar; solo acepta la combinación si ENCUENTRA LOS DOS.

Devuelve (dict, info) o (None, mensaje).

#### `def carpeta_auxiliares()`

Carpeta ``__config__/Auxiliares REUC``. La crea si no existe.

#### `def carpeta_datos_guardada(cfg)`

Carpeta de datos del config, corrigiendo la que apunta a la carpeta vieja.

Esto es lo unico que se migra solo: un texto en el JSON de config. Los
archivos los mueve la persona (ver ``avisar_legado``).

#### `def pendientes_en_legado()`

Archivos de auxiliares que quedaron en la carpeta vieja, al lado del .py.

#### `def avisar_legado(log=print)`

Avisa que hay auxiliares en la carpeta vieja, al lado del .py.

No se mueve nada solo: es la misma regla que el resto de ``__config__``,
donde la migracion la hace la persona. Pero callarse tampoco sirve, porque
desde afuera solo se ve que "no encuentra los archivos".

#### `def buscar_archivo_con_respaldo(carpeta_preferida, patron, log=print)`

Busca primero en carpeta_preferida (la que eligio el usuario o quedo
guardada en config). Si ahi no esta, cae de respaldo a Auxiliares REUC
-- que es donde SIEMPRE deberia estar-- y avisa por log cual de las
dos uso, para que quede claro y no parezca que "no encuentra nada".

#### `def carpeta_descargas()`

Carpeta Descargas del usuario (la del registro si se movio).

#### `def clase_descarga(nombre)`

'reuc', 'reemplazos' o None segun el nombre del archivo bajado.

Acepta los nombres que pone el navegador cuando ya habia uno igual,
como "Reporte_SEC (1).xlsx". El export de empresas se llama Reporte_SEC_*
(antes datos_reuc_*, usuaria 2026-10-29); el de reemplazos sigue siendo
datos_reuc_reemplazos_*.

#### `def descargas_nuevas(carpeta, desde)`

{clase: Path} con el archivo mas nuevo de cada clase modificado desde 'desde'.

#### `def mover_a_auxiliares(origen, clase, carpeta_aux, log=print)`

Mueve una descarga a auxiliares, borrando antes las versiones viejas.

Si el navegador le puso " (1)" o similar, se renombra con la fecha para
que procesar_datos lo encuentre como siempre.

#### `def esperar_descargas(carpeta_bajadas, carpeta_aux, desde, espera_seg=300, log=print, pausa=1.0, reloj=time.time, dormir=time.sleep)`

Espera los dos exports en Descargas y los mueve a auxiliares.

Un archivo se da por terminado cuando su tamano no cambia entre dos
revisiones seguidas. Si se acaba el tiempo, lo que llego igual se mueve y
se avisa cual falta.

#### `def descargar_reuc(carpeta_destino=None, log=print, espera_descarga_seg=300, carpeta_bajadas=None, abrir=None)`

Pide los dos exports al navegador por defecto y los trae a auxiliares:
  - Reporte_SEC_*.xlsx              (exportar_reuc)
  - datos_reuc_reemplazos_*.xlsx    (export_reemplazadas_data)

Antes de llamarla la persona ya tiene que haber iniciado sesion en REUC
en ese mismo navegador (la ventana se lo pide). El script no ve ni guarda
la sesion ni la clave: todo queda en el navegador.

Devuelve un dict {"reuc": Path, "reemplazos": Path}.

#### `def hoja_con_columnas(hojas, columnas, nombre_archivo='')`

De {nombre_hoja: DataFrame}, la primera hoja que tenga todas las columnas.

Si ninguna las tiene, el error dice que hojas y columnas trae el archivo,
para que se vea al tiro si el REUC cambio el formato.

#### `def ultima_fila(sheet, col_letra, desde)`

Última fila con contenido en una columna (considera fórmulas).

#### `def procesar_datos(carpeta_datos, archivo_cuadros, archivo_xlsb=None, archivo_xlsm=None, log=print)`

Devuelve un dict con los DataFrames que se usan tanto para el archivo
de salida como para escribir en el archivo destino.

archivo_xlsb / archivo_xlsm: rutas explícitas (disco compartido). Si vienen
en None, se buscan en la carpeta de datos como respaldo.

#### `def carpeta_reemplazos_reuc(ruta_destino)`

Dos niveles por encima de la carpeta del "0_CUADROS_RELIQUIDACION":

    ...\SSCC\02 CASO RELIQUIDACION\00 Entregables\0_CUADROS_...xlsm
         ^-- aca se crea "Reemplazos REUC"

O sea: <carpeta del archivo>.parents[2] / "Reemplazos REUC".

#### `def respaldar_fuentes(datos, carpeta, log=print)`

Copia a "Reemplazos REUC" los archivos que se usaron para armar el
resultado, para que quede todo junto y trazable. Si ya existen, se
reemplazan.

#### `def generar_archivo_salida(datos, carpeta_salida, log=print)`

#### `def escribir_en_destino(ruta_destino, datos, log=print, dejar_abierto=True)`

Hoja EMPRESAS del archivo destino:
  B:C -> EMPRESA / RUT           (desde df_salida)
  H:I -> Reemplazada / Reemplazante  (reemplazos válidos + forzados)
Fila 1 = encabezado en ambos bloques. Se limpia el contenido antes de pegar,
manteniendo el formato de las celdas.

**— VENTANA —**

#### `def main()`


---

## `Revisor_Relq/__15min__/actualizadores/Actualiza_Cuadro0.py`

> Actualiza Cuadro 0   (0_CUADROS_RELIQUIDACION SSCC)
> ALCANCE: deja los DATOS y las FORMULAS al dia, nada mas.
>     - pega la tabla del 1_CUADROS
>     - la tasa de O2 NO se toca (15 minutos, usuaria 2026-10-29): queda la que
>       tenga el Excel y solo se anota su valor en el log
>     - reescribe las listas de empresas (K de la hoja #3, I de 01.SSCC)
>     - estira o corta las formulas de L:P, R:U, A:G y J:K
> NO llama a Cuadro de pagos, NO llama a Actualiza Rango y NO refresca la tabla
> dinamica de CPRT: eso se hace a mano en Excel despues de correr esto. La
> dinamica cuelga de una Power Query ("Consulta - TEE") que depende de un libro
> externo, y automatizarla escondia los errores en vez de resolverlos.
>
> ES EL ARCHIVO QUE SE VA A PAGO, asi que cada paso queda escrito en el log con
> lo que habia antes y lo que quedo despues.
>
> *(el encabezado sigue arriba de todo en el archivo)*

**Importa:** `json`, `os`, `pathlib`, `re`, `socket`, `sys`, `time`, `tkinter`, `traceback`, `unicodedata`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `DIR_SCRIPT` | `Path(__file__).resolve().parent` |  |
| `_RAIZ_COMUN` | `Path(__file__).resolve().parents[2]` | Implementaciones compartidas; los envoltorios conservan la interfaz historica. |
| **— Hojas y celdas —** | | |
| `IDX_HOJA_3` | `2` |  |
| `HOJA_SSCC` | `'01.SSCC_Recurso_Técnico'` |  |
| `HOJA_ORIGEN_CUADRO1` | `'01.SSCC_Recurso_Técnico'` |  |
| `CELDA_TASA` | `'O2'` |  |
| `ORIGEN_TABLA` | `('I', 'K')` | Tabla que se pega del 1_CUADROS: I9:K de su hoja -> A5:C de la hoja #3 |
| `ORIGEN_TABLA_FILA` | `9` |  |
| `DESTINO_TABLA` | `('A', 'C')` |  |
| `DESTINO_TABLA_FILA` | `5` |  |
| `BLOQUES_TABLA` | `[('D', 'D')]` | La D de la hoja #3 es una formula que acompaña a la tabla A:C: D5 = B5 + C5 (el neto por empresa: lo que paga mas lo que recibe) O sea que su largo lo manda la TABLA PEGADA, no la lista K. |
| `FILA_K` | `5` | --- Formulas que se escriben ---------------------------------------------- IMPORTANTE: por COM las formulas se escriben en INGLES y con COMA como separador, aunque en pantalla se vean en espanol con… |
| `FORMULA_K` | `'=LET(x,UNIQUE(VSTACK(F{f}:F{tope},A{f}:A{tope})),FILTER(x,(x<>0)*(x<>"")))'` |  |
| `TOPE_K` | `1000` |  |
| `FILA_I` | `9` |  |
| `FORMULA_I` | `'=LET(x,UNIQUE(C{f}:C{tope}),FILTER(x,(x<>0)*(x<>"")))'` |  |
| `TOPE_I` | `4345` |  |
| `BLOQUES` | `lista de 3 elementos: ('#3', 5, [('L', 'P'), ('R', 'U')], 'K'), ('SSCC', 9, [('A', 'G')], 'K'), ('SSCC', 9, [('J', 'K')], 'I'), …` | --- Bloques de formulas que hay que estirar o cortar ---------------------- (hoja, primera_fila, [(col_ini, col_fin), ...], que define el largo) "K" -> tantas filas como empresas haya en K de la hoja… |
| `CONFIG_PATH` | `_cfg.carpeta_config() / 'config.json'` | CONFIG COMPARTIDO config.json es compartido con el Revisor y el resto de los actualizadores. |
| `SECCION_CONFIG` | `'modo_15min'` | Modo 15 minutos: config.json se comparte con la version horaria, que vive en la misma raiz con el mismo __comun__/ y el mismo __config__/. |
| **— TRASPASO DESDE EL REVISOR —** | | |
| `TRASPASO_ORIGEN` | `_traspaso.ORIGEN` |  |
| `TRASPASO_VERSION_MAX` | `_traspaso.VERSION_ACTUAL` |  |

### Funciones

#### `def leer_config()`

#### `def guardar_config(data)`

#### `def leer_traspaso(argv)`

#### `def buscar_hoja(wb, nombre)`

Busca la hoja tolerando tildes y mayusculas.

#### `def col_num(letra)`

#### `def ultima_fila(sh, col, desde=1)`

Ultima fila con ALGO en la columna, mirando de abajo hacia arriba.
Cuenta las cadenas vacias como contenido: para el desbordamiento un "" es
tan estorbo como un numero.

#### `def recalcular(app, log, motivo)`

Recalcula UNA vez y dice cuanto tardo.

El libro se queda en calculo MANUAL de punta a punta. Con automatico, cada
AutoFill dispara un recalculo completo, y las formulas de aca son caras: L5
es =SUMIF(A:A,K5,D:D), un SUMIF de COLUMNA ENTERA repetido por cada empresa,
y J9/K9 evaluan su SUMIF dos veces (una en la condicion y otra en el
resultado). Recalcular cuatro veces a proposito, en vez de una por cada
escritura, es la diferencia entre segundos y minutos.

Se cronometra y queda en el log: si algun mes se pone lento, se ve donde.

#### `def paso_pegar_tabla(sh1, sh3, log)`

I9:K del cuadro 1 -> A5:C de la hoja #3. Solo valores.

#### `def paso_formula_desbordada(sh, celda, formula, col, fila, log, etiqueta)`

Limpia la columna y escribe la formula. Devuelve la ultima fila ocupada.

Limpiar PRIMERO es obligatorio: cualquier celda no vacia debajo hace que la
formula desbordada tire #DESBORDAMIENTO, y al reliquidar el archivo llega
con los datos del mes anterior.

#### `def paso_estirar(sh, fila_ini, bloques, hasta, log)`

Deja las formulas de esos bloques cubriendo exactamente hasta 'hasta'.

#### `def paso_validar_signos(sh, log)`

AVISO, no corta. Comprueba lo mismo que valida CuadroPago antes de armar
la matriz: en la tabla I:K, todo numero de la columna J (paga) tiene que ser
NEGATIVO y todo numero de la K (recibe) POSITIVO.

Se avisa aca porque CuadroPago ATRAPA su propio error: muestra un MsgBox y
sale con Exit Sub sin escribir la matriz. Corriendola a mano se ve el cartel,
pero conviene saber de antemano si va a fallar. Devuelve True si esta OK.

#### `def ejecutar(rutas, op, log, progreso)`

Corre la secuencia completa. Lo unico opcional es guardar. La tasa (O2)
no se toca: solo se anota en el log.

op: {"guardar": bool}
Devuelve (ok, resumen).

**— VENTANA —**

#### `def main()`


---

## `Revisor_Relq/__15min__/actualizadores/Actualiza_Cuadro1.py`

> Actualiza la hoja "01.SSCC_Recurso_Técnico" de 1_CUADROS_PAGO_SSCC  (15 MIN)
> Junta, en una sola tabla apilada, los pagos por empresa de:
>
>   PLANILLA 4  (4_REMUNERACIÓN_SC_CO_Y_Pagos_Retiros_*), una hoja por tipo:
>       hojas PAGO_EMPRESAS_*  (SC_SSCC, CO, CO_ERNC, BESS, CPF(-), CRA, ...)
>       B1 (celda combinada B1:D1) -> el tipo de pago
>       A3:D  Empresa | RECIBE | PAGA | Paga+Recibe   (la fila TOTAL no entra)
>
>   PLANILLA 8  (8_REMUNERACIÓN_CONTROL_CONTINGENCIAS_*), hoja RESUMEN, fila 9:
>       C tipo | D empresa | E recibe | F paga | G neto
>
> DESTINO, hoja 01.SSCC_Recurso_Técnico, desde la fila 9:
>     B  tipo de pago        C  Empresa      D  RECIBE      E  PAGA     F  SEN
>     A y G son formula: se estiran o se cortan al largo de la tabla.
>     Las filas con RECIBE y PAGA en 0 no se pegan (se ve mas limpio).
>
> *(el encabezado sigue arriba de todo en el archivo)*

**Importa:** `pathlib`, `re`, `sys`, `time`, `tkinter`, `traceback`, `zipfile`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `DIR_SCRIPT` | `Path(__file__).resolve().parent` |  |
| **— CONFIGURACION —** | | |
| `HOJA_DESTINO` | `'01.SSCC_Recurso_Técnico'` |  |
| `FILA_DESTINO` | `9` |  |
| `COLS_DATOS` | `('B', 'F')` |  |
| `COLS_FORMULA` | `('A', 'G')` |  |
| `COLS_EMPRESAS` | `('I', 'K')` |  |
| `HOJA_RESUMEN` | `'RESUMEN'` | Resumen de la planilla 1: lo de antes de actualizar, y la resta |
| `FILAS_RESUMEN` | `(10, 28)` |  |
| `COLS_RESUMEN` | `{'actual': 'C', 'anterior': 'E', 'resta': 'F'}` |  |
| `PREFIJO_HOJAS_P4` | `'PAGO_EMPRESA'` | Planilla 4 |
| `FILA_DATOS_P4` | `3` |  |
| `CELDA_TIPO_P4` | `('B', 1)` |  |
| `HOJA_P8` | `'RESUMEN'` | Planilla 8 |
| `FILA_DATOS_P8` | `9` |  |
| `COLS_P8` | `{'tipo': 'C', 'empresa': 'D', 'recibe': 'E', 'paga': 'F', 'neto': 'G'}` |  |
| `CARPETA_ENT` | `'00 Entregables'` |  |
| `PATRONES` | `{'p4': '^4_remuneracion_sc', 'p8': '^8_remuneracion_control', 'cuadro_1': '^1_cuadros'}` |  |
| `F_EMPRESAS` | `'=LET(c,$C$9:$C${u},e,UNIQUE(FILTER(c,c<>"")),s,SUMIF(c,e,$G$9:$G${u}),FILTER(e,ABS(s)>0.…` | Formulas de I9, J9 y K9, en ingles y con coma (por COM no se pueden escribir en espanol): UNIQUE = UNICOS, FILTER = FILTRAR, SUMIF = SUMAR.SI. |
| `F_PAGA` | `'=LET(s,SUMIF($C$9:$C${u},I9#,$G$9:$G${u}),IF(s<-0.00001,s,""))'` |  |
| `F_RECIBE` | `'=LET(s,SUMIF($C$9:$C${u},I9#,$G$9:$G${u}),IF(s>0.00001,s,""))'` |  |
| `EPS_CERO` | `1e-05` | Tolerancia para decir que una fila o una empresa "es 0". |
| `F_TOTALES` | `dict de 6 claves: 'F3', 'G3', 'F4', …` | Totales de arriba (F3:G5) |
| `CONFIG_PATH` | `_cfg.carpeta_config() / 'config.json'` | CONFIG COMPARTIDO config.json es compartido con el Revisor y el resto de los actualizadores. |
| `SECCION_CONFIG` | `'modo_15min'` | Modo 15 minutos: config.json se comparte con la version horaria, que vive en la misma raiz con el mismo __comun__/ y el mismo __config__/. |
| **— TRASPASO DESDE EL REVISOR —** | | |
| `TRASPASO_ORIGEN` | `_traspaso.ORIGEN` |  |
| `TRASPASO_VERSION_MAX` | `_traspaso.VERSION_ACTUAL` |  |
| `TIPOS_P1` | `{clave_tipo(t): t for t in ('CO ERNC',)}` | Tipos que la planilla 1 escribe distinto que la 4. |

### Funciones

#### `def leer_config()`

#### `def guardar_config(data)`

#### `def leer_traspaso(argv)`

#### `def col_num(letra)`

#### `def buscar_archivo(carpeta_reliq, patron)`

El mas reciente de 00 Entregables que calce, sin temporales ni copias.

**— LECTURA DE LOS ORIGENES (sin Excel) —**

#### `def hojas_de(ruta)`

#### `def leer_p4(ruta, log)`

(tipos en orden, filas). filas: [tipo, empresa, recibe, paga, sen].

#### `def leer_p8(ruta, log)`

(tipos en orden, filas) del RESUMEN de la planilla 8.

#### `def combinar(existentes, tipos_p4, tipos_p8, nuevas_p4, nuevas_p8, hacer_p4, hacer_p8, log)`

La tabla final, B:F. La planilla que no se actualiza se toma de las filas
que ya estaban (`existentes`), clasificadas por su tipo.

tipos_p8 None: no se pudo leer la planilla 8, y entonces es de la 8 todo lo
que no es de la 4. Devuelve (filas, n_p4, n_p8).

#### `def nombres_de_la_1(filas)`

Las filas con el tipo escrito como lo busca la planilla 1 (TIPOS_P1),
vengan de los origenes o conservadas de antes.

#### `def sin_ceros(filas)`

(filas sin las que traen RECIBE y PAGA en 0, cuantas se sacaron).

#### `def n_empresas(filas)`

Las empresas que va a listar I9: distintas en C (UNICOS no distingue
mayusculas, asi que aca tampoco) y con total (columna SEN) distinto de 0.
Es solo para el log: la lista la arma la formula.

#### `def formulas_empresas(ultima)`

Las formulas de I9, J9 y K9 para una tabla que llega a `ultima`.

**— ESCRITURA (xlwings) —**

#### `def ultima_fila(sh, col, desde=1)`

#### `def actualizar_en_libro(sh, rutas, hacer_p4, hacer_p8, log, progreso=lambda *a: None)`

Trabaja sobre la hoja destino YA ABIERTA. No recalcula ni guarda.
Devuelve (n_filas, n_p4, n_p8, n_empresas).

#### `def guardar_anterior(sh, log)`

RESUMEN: C10:C28 como valor en E, y F = E - C. Va ANTES de escribir los
datos nuevos: despues, E seria igual a C y la resta daria siempre 0.

#### `def revisar_resumen(sh, log)`

Lo raro del RESUMEN ya recalculado: [aviso], vacio si esta bien.

#### `def ejecutar(rutas, hacer_p4, hacer_p8, copiar_resumen, log, progreso)`

Abre la planilla 1, actualiza, recalcula y guarda. (ok, resumen, avisos).

**— VENTANA (chica, a proposito) —**

#### `def main()`


---

## `Revisor_Relq/__15min__/actualizadores/Actualiza_Pagos_Varios.py`

> Arma pagos_varios_AAMM.csv desde las planillas 3, 5 y 6  —  VERSION 15 MIN
> Reemplaza, en el modo 15 minutos, a Actualiza_Access_P9.py: los mismos cuatro
> bloques de las planillas 3, 5 y 6 ya no se cargan en el Access
> Ocupar_este_para_Reliquidacion, sino que se escriben en un CSV:
>
>     04 Planilla 9/pagos_varios_AAMM.csv
>     Fecha_Hora,CONFIGURACION,Central,Pago,Tipo_pago,Bloque_15min
>
> DE DONDE SALE CADA DATO  —  confirmado por la usuaria el 2026-10-28
>  | Fuente   | Archivo | Hoja                       | Fecha | Central | Pago | Tipo | Bloque |
>  |----------|---------|----------------------------|-------|---------|------|------|--------|
>  | SUBASTAS | 3_      | DB                         |  (*)  |   BF    |  BH  |  BE  |   BG   |
>  | CRA      | 5_      | CÁLCULO_CRA                |  AV   |   AX    |  AY  |  AZ  |   BA   |
>  | CO_ERNC  | 6_      | ENERGIA_Y_CALCULO_CO_ERNC  |  BB   |   BE    |  BF  |  BG  |   BD   |
>  | REA      | 6_      | CALCULO_REA_CENTRAL        |  matriz (ver abajo)                    |
>
> *(el encabezado sigue arriba de todo en el archivo)*

**Importa:** `calendar`, `csv`, `datetime`, `io`, `os`, `pathlib`, `re`, `sys`, `time`, `tkinter`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `DIR_SCRIPT` | `Path(__file__).resolve().parent` |  |
| **— CONFIGURACION —** | | |
| `CARPETA_P9` | `'04 Planilla 9'` |  |
| `ENCABEZADO_CSV` | `['Fecha_Hora', 'CONFIGURACION', 'Central', 'Pago', 'Tipo_pago', 'Bloque_15min']` |  |
| `FORMATO_FECHA` | `'%d/%m/%Y %H:%M'` |  |
| `ENCODING_CSV` | `'utf-8-sig'` |  |
| `BLOQUES_POR_DIA` | `96` |  |
| `BLOQUES_POR_HORA` | `4` |  |
| `EPS_CERO` | `1e-12` |  |
| `FILAS_BUSCAR_ENCABEZADO` | `20` |  |
| `PLANILLAS` | `dict de 3 claves: 'p3', 'p5', 'p6', …` |  |
| `ORDEN_PL` | `['p3', 'p5', 'p6']` |  |
| `FUENTES` | `lista de 4 elementos: {'nombre': 'SUBASTAS', 'planilla': 'p3', 'hoja': 'DB', 'fila_datos': 3, 'horaria': True, 'fecha': None, 'central': 'BF', 'pago': 'BH', 'tipo': 'BE', 'bloque': 'BG'}, {'nombre': 'CRA', 'planilla': 'p5', 'hoja': 'CÁLCULO_CRA', 'fila_datos': 9, 'fecha': 'AV', 'central': 'AX', 'pago': 'AY', 'tipo': 'AZ', 'bloque': 'BA'}, {'nombre': 'CO_ERNC', 'planilla': 'p6', 'hoja': 'ENERGIA_Y_CALCULO_CO_ERNC', 'fila_datos': 9, 'fecha': 'BB', 'central': 'BE', 'pago': 'BF', 'tipo': 'BG', 'bloque': 'BD'}, …` | Los cuatro bloques, en el orden en que van en el CSV. |
| `ENCABEZADOS` | `dict de 6 claves: 'pago', 'central', 'tipo', …` | Encabezados aceptados por campo, en orden de preferencia (se comparan sin tildes, espacios ni guiones bajos). |
| `CAMPOS_OPCIONALES` | `('fecha', 'hora')` |  |
| `MAX_HORAS_MES` | `745` |  |
| `ZONA_ENCABEZADO` | `('A', 'EZ')` |  |
| `MAX_DISTANCIA_ENCABEZADO` | `8` |  |
| `FUENTES_POR_NOMBRE` | `{f['nombre']: f for f in FUENTES}` |  |
| `RE_AAMM` | `re.compile('[_\\s](\\d{4})(?=[_\\s.])')` | AAMM del nombre del archivo: '..._2609_R01D.xlsm' -> 2609. |
| `CONFIG_PATH` | `_cfg.carpeta_config() / 'config.json'` | CONFIG COMPARTIDO config.json es compartido con el Revisor y el resto de los actualizadores. |
| `SECCION_CONFIG` | `'modo_15min'` | Modo 15 minutos: config.json se comparte con la version horaria, que vive en la misma raiz con el mismo __comun__/ y el mismo __config__/. |
| **— TRASPASO DESDE EL REVISOR —** | | |
| `TRASPASO_ORIGEN` | `_traspaso.ORIGEN` |  |
| `TRASPASO_VERSION_MAX` | `_traspaso.VERSION_ACTUAL` |  |

### Funciones

#### `def leer_config()`

#### `def guardar_config(data)`

#### `def leer_traspaso(argv)`

#### `def aamm_de_nombre(ruta)`

El AAMM del nombre de un archivo, o None. Un AAMM valido tiene mes 1..12.

#### `def detectar_aamm(rutas)`

(aamm, motivo). Si los archivos son de meses distintos, devuelve None.

#### `def buscar_planilla(carpeta_reliq, patron)`

La planilla 3, 5 o 6: en 00 Entregables (ver revisor/entregables.py).

#### `def ruta_salida(carpeta_p9, aamm)`

#### `def fecha_de(v)`

Lo que venga en la celda de fecha -> datetime redondeado al minuto, o None.
Por ZIP llega el numero de serie de Excel; por xlwings, un datetime.

#### `def bloque_de_fecha(f)`

(dia-1)*96 + hora*4 + minuto/15 + 1: la regla con la que calza el
pagos_varios de referencia en todas sus filas. En un mes con cambio de hora
no calza los dias siguientes: se avisa.

#### `def bloque_en_su_hora(bloque, hora)`

El bloque llevado a su Hora Mensual (1 = primera hora del mes), en el
mismo cuarto. Si ya cae en esa hora, o no hay hora, queda igual.

#### `def dia_de_hora_extra(maximo, anio, mes)`

El dia de 25 horas (abril), si la numeracion de la planilla la cuenta: el
bloque mas alto pasa de 96 por dia. Si no, None.

#### `def fecha_de_bloque(bloque, anio, mes, dia_extra=None)`

dia_extra: el de 25 horas; desde ahi los bloques van 4 adelante del reloj
y la hora 23:00 de ese dia sale dos veces.

#### `def reparar_texto(v)`

Repara un UTF-8 que se leyo como Windows-1252: 'CABAÃ‘A' -> 'CABAÑA'.
Un texto que ya esta bien vuelve igual.

#### `def fmt_pago(v)`

Como el de referencia: la representacion mas corta que vuelve al mismo
numero (3112.342612166663), sin '.0' en los enteros.

#### `def leer_columnas(ruta, hoja, columnas, log)`

{COL: {fila: valor}} desde la fila 1. Primero sin Excel (ZIP/XML); si eso
no funciona, con xlwings en solo lectura.

#### `def leer_zona(ruta, hoja, col_ini, col_fin, fila_fin, log)`

{COL: {fila: valor}} de col_ini:col_fin, filas 1..fila_fin (para buscar
encabezados). Sin Excel si se puede; si no, con xlwings.

#### `def ubicar_encabezado(zona, respaldo=None, encabezados=ENCABEZADOS, opcionales=CAMPOS_OPCIONALES, max_dist=MAX_DISTANCIA_ENCABEZADO)`

Busca la tabla por sus encabezados. Devuelve (fila, {campo: COL}, n_tablas)
o None. respaldo: {campo: COL} de la tabla esperada, para elegir si hay mas
de una que calce (la mas cercana a su "pago").

#### `def leer_matriz(ruta, fte, anio_mes, log)`

REA como matriz: una fila del CSV por central (columna) y bloque (fila)
con monto distinto de 0. Orden: central por central, como la tabla de antes.
Si B viene solo en la primera fila de cada dia (celdas combinadas), se
arrastra hacia abajo.

#### `def repartir_horas(filas)`

Las filas de una fuente horaria, con cada hora repartida en sus 4 cuartos.

Solo si todas caen en el primer cuarto de su hora; si no, la planilla ya
viene en 15 minutos y se devuelven las mismas filas.

#### `def leer_fuente(ruta, fte, anio_mes, log)`

Las filas de una fuente, ya en el formato del CSV, y los avisos.

#### `def generar(rutas, aamm, salida, log, progreso=lambda *a: None)`

rutas: {"p3":..., "p5":..., "p6":...}. Escribe `salida` y devuelve
(filas, resumen_por_tipo, avisos). Ante un problema lanza la excepcion sin
tocar el archivo anterior.

**— VENTANA —**

#### `def main()`


---

## `Revisor_Relq/__15min__/actualizadores/Actualiza_SC_CO.py`

> Actualiza la hoja "SC y CO" de la planilla 5_  —  VERSION 15 MINUTOS
> Pega los SC y los CO de los EMBALSES, con su prorrata por servicio.
> Metodologia: la del CRA de Balance_SSCC (trazabilidad v5, seccion 6.6),
> confirmada por la usuaria el 2026-10-23.
>
> *(el encabezado sigue arriba de todo en el archivo)*

**Importa:** `datetime`, `json`, `os`, `pathlib`, `re`, `socket`, `sys`, `time`, `tkinter`, `traceback`, `unicodedata`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `DIR_SCRIPT` | `Path(__file__).resolve().parent` |  |
| `CENTRALES_EMBALSE` | `lista de 27 elementos: 'CANUTILLAR-1', 'CANUTILLAR-2', 'ELTORO-1', …` | Centrales de embalse OJO: esta lista esta TAMBIEN en Revisor_Reliquidacion_15min.py. |
| **— Configuracion de origenes y destino —** | | |
| `HOJA_DESTINO` | `'SC y CO'` |  |
| `FILA_DESTINO` | `9` |  |
| `COLS_ID` | `('C', 'G')` | Tres bloques de VALORES: identificacion (C:G), las 18 prorratas (I:Z) y las tres sumas por servicio (AA:AC). |
| `COLS_PRO` | `('I', 'Z')` |  |
| `COLS_SUMA` | `('AA', 'AC')` |  |
| `BLOQUES_FORMULA` | `[('AD', 'AD'), ('AF', 'AG'), ('AI', 'AI')]` | Bloques de formulas, EN BLOQUES y no un rango corrido: AE y AH no llevan formula, y a la derecha (AT:AV) esta la tabla dict_SCCO, que es un maestro. |
| `COL_FIN_CONTROL_FORMULAS` | `'AS'` | Hasta donde se mira la fila 9 para avisar si hay formulas fuera de la particion (la tabla dict_SCCO empieza en AT). |
| `COL_TIPO` | `'D'` |  |
| `COL_CLAVE` | `'C'` |  |
| `COL_CENTRAL` | `'E'` |  |
| `N_ID` | `5` |  |
| `N_PRO` | `18` |  |
| `N_SUMA` | `3` |  |
| `TIPO_SC` | `'SCCF'` |  |
| `TIPO_CO` | `'CO'` |  |
| `BLOQUES_POR_DIA` | `96` | Bloques de 15 minutos por dia en la formula de Clave_Bloque de SC (la del Excel). |
| `SUMAS_SC` | `{'CPF': (0, 1, 6, 7, 12, 13), 'CSF': (2, 4, 8, 10, 14, 16), 'CTF': (3, 5, 9, 11, 15, 17)}` | Posiciones dentro de I:Z (0 = I) que suma cada servicio, igual que las formulas AA:AC del libro. |
| `FUENTES` | `dict de 2 claves: 'SC', 'CO', …` |  |
| `ORDEN` | `['SC', 'CO']` |  |
| `RE_UNIDAD` | `re.compile('-\\d+\\s*$')` | Una central "-numero" que no este en la lista es sospechosa: el sufijo indica unidad, y las unidades son justamente lo que tienen los embalses. |
| `CONFIG_PATH` | `_cfg.carpeta_config() / 'config.json'` | config.json es compartido con el Revisor y el resto de los actualizadores. |
| `SECCION_CONFIG` | `'modo_15min'` | Modo 15 minutos: config.json se comparte con la version horaria, que vive en la misma raiz con el mismo __comun__/ y el mismo __config__/. |
| **— TRASPASO DESDE EL REVISOR —** | | |
| `TRASPASO_ORIGEN` | `_traspaso.ORIGEN` |  |
| `TRASPASO_VERSION_MAX` | `_traspaso.VERSION_ACTUAL` |  |

### Funciones

#### `def leer_config()`

#### `def guardar_config(data)`

#### `def leer_traspaso(argv)`

#### `def quitar_filtros(sh, log=print)`

Muestra todas las filas de una hoja que tiene un filtro aplicado.

Hay que hacerlo ANTES de pegar: con un filtro puesto en el destino, la
escritura de un bloque de valores no cae en las filas que corresponden
(en Cálculo_Sobrecostos quedó una fila con la fecha en todas las columnas;
sin el filtro salió bien, usuaria 2026-10-29). Se limpia solo el criterio:
las flechas del filtro quedan. Cubre el filtro de la hoja y el de las
tablas (ListObjects). Devuelve cuantos filtros se limpiaron.

#### `def buscar_hoja(wb, nombre)`

#### `def col_num(letra)`

#### `def col_letra(n)`

#### `def ultima_fila(sh, col, desde=1)`

#### `def dia_de(v)`

DIA() de Excel para lo que venga en la celda de fecha: un datetime (xlwings),
un numero de serie, o un texto "dd-mm-aaaa" / "dd/mm/aaaa" / "aaaa-mm-dd"
(el CSV). None si no se entiende.

#### `def clave_bloque(dia, bloque)`

DIA & "#" & bloque, como lo arma el Excel ("1#38").

#### `def leer_sc(app, ruta, cfg, log)`

Devuelve (filas_id, filas_pro, filas_suma, avisos) del Calculo_Sobrecostos.

filas_id:   5 valores (C:G).
filas_pro:  las 18 prorratas (I:Z), tal cual.
filas_suma: CPF, CSF, CTF (AA:AC), sumadas desde las 18.

#### `def leer_co(ruta, cfg, log)`

Devuelve (filas_id, filas_pro, filas_suma, avisos) del Reporte_CRA (csv).
filas_pro va vacia: el CSV no trae el desglose ID / Pmax / Real.

#### `def leer_bloque_destino(sh, tipo, log)`

Lee del propio destino las filas de un tipo (SCCF o CO).

Sirve para conservar el bloque que el usuario NO eligio actualizar: como los
dos bloques van uno debajo del otro, hay que reescribirlos juntos.

#### `def controlar_formulas(sh, log)`

Mira la fila 9 entre AD y COL_FIN_CONTROL_FORMULAS y avisa si la
particion BLOQUES_FORMULA no calza con el libro: una columna de la particion
sin formula (se estiraria vacia) o una formula fuera de la particion (no se
estiraria). No cambia nada: solo avisa.

#### `def actualizar_en_libro(app, wb_d, rutas, hacer, aamm_respaldo, log, progreso)`

El trabajo de verdad, sobre un libro YA ABIERTO: lee los origenes, limpia
y escribe la hoja "SC y CO" y estira las formulas. No cambia el modo de
calculo, no recalcula ni guarda: eso es de quien abrio el libro.

Lo usan ejecutar() (la ventana de este script) y Actualiza_datos.py, que en
15 minutos tiene SC y CO como casillas de la planilla 5 junto con FD y
prorrata, sobre el mismo libro abierto.

rutas: {"SC": Calculo_SobrecostosSSCC, "CO": Reporte_CRA (.csv)}; solo hacen
       falta las de lo que se pide en `hacer`.
Devuelve (hoja, n_sc, n_co, avisos). Ante un problema lanza la excepcion.

#### `def ejecutar(rutas, hacer, aamm_respaldo, log, progreso)`

hacer: subconjunto de ["SC", "CO"]. Devuelve (ok, resumen).

**— VENTANA —**

#### `def main()`


---

## `Revisor_Relq/__15min__/actualizadores/Actualiza_Sobrecostos.py`

> Actualiza Cálculo_SobrecostosSSCC  —  VERSION 15 MIN
> Ventana propia de 00 Entregables/01 Sobrecostos/Cálculo_SobrecostosSSCC_AAMM_*.xlsm,
> separada de la de las planillas 3, 5 y 6 (usuaria, 2026-10-30). Dos casillas:
>
>   FD           hojas FD_* desde SSCC_Desempeno (MAPEO_SOBRECOSTOS_FD)
>   SOBRECOSTOS  hoja SOBRECOSTOS!A7:R desde
>                01 Sobrecostos/SC_CfrecSinFD_AAMM_para_coyailen.csv, con las
>                formulas de S:EH al largo de lo pegado
>
> El motor es el mismo de Actualiza_datos.py (ejecutar_actualizacion con la
> planilla "sc"): aca solo esta la ventana. Corre en un hilo aparte, asi que
> la ventana no se congela mientras trabaja.
>
> Se puede correr solo, o recibir del Revisor la ruta de un JSON de traspaso.

**Importa:** `pathlib`, `sys`, `tkinter`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `DIR_SCRIPT` | `Path(__file__).resolve().parent` |  |
| `CLAVES` | `dict de 3 claves: 'destino', 'sscc', 'coyailen', …` | Claves del JSON de traspaso de cada archivo de la ventana. |

### Funciones

#### `def main()`


---

## `Revisor_Relq/__15min__/actualizadores/Actualiza_datos.py`

**Importa:** `json`, `os`, `pathlib`, `re`, `socket`, `sys`, `time`, `tkinter`, `traceback`, `unicodedata`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `_RAIZ_COMUN` | `Path(__file__).resolve().parents[2]` | Implementaciones compartidas; los envoltorios conservan la interfaz historica. |
| `CONFIG_PATH` | `_cfg.carpeta_config() / 'config.json'` | config.json es compartido con el Revisor y el resto de los actualizadores. |
| `SECCION_CONFIG` | `'modo_15min'` | Modo 15 minutos: config.json se comparte con la version horaria, que vive en la misma raiz con el mismo __comun__/ y el mismo __config__/. |
| `TRASPASO_ORIGEN` | `_traspaso.ORIGEN` | ── Traspaso desde el Revisor ─────────────────────────────────────────────── El Revisor escribe un JSON en __config__/AAAA/MM Mes/ y pasa su ruta como argv[1]. |
| `TRASPASO_VERSION_MAX` | `_traspaso.VERSION_ACTUAL` |  |
| `MAPEO_SOBRECOSTOS_FD` | `lista de 6 elementos: {'hoja_origen': 'CT Diario', 'cols_origen': [('D', 'I')], 'fila_ini_origen': 12, 'fila_det_origen': 'D', 'hoja_destino': 'FD_CT', 'cols_destino': [('C', 'H')], 'fila_ini_destino': 12, 'fila_det_destino': 'C', 'cols_formulas': [('B', 'B')]}, {'hoja_origen': 'CPF Horario', 'cols_origen': [('B', 'J')], 'fila_ini_origen': 12, 'fila_det_origen': 'B', 'hoja_destino': 'FD_CPF', 'cols_destino': [('C', 'K')], 'fila_ini_destino': 12, 'fila_det_destino': 'C', 'cols_formulas': [('B', 'B'), ('L', 'P')]}, {'hoja_origen': 'CSF Horario', 'cols_origen': [('B', 'H')], 'fila_ini_origen': 12, 'fila_det_origen': 'B', 'hoja_destino': 'FD_CSF', 'cols_destino': [('C', 'I')], 'fila_ini_destino': 12, 'fila_det_destino': 'C', 'cols_formulas': [('A', 'B'), ('J', 'M')]}, …` |  |
| `MAPEO_P3_FD` | `lista de 3 elementos: {'hoja_origen': 'CPF Horario', 'cols_origen': [('B', 'J')], 'fila_ini_origen': 12, 'fila_det_origen': 'B', 'hoja_destino': 'CPF_FD', 'cols_destino': [('F', 'N')], 'fila_ini_destino': 9, 'fila_det_destino': 'F', 'cols_formulas': [('A', 'E'), ('P', 'R')]}, {'hoja_origen': 'CSF Horario', 'cols_origen': [('B', 'H')], 'fila_ini_origen': 12, 'fila_det_origen': 'B', 'hoja_destino': 'CSF_FD', 'cols_destino': [('F', 'L')], 'fila_ini_destino': 9, 'fila_det_destino': 'F', 'cols_formulas': [('A', 'E'), ('N', 'O'), ('Q', 'Y')]}, {'hoja_origen': 'CTF Horario', 'cols_origen': [('B', 'I')], 'fila_ini_origen': 12, 'fila_det_origen': 'B', 'hoja_destino': 'CTF_FD', 'cols_destino': [('F', 'M')], 'fila_ini_destino': 9, 'fila_det_destino': 'F', 'cols_formulas': [('A', 'E'), ('O', 'Q'), ('S', 'Z')]}, …` | Planilla 3, modo 15 minutos: en las tres hojas el bloque que se pega empieza en la F (antes D / E / E). |
| `MAPEO_P5_FD` | `lista de 3 elementos: {'hoja_origen': 'CPF Horario', 'cols_origen': [('B', 'J')], 'fila_ini_origen': 12, 'fila_det_origen': 'B', 'hoja_destino': 'FD_CPF', 'cols_destino': [('B', 'J')], 'fila_ini_destino': 7, 'fila_det_destino': 'B', 'cols_formulas': [('A', 'A')]}, {'hoja_origen': 'CSF Horario', 'cols_origen': [('B', 'H')], 'fila_ini_origen': 12, 'fila_det_origen': 'B', 'hoja_destino': 'FD_CSF', 'cols_destino': [('B', 'H')], 'fila_ini_destino': 7, 'fila_det_destino': 'B', 'cols_formulas': [('A', 'A')]}, {'hoja_origen': 'CTF Horario', 'cols_origen': [('B', 'I')], 'fila_ini_origen': 12, 'fila_det_origen': 'B', 'hoja_destino': 'FD_CTF', 'cols_destino': [('B', 'I')], 'fila_ini_destino': 7, 'fila_det_destino': 'B', 'cols_formulas': [('A', 'A')]}, …` |  |
| `MAPEO_P6_FD` | `lista de 1 elementos: {'hoja_origen': 'CT Diario', 'cols_origen': [('B', 'B'), ('D', 'I')], 'fila_ini_origen': 12, 'fila_det_origen': 'B', 'hoja_destino': 'FD', 'cols_destino': [('B', 'H')], 'fila_ini_destino': 7, 'fila_det_destino': 'B', 'cols_formulas': []}, …` |  |
| `SOBRECOSTOS_COYAILEN` | `dict de 6 claves: 'hoja_destino', 'fila_ini', 'col_ini', …` | ── SOBRECOSTOS desde SC sin FD (para Coyailen) ───────────────────────────── Modo 15 minutos (usuaria, 2026-10-29): la hoja SOBRECOSTOS de Cálculo_SobrecostosSSCC se llena con la salida de Reorganiza… |
| `_RE_FECHA` | `re.compile('^(\\d{1,2})[-/](\\d{1,2})[-/](\\d{4})(?:[ T](\\d{1,2}):(\\d{2})(?::(\\d{2}))?…` |  |
| `_RE_FECHA_ISO` | `re.compile('^(\\d{4})-(\\d{2})-(\\d{2})(?:[ T](\\d{1,2}):(\\d{2})(?::(\\d{2}))?)?$')` |  |
| `BLOQUES_POR_HORA` | `4` | ── Configuración Prorrata (pivot tabla→matriz) ────────────────────────────── Origen: hoja "Prorrata 15min" (en el modo horario era PRORRATA_HORARIA_TABULAR), fila 2 en adelante. |
| `MAX_FILAS_PRORRATA` | `31 * 24 * BLOQUES_POR_HORA + BLOQUES_POR_HORA` |  |
| `PRORRATA_CONFIG` | `dict de 9 claves: 'hoja_origen', 'fila_ini_origen', 'col_hora', …` |  |
| `SIN_GUARDAR` | `'Se actualizó, pero no se pudo guardar.\n\nEl libro quedó abierto en Excel con los cambio…` |  |

### Funciones

#### `def leer_config()`

#### `def guardar_config(data)`

#### `def leer_traspaso(argv)`

#### `def buscar_sscc_desempeno(carpeta_reliq: Path) -> Path | None`

FD está un nivel arriba de 02 CASO RELIQUIDACION.

#### `def buscar_sobrecostos_xlsm(carpeta_reliq: Path) -> Path | None`

Cálculo_SobrecostosSSCC: en 00 Entregables/01 Sobrecostos (ver
revisor/entregables.py).

#### `def buscar_sc_cfrec_coyailen(carpeta_reliq: Path) -> Path | None`

La salida de Reorganiza_SC_Cfrec.py: 01 Sobrecostos/SC_CfrecSinFD_*_para_coyailen.csv.

#### `def buscar_planilla(carpeta_reliq: Path, prefijo: str) -> Path | None`

La planilla 3, 5 o 6: en 00 Entregables (ver revisor/entregables.py).

#### `def buscar_reporte_cra(carpeta_reliq: Path) -> Path | None`

04 Planilla 9/Reporte_CRA_15min_AAMM.csv — origen del CO de "SC y CO".

#### `def buscar_prorrata(carpeta_reliq: Path) -> Path | None`

04 Planilla 9/Prorrata_Retiros_AAMM…

**— Lógica xlwings —**

#### `def col_letra_a_num(letra: str) -> int`

#### `def expandir_cols(rangos: list) -> list`

#### `def ultima_fila(sheet, col_letra: str, desde: int) -> int`

Última fila con valor O fórmula en la columna, desde 'desde'.

#### `def sheet_last_row_col(sheet, col_num: int, desde: int) -> int`

Última fila con valor o fórmula en columna por número, desde 'desde'.

#### `def ultima_fila_usedrange(sheet, fila_ini: int) -> int`

Última fila usada en la hoja según UsedRange (incluye fórmulas y formatos).

#### `def fmt_tiempo(segundos)`

#### `def aplicar_mapeo(app_xw, wb_o, wb_d, mapeo: list, log_func=print, progreso_func=None)`

Aplica una lista de mapeos entre wb_o (origen) y wb_d (destino).

#### `def valor_csv(texto)`

Texto del csv -> lo que se escribe en Excel. Los numeros van como numero
(con punto decimal, que es como los escribe el csv: si se mandaran como
texto, un Excel en español podria leer "3.5" como 35), las fechas
DD-MM-AAAA / DD/MM/AAAA / AAAA-MM-DD como fecha, lo vacio como celda vacia
y el resto tal cual.

#### `def leer_csv_coyailen(ruta: Path, n_cols: int=18) -> list`

Filas de datos (sin encabezado) del csv para Coyailen, ya convertidas y
con n_cols columnas cada una. Sin filas vacias.

#### `def pegar_sobrecostos_coyailen(wb_d, ruta_csv: Path, cfg: dict=SOBRECOSTOS_COYAILEN, log_func=print) -> int`

Pega el csv para Coyailen en la hoja SOBRECOSTOS desde A7 y borra en A:R
lo que sobre de la pegada anterior. Las formulas de S:EH quedan del mismo
largo que lo pegado (ver ajustar_formulas_al_largo). Devuelve cuantas
filas pego.

#### `def ajustar_formulas_al_largo(sh, f_modelo, nuevo_fin, viejo_fin, col_desde, col_hasta, log_func=print)`

Deja cada columna de col_desde:col_hasta que tenga formula en la fila
f_modelo con esa formula hasta nuevo_fin (Excel corre las referencias
relativas, como al arrastrar) y borra lo que tenga debajo hasta viejo_fin.
Las columnas sin formula en la fila modelo no se tocan. Devuelve cuantas
columnas ajusto.

#### `def aplicar_prorrata(app_xw, wb_o, wb_d, cfg: dict, log_func=print, progreso_func=None)`

Transforma tabla larga (Hora,Suministrador,Valor) a matriz pivote en destino.

#### `def ejecutar_actualizacion(carpeta_reliq: Path, planilla: str, hacer_fd: bool, hacer_otro: bool, log_func=print, progreso_func=None, rutas: dict | None=None, hacer_sc_co: list | None=None, guardar_en: Path | None=None) -> tuple[bool, list]`

planilla: 'sc' | 'p3' | 'p5' | 'p6'
hacer_fd: actualizar FD
hacer_sc_co: solo p5, subconjunto de ["SC", "CO"]: la hoja "SC y CO", con el
       motor de Actualiza_SC_CO.py (actualizar_en_libro) sobre el mismo
       libro abierto. Va despues de FD y prorrata.
hacer_otro: p3/p5/p6=Prorrata. sc=hoja SOBRECOSTOS desde
            SC_CfrecSinFD_AAMM_para_coyailen.csv (reemplaza al "Traer
            Consolidado" del modo horario).
rutas: dict del traspaso del Revisor. Las claves que vengan se usan tal
       cual y NO se vuelve a buscar el archivo; las que falten caen al
       buscar_* de siempre.
guardar_en: ruta completa donde dejar el destino actualizado (Italo,
       2026-12-28: guardar en el disco compartido se corta al final). El
       original se abre de solo lectura y no se toca.
Retorna (ok, lista_rutas_modificadas). (False, [ruta]) es que se actualizo
pero no se pudo guardar: el libro queda abierto en Excel con los cambios.

#### `def ejecutar_en_hilo(*args, **kwargs)`

ejecutar_actualizacion desde un hilo que no es el de la ventana: COM
(xlwings) hay que inicializarlo en cada hilo. Asi la ventana no se congela
mientras corre (usuaria, 2026-10-30).

**— Ventana —**

#### `def main()`


---

## `Revisor_Relq/__15min__/actualizadores/Reorganiza_SC_Cfrec.py`

> Reorganiza SC_CfrecSinFD_AAMM.csv para Coyailen  —  VERSION 15 MIN
> Integra el reorganizar_sc_cfrec.py que mando la usuaria (2026-10-29). La
> logica es la misma; cambia solo de donde lee y donde deja la salida:
>
>     01 Sobrecostos/SC_CfrecSinFD_AAMM.csv                 <- entrada
>     01 Sobrecostos/SC_CfrecSinFD_AAMM_para_coyailen.csv   <- salida
>
> El mes ya no va fijo en el codigo (CLAVE): se toma el SC_CfrecSinFD_* mas
> nuevo de la carpeta, o el que mande el Revisor.
>
> Las columnas de la ENTRADA se toman por su encabezado (ver COLUMNAS): en
> marzo 2026 vino una columna menos antes de "Fecha" y las letras se
> corrieron. Mapeo (salida <- encabezado de la entrada):
>     A = Fecha
>     B = Hora
>
> *(el encabezado sigue arriba de todo en el archivo)*

**Importa:** `csv`, `io`, `os`, `pathlib`, `re`, `sys`, `time`, `tkinter`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `DIR_SCRIPT` | `Path(__file__).resolve().parent` |  |
| **— CONFIGURACION —** | | |
| `CARPETA_SOB` | `'01 Sobrecostos'` |  |
| `PREFIJO_ENTRADA` | `'SC_CfrecSinFD_'` |  |
| `SUFIJO_SALIDA` | `'_para_coyailen'` |  |
| `ENCODING_SALIDA` | `'utf-8-sig'` |  |
| `CLAVE_TRASPASO` | `'sc_cfrec'` | Clave del JSON de traspaso con la entrada (ver CLAVES_TRASPASO del Revisor). |
| `CONFIG_PATH` | `_cfg.carpeta_config() / 'config.json'` | CONFIG COMPARTIDO config.json es compartido con el Revisor y el resto de los actualizadores. |
| `SECCION_CONFIG` | `'modo_15min'` | Modo 15 minutos: todo lo de esta version va dentro de la clave SECCION_CONFIG de config.json (ver Actualiza_Pagos_Varios.py). |
| `COLUMNAS` | `dict de 20 claves: 'clave', 'bloque', 'fecha', …` | Las columnas de la entrada se toman POR ENCABEZADO, no por letra: en marzo 2026 el SinFD trae una columna menos antes de "Fecha" y todo se corrio una letra (usuaria, 2026-10-29). |
| `OPCIONALES` | `('clave',)` |  |
| `COLUMNA_FA` | `'FA'` | Columna de fuegos adicionales (1 = configuracion con FA). |
| `BANDERAS` | `['cpf_mas', 'cpf_menos', 'csf_mas', 'ctf_mas', 'csf_menos', 'ctf_menos']` | Banderas en el orden de salida K..P (asi venian en el original: CTF(+) antes que CSF(-)). |

### Funciones

#### `def leer_config()`

#### `def guardar_config(data)`

#### `def leer_traspaso(argv)`

**— ARCHIVOS —**

#### `def es_salida(ruta)`

#### `def buscar_entrada(carpeta_reliq)`

El SC_CfrecSinFD_*.csv mas nuevo de 01 Sobrecostos (sin las salidas).

#### `def ruta_salida(ruta_entrada)`

Misma carpeta, mismo nombre + _para_coyailen.

#### `def leer_texto(ruta)`

Lee el CSV en UTF-8; si no lo es, cae a Windows-1252 (ANSI).

#### `def reparar_texto(v)`

Repara textos mal codificados, ej: 'DEGAÃ‘' -> 'DEGAÑ'.

#### `def clave_col(texto)`

Encabezado comparable: sin tildes, espacios ni guiones bajos, minusculas.

#### `def ubicar_columnas(encabezado)`

{campo: indice} segun el encabezado. Levanta ValueError con lo que falta.

#### `def a_float(valor)`

#### `def es_uno(valor)`

#### `def es_fa_sin_sscc(fila, ix, i_fa)`

Fila de fuegos adicionales (FA = 1) sin ningun servicio marcado.

#### `def es_caso_especial(fila, ix)`

Caso especial: generacion en GEN TG+TV distinta de 0.

#### `def construir_encabezado(h, ix)`

#### `def transformar_fila(fila, h, ix)`

#### `def combinar(grupo, h, ix)`

Une en una sola fila las filas de una misma configuracion y cuarto de hora
con generacion en GEN TG+TV:
  - D, F, H (salida) = de la primera fila del grupo (como el BUSCARV
                       del proceso manual: Unidad = primera unidad)
  - E (salida)     = suma del Sobrecosto
  - G (salida)     = suma de la Generacion
  - banderas K..P  = se marcan si alguna fila del grupo tiene 1
  - resto          = se toma de la primera fila del grupo

#### `def procesar(ruta_entrada, ruta_sal=None, log=print)`

Escribe la salida y devuelve (ruta_salida, filas_entrada, filas_salida,
bloques_combinados). Las columnas se ubican por encabezado; si falta
alguna levanta ValueError y no escribe nada.

**— VENTANA —**

#### `def main()`


---

## `Revisor_Relq/__15min__/actualizadores/ventana_chica.py`

> Ventana chica comun de los actualizadores  —  VERSION 15 MIN
> La usuaria pidio (2026-10-30) ventanas mas simples, intuitivas y chicas,
> como la de la planilla 1: los botones justos, con su descripcion justa, sin
> tantas rutas ni tanta informacion. Esta es esa ventana, armada una sola vez:
>
>     Titulo                                  (una linea de descripcion)
>     [Mes 2603 · desde el Revisor]           (solo si vino del Revisor)
>     ┌ seccion ─────────────────────────────┐
>     │ ☐ Casilla             nota corta     │
>     │   Etiqueta   nombre_del_archivo.xlsx │  <- verde si esta, rojo si no;
>     └──────────────────────────────────────┘     clic abre la carpeta
>     Estado ...                     00:00:12
>     [ log chico ]
>     [ ACCION ]  [Carpeta…]  [Salir]
>
> *(el encabezado sigue arriba de todo en el archivo)*

**Importa:** `pathlib`, `queue`, `subprocess`, `sys`, `threading`, `time`, `tkinter`, `traceback`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `VERDE` | `'#1e7b34'` |  |
| `ROJO` | `'#c0392b'` |  |
| `GRIS` | `'#666666'` |  |
| `AMARILLO` | `'#fff4c2'` |  |
| `BOTON` | `'#2d7a2d'` |  |
| `FUENTE` | `'Segoe UI'` |  |

### Clases

#### `class VentanaChica`

- `def __init__(self, titulo, descripcion='', traspaso=None, ancho=560, alto=400)`
- `def seccion(self, titulo, parent=None)`
- `def archivo(self, parent, etiqueta, var, crea=False, sangria=0)` — Una linea: etiqueta gris + nombre del archivo en color.
- `def casilla(self, parent, texto, var, nota=None)`
- `def otra_carpeta(self, parent, inicial='', al_elegir=None)` — Casilla «Guardar en otra carpeta», que parte sin marcar.
- `def nota(self, parent, texto)`
- `def boton(self, texto, comando, principal=False)`
- `def pintar(self)`
- `def log(self, m='')` — Seguro desde cualquier hilo.
- `def estado(self, m)`
- `def progreso(self, a=0, t=100, m=None)`
- `def limpiar_log(self)`
- `def correr(self, trabajo, fin, boton=None, hilo=True, estado='Procesando...')` — Corre trabajo() (en un hilo, o en el principal si hilo=False, que es lo que necesitan los que manejan Excel desde ahi)…
- `def iniciar(self)`

### Funciones

#### `def fmt_tiempo(seg)`

#### `def abrir_carpeta(ruta)`

Abre la carpeta de un archivo (o la carpeta misma), subiendo hasta la
primera que exista. No hace nada con los textos entre corchetes.

#### `def texto_archivo(valor, crea=False)`

(texto, color) para mostrar una ruta: solo el nombre del archivo. Un
valor entre corchetes es un aviso ("[no encontrado]") y va en rojo. crea:
es una salida, que puede no existir todavia.

#### `def ruta_en_otra_carpeta(archivo, carpeta)`

El mismo archivo en ``carpeta``; None si es donde ya esta. Levanta
ValueError si la carpeta no existe.


---

## `Revisor_Relq/__15min__/revisor/archivos.py`

> Búsqueda de carpetas y archivos con caché acotada a una relectura.
>
> Por qué existe el caché: una relectura completa hacía 68 recorridos de carpeta
> para 13 carpetas distintas — cada nodo del árbol recorría la carpeta entera de
> nuevo, y encima ``resolver_carpeta`` recorría la raíz una vez por nodo. En un
> disco local no se nota; en la T: cada recorrido es un viaje de red y ahí está el
> tiempo.
>
> Se usa ``os.scandir`` y no ``iterdir`` porque trae la fecha y el tamaño en el
> mismo recorrido: con ``Path.iterdir`` + ``.stat()`` cada archivo cuesta un viaje
> aparte.
>
> El caché está **apagado por omisión** y solo se enciende dentro de
> ``with cache_directorios():``. Fuera de ahí todo lee del disco como siempre, que
> es lo que hace falta para que ``mtime()`` no devuelva datos viejos cuando se
>
> *(el encabezado sigue arriba de todo en el archivo)*

**Importa:** `__comun__`, `datetime`, `os`, `pathlib`, `re`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `TOL_MTIME` | `2` | Segundos de tolerancia al comparar fechas de modificacion entre una copia y su maestro. |
| `RE_COPIA` | `_archivos.PATRON_COPIA` |  |
| `_DIR_CACHE` | `{'on': False, 'datos': {}, 'hits': 0, 'scans': 0}` | Apagado por omisión: fuera del context manager las fechas siempre vienen del disco. |

### Clases

#### `class cache_directorios`

Enciende el caché durante un bloque y publica ``(scans, hits)`` al salir.


### Funciones

#### `def leer_dir(carpeta)`

Obtiene el listado de una carpeta, usando el caché si está encendido.

#### `def buscar_carpeta(base, nombre)`

Busca una subcarpeta tolerando tildes, mayúsculas y espacios extra.

#### `def resolver_carpeta(base, partes)`

Resuelve partes sucesivas; cada una puede ofrecer nombres alternativos.

#### `def buscar_archivo(carpeta, patron_regex, extensiones)`

Devuelve el archivo original más reciente que coincide con el patrón.

#### `def mtime(ruta)`

Fecha de modificación, tomada del recorrido cuando el caché está activo.

#### `def tamano(ruta)`

Tamaño, tomado del recorrido cuando el caché está activo.

#### `def fmt_fecha(ts)`

#### `def iguales_mtime(a, b)`

#### `def fmt_monto(valor)`


---

## `Revisor_Relq/__15min__/revisor/cambio_hora.py`

> Cambios de hora de Chile, detectados solos a partir del AAMM.
>
> Copiado de ``Balance_SSCC/Script/nucleo/cambio_hora.py`` (2026-11-24) para el
> aviso del recuadro «Balance del caso» del Revisor 15 min, que es igual al de la
> ventana del BESS (pedido de la usuaria). Se dejo fuera ``hora_mes_correlativa``
> (usa pandas y el Revisor no la necesita) y se agrego ``bloques_del_mes``.
>
> Se recorre el mes hora por hora en UTC y se mira el desfase de
> ``America/Santiago``: donde cambia, hay cambio de hora. No hay fechas
> escritas a mano, asi que si la ley cambia la fecha basta con que la
> base de zonas horarias (``tzdata``) este al dia.
>
> Dos clases de cambio:
>
> - **adelanta** (septiembre, horario de verano): el reloj salta de 00:00
>
> *(el encabezado sigue arriba de todo en el archivo)*

**Importa:** `calendar`, `dataclasses`, `datetime`, `functools`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `ZONA_HORARIA` | `'America/Santiago'` |  |
| `_UTC` | `datetime.timezone.utc` |  |
| `_UNA_HORA` | `datetime.timedelta(hours=1)` |  |
| `_TODOS_LOS_PERIODOS` | `frozenset(range(1, 25))` |  |

### Clases

`@dataclass(frozen=True)`
#### `class CambioHora`

Un cambio de hora y el dia local que lo sufre.

- `def tipo(self)`
- `def horas_del_dia(self)`
- `def descripcion(self)`

### Funciones

#### `def hay_base_de_zonas()`

False si no se pudo cargar America/Santiago (falta tzdata).

#### `def cambios_de_hora(anio, mes)`

Lista de CambioHora del mes (vacia si no hay cambio).

#### `def cambios_del_periodo(aamm)`

Lo mismo, a partir del AAMM de la ventana (ej. '2609').

#### `def describir_periodo(aamm)`

Texto para la ventana y el log: si el mes tiene cambio y cuando.

#### `def bloques_del_mes(aamm)`

Bloques de 15 minutos del mes: 96 por dia, +-4 por cada hora que el
cambio de hora salta o repite (2976 en un mes de 31 dias sin cambio).

#### `def horas_del_dia(anio, mes, dia)`

Periodos que existen en el dia local de Chile (1..24 normalmente).

El dia que se adelanta la hora falta el periodo del salto; el dia
que se atrasa la hora que se repite se numera despues de la 24
(1..25), como lo traen las ofertas SSCC en su columna E.


---

## `Revisor_Relq/__15min__/revisor/comprimir.py`

> «Comprimir entregables»: ``00 Entregables`` en un .zip con el nombre del balance.
>
>     Balance SSCC mayo 2026 - Reliquidación 01 - Preliminar.zip
>
> Queda dentro de ``00 Entregables`` y lleva todo lo que hay ahi, con subcarpetas y el
> comprimido de antecedentes. Los de versiones anteriores se conservan y no van adentro:
> al comprimir de nuevo, el que habia pasa a «... - v1.zip» (Italo, 2026-12-29).

**Depende de (del repo):** `archivos`

**Importa:** `__comun__`, `os`, `pathlib`, `re`, `zipfile`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `_RE_BALANCE` | `re.compile('^balance[ _-]+sscc\\b.*\\.(zip\|rar\|7z)$')` |  |
| `ETAPAS` | `{'P': 'Preliminar', 'D': 'Definitivo'}` |  |
| `_SUELTOS` | `dict de 4 claves: 'pre', 'preliminar', 'def', …` |  |
| `_YA_COMPRIMIDOS` | `('.xlsm', '.xlsx', '.xlsb', '.zip', '.docx', '.pdf')` | Ya vienen comprimidos por dentro: se guardan tal cual, que es mas rapido. |

### Funciones

#### `def nombre_zip(aamm, proceso)`

('2605', 'R01P') -> 'Balance SSCC mayo 2026 - Reliquidación 01 - Preliminar.zip'.

#### `def es_comprimido_del_balance(nombre)`

True si es el comprimido de un balance: el de ahora o uno anterior.

#### `def ruta_anterior(destino)`

Con que nombre se guarda el que ya habia: el primer « - vN» libre, despues
del numero mas alto, para que el orden diga cual es mas viejo.

#### `def comprimir(carpeta, destino)`

Arma ``destino`` con todo lo de ``carpeta``. Devuelve (cuantos archivos van,
con que nombre quedo guardado el anterior o None).

Se escribe en un .tmp y se renombra al final: si algo falla no queda un .zip a
medias, y el que hubiera sigue como estaba. OSError dice que archivo fallo.


---

## `Revisor_Relq/__15min__/revisor/diagnostico_planilla4.py`

> Resumen en palabras de por que no cuadra V14 (modo 15 minutos).
>
> Son reglas fijas sobre los mismos datos que comparo ``planilla4``:
>
>   1. retiros de otro mes en PAGO_RETIRO
>   2. PAGA: el total es el mismo y cambia el reparto -> otra prorrata
>   3. RECIBE: a una empresa le falta justo lo que a otra le sobra -> la central
>      esta con otro dueno (o el mismo con otro nombre). La central sale del
>      pagos_varios, buscando cuales suman ese monto
>   4. los totales no son iguales -> la 4 se corrio con otra version del origen
>   5. lo que falla dentro de la 4, con la 9 o con pagos_varios
>
> Lo que ninguna regla explica se lista como "sin explicar". No cambia el
> resultado de la verificacion: solo lo explica.
>
> *(el encabezado sigue arriba de todo en el archivo)*

**Importa:** `__comun__`, `collections`, `itertools`, `re`, `revisor`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `MAX_LISTA` | `5` |  |
| `CAMBIO_DUENO` | `'Cambio de empresa o de propietario'` |  |
| `TOL_CENTRAL` | `1.0` | Los montos por central y por empresa salen de los mismos datos y calzan al centavo. |
| `_PREFIJO` | `re.compile('^(PMGD\\s+)?(TER\|HP\|HE\|PFV\|PE\|BESS\|SAE\|CSP\|GEO)[\\s_-]+')` | Sufijos de combustible y prefijos de tecnologia: la misma central viene como «ANDINA-CTA_CAR» o «TER ANDINA U1». |
| `_SUFIJO` | `re.compile('(_(CAR\|DIESEL\|COGEN\|GLP\|GN\|GNL)(_\\w+)*\|\\s+U\\d+\|\\s*\\(.*\\))$')` |  |

### Funciones

#### `def nombre_base(central)`

El nombre de la central sin prefijo de tecnologia ni sufijo.

#### `def misma_central(a, b)`

True si los dos nombres parecen la misma central: iguales sin prefijo ni
sufijo, o uno empieza con el otro (ANDINA y ANDINA-CTA).

#### `def emparejar(difs, tol, tol_rel, solo_completas=False)`

Junta la empresa a la que le sobra con la que le falta lo mismo.

difs: {empresa: (planilla 4, otra)}. Devuelve ([(sobra, falta, monto)],
resto). ``solo_completas``: cada una tiene que estar en un solo lado, que es
lo que pasa cuando la empresa solo cambio de nombre.

#### `def cambios_de_suministrador(x)`

[(empresas en la 4, empresas en la otra, monto)] si el PAGA difiere solo
por retiros que pasaron de un suministrador a otro; None si es otro reparto.

Vale si cada empresa solo cambio de nombre, o si las que cambian son pocas
(hasta un cuarto) y se compensan entre ellas. Con otra prorrata cambian
casi todas y los montos iguales son casualidad.

#### `def centrales_del_monto(montos, monto, tol=TOL_CENTRAL)`

Las centrales que suman ``monto``: todas, o la unica combinacion de hasta
tres. [] si no hay o si hay mas de una posible (no se adivina).

#### `def diagnosticar(comprobaciones, detalle, rutas)`

El ``Diagnostico``; vacio si todo cuadra o si no es la V14.

comprobaciones y detalle van en el mismo orden: la definicion y su
resultado.

#### `def heredar_saltados(casos, reg_anterior)`

Los que ya se habian saltado y siguen iguales: {clave: {usuario, fecha}}.

#### `def cambios_saltados(reg)`

Lo que la persona se salto, para que V15 lo descuente al comparar la 4
con la 1: [{"que", "tipos", "a", "b", "monto", "textos", "claves"}], uno por
par de empresas. a y b son claves; sale todo de la clave del caso.

#### `def aprobado_igual(reg)`

True si no cuadra solo por casos que la persona se salto, todos.


---

## `Revisor_Relq/__15min__/revisor/embalses.py`

> Centrales de embalse que se agregaron (o descartaron) desde el Revisor.
>
> La lista base de los 27 embalses vive en el codigo (``CENTRALES_EMBALSE`` del
> Revisor y de ``Actualiza_SC_CO.py``). Cuando V10 encuentra en un origen una
> central "-numero" que no esta en la lista, el Revisor pregunta (usuaria,
> 2026-10-30) si es un embalse nuevo:
>
> * si -> va a ``agregadas`` y desde ahi la toman el Revisor y el actualizador
>   de la hoja "SC y CO";
> * no -> va a ``ignoradas`` y no se vuelve a avisar.
>
> Se guarda en ``__config__/centrales_embalse_15min.json``, compartido por
> todos los usuarios: que una central sea o no embalse no depende de quien mira.
> Solo biblioteca estandar + ``__comun__/config.py`` (escritura atomica).

**Importa:** `__comun__`, `pathlib`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `RUTA` | `_cfg.carpeta_config() / 'centrales_embalse_15min.json'` |  |

### Funciones

#### `def leer(ruta=None)`

(agregadas, ignoradas), cada una una lista de nombres.

#### `def ampliar(base, ruta=None)`

Agrega en el lugar (a la misma lista) las centrales agregadas que no
esten ya. Devuelve las que agrego.

#### `def claves_ignoradas(ruta=None)`

#### `def guardar(agregar=(), ignorar=(), ruta=None)`

Anota las decisiones. Una central agregada deja de estar ignorada y al
reves. Devuelve True si se escribio.


---

## `Revisor_Relq/__15min__/revisor/entregables.py`

> Donde estan los entregables que usan los actualizadores.
>
> Se trabajan directo en ``00 Entregables``, sin maestro afuera (Italo, 2026-12-28:
> el disco T tiene poco espacio). En ``04 Planilla 9`` quedan solo las entradas
> (prorrata, Reporte_CRA) y el pagos_varios, y en ``01 Sobrecostos`` los SC_Cfrec.
>
> Siempre se usa el de ``00 Entregables``. Si en esas carpetas quedo una version mas
> nueva, el Revisor lo avisa y ofrece «Traer» (Italo, 2026-12-29).

**Depende de (del repo):** `archivos`

**Importa:** `os`, `pathlib`, `shutil`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `EXTENSIONES` | `('.xlsm', '.xlsx', '.xlsb')` |  |
| `PLANILLAS` | `['00 Entregables']` | Carpeta de cada uno, por partes desde el caso. |
| `SOBRECOSTOS` | `['00 Entregables', '01 Sobrecostos']` |  |

### Funciones

#### `def buscar(base, carpeta, patron, extensiones=EXTENSIONES)`

El archivo mas nuevo que calce en esa carpeta del caso, o None.

#### `def por_traer(ent, afuera)`

``afuera`` si es mas nuevo que el de Entregables (o si alla falta); si no,
None. Que el de Entregables sea mas nuevo es lo normal: ahi se trabaja. Las
copias de Windows ("- copia", "(2)") no cuentan.

#### `def traer(base, carpeta, origen, actual=None)`

Copia ``origen`` a la carpeta del entregable y devuelve la ruta nueva.

copy2 conserva la fecha, que es lo que se compara. Se copia a un .tmp y se
renombra: si el disco compartido corta la copia, el entregable queda como
estaba. ``actual`` se borra al final si tenia otro nombre.


---

## `Revisor_Relq/__15min__/revisor/estado.py`

> Persistencia del estado de verificaciones y del caché de valores.

**Importa:** `datetime`, `json`, `pathlib`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `ARCHIVO_ESTADO` | `'_revisor_verificaciones.json'` |  |
| `ARCHIVO_CACHE` | `'_revisor_cache_valores.json'` |  |

### Clases

#### `class Estado`

Verificaciones de un mes. Se guardan en ``__config__/AAAA/MM Mes``.

Las rutas, la escritura y la firma se reciben explícitamente.

- `def __init__(self, dir_mes, escribir_json, firma_verificador)`
- `def cargar(self, aamm)`
- `def existe(self)`
- `def guardar(self)`
- `def get(self, vid)`
- `def vigente(self, vid)` — El registro guardado, si hay alguno.
- `def firma_guardada_distinta(self, vid)` — True si hay un registro pero es de una definición anterior.
- `def set(self, vid, registro)`

#### `class CacheValores`

Guarda el valor ya leído de cada origen junto con la ruta y la fecha de
modificación del archivo. Si el archivo no cambió y se pide lo mismo, no se
vuelve a abrir. Se guarda en ``__config__/AAAA/MM Mes`` entre ejecuciones.

Las dependencias de disco las inyecta el punto de entrada.

- `def __init__(self, dir_mes, escribir_json, mtime, tamano, fmt_fecha)`
- `def cargar(self, aamm)`
- `def guardar(self)`
- `def obtener(self, clave, ruta, huella)`
- `def poner(self, clave, ruta, huella, valor, filas=None)`
- `def renombrar(self, nombres)` — {nombre viejo: nuevo}.
- `def descartar(self, claves=None)`

### Funciones

#### `def leer_estado_mes(aamm, dir_mes)`

Lee el estado de otro mes sin modificar la instancia activa.


---

## `Revisor_Relq/__15min__/revisor/lanzamiento.py`

> Traspaso y lanzamiento de los actualizadores desde el Revisor.
>
> Las dependencias de UI, rutas y configuración se inyectan desde el punto de
> entrada para que este módulo no lo importe ni forme ciclos.

**Importa:** `pathlib`, `re`

### Funciones

#### `def configurar(dependencias)`

Inyecta el espacio histórico del Revisor sin importar su ventana.

#### `def bloqueado_para_escritura(self, ruta)`

True si otro proceso tiene el archivo tomado y no se va a poder
guardar. Es la prueba DIRECTA de lo que importa: se pide permiso de
escritura y se cierra al instante, sin escribir ni un byte.

Es mejor que mirar el "~$": Excel deja ese archivo huérfano cuando se
cae o lo matan, y entonces el "~$" existe para siempre aunque el libro
esté cerrado. Esta prueba, en cambio, dice la verdad de ahora.

#### `def lock_excel(self, ruta)`

Ruta del "~$" que Excel deja al lado del libro abierto, si existe.

#### `def dueno_del_lock(self, lock)`

Nombre de quien tiene el libro abierto. Excel lo guarda dentro del
"~$": un byte con el largo y despues el nombre, a veces en ANSI y a
veces en UTF-16. El formato no esta documentado, asi que esto es al
mejor esfuerzo: si no se entiende se devuelve None y listo.

#### `def armar_traspaso(self, aamm, planilla, nid=None)`

JSON que reciben los actualizadores. Solo se escriben las rutas que
el revisor pudo resolver; el actualizador tolera que falte alguna.

nid: la fila DESDE LA QUE se apreto el boton. Hace falta cuando el mismo
script cuelga de varias filas (en el modo horario, Prorratear estaba en los
tres .mdb): sin esto el script no puede saber a cual le dieron y tiene que
adivinar.
Se manda el id del nodo y tambien la clave de su ruta, ya resuelta.

#### `def lanzar_actualizador(self, nid, indice=0)`

Caso bloqueado (recuadro «Balance del caso»): no se lanza nada. Va aca y
no en el metodo de la ventana para que ese siga siendo un envoltorio de
una linea (lo cuenta revisor/test_modulos_fase4.py).


---

## `Revisor_Relq/__15min__/revisor/lectores.py`

> Adaptadores de lectura Excel usados por los verificadores del Revisor.
>
> Este módulo no conoce la ventana ni las reglas V4…V17. Conserva los fallbacks
> openpyxl/xlwings y los diagnósticos OOXML del punto de entrada histórico.

**Importa:** `__comun__`, `pathlib`, `re`, `revisor`, `sys`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `CACHE_COLUMNAS` | `{}` |  |
| `NS_XL` | `_excel_xml.NS_XL` |  |
| `NS_REL` | `_excel_xml.NS_REL` |  |

### Funciones

#### `def col_letra(n)`

4 -> "D".  Al reves de col_letra_a_num.

#### `def col_letra_a_num(letra)`

#### `def leer_columna_excel(ruta, hoja, columna, fila_inicio, col_filtro, valores_filtro, log, excluir=None)`

Suma una columna completa desde fila_inicio hacia abajo.
Si se indica col_filtro, suma solo las filas cuyo valor de esa columna esta
en valores_filtro (comparacion sin tildes ni mayusculas). Con ``excluir``
(y valores_filtro vacio) suma todas las filas MENOS las de esos valores:
asi un valor nuevo que aparezca en la columna entra igual, no se pierde.
Devuelve (suma, n_filas, {valor_filtro: suma}) o (None, 0, {}).

#### `def buscar_marcas_rapido(ruta, hoja, fila_inicio, reglas, log, tope_detalle=30)`

Busca errores de fórmula y textos prohibidos en columnas puntuales,
escaneando el XML de la hoja por trozos en vez de cargar el libro.

reglas: [{"rangos": ["CF:CI"], "errores": True, "textos": ["REVISAR"]}, ...]
Devuelve {"conteo": {motivo: n}, "marcas": [(celda, motivo, valor)]} o None.

#### `def leer_celdas_rapido(ruta, hoja, celdas)`

Lee celdas puntuales de un .xlsx/.xlsm sin cargar el libro completo.

Un .xlsm es un ZIP con XML adentro. Se recorre el XML de la hoja en
streaming y se corta en cuanto se pasa de la ultima fila pedida, asi que
para celdas de las primeras filas (H1, EE6) casi no se lee nada, aunque el
archivo tenga miles de filas y millones de formulas.

Devuelve {celda: valor} con los valores YA CALCULADOS que Excel dejo
guardados. Si el archivo nunca fue calculado y guardado, no habra valores.
Devuelve None si no se pudo (formato distinto, hoja inexistente, etc.).

#### `def diagnosticar_celda(ruta, hoja, celda, log)`

Cuando una celda no entrega valor, explica POR QUE mirando el XML crudo:
si esta vacia, si tiene formula sin resultado guardado, si trae texto, si es
un error, o si es parte de una celda combinada.

#### `def resolver_hoja(nombres, hoja)`

Traduce lo pedido al nombre real de la hoja: acepta '#1' (por posicion) y
tolera tildes y mayusculas. Devuelve None si no calza ninguna.

#### `def es_significativo(v)`

Sirve para decidir si una celda 'cuenta' al buscar el ultimo dato de una
columna: se omiten vacios, ceros y errores de formula (#REF!, #N/D...).

#### `def leer_columnas_rapido(ruta, hoja, columnas, fila_inicio, log)`

``{COL: {fila: valor}}`` sin abrir Excel. Un ``.csv`` (el
Reporte_CRA_15min del CO, modo 15 minutos) se lee con
``__comun__/csv_columnas.py`` y la hoja no aplica; todo lo demas va al
lector OOXML de siempre, que ante un formato que no entiende devuelve None
para que el llamador caiga a xlwings.

#### `def leer_formulas_rapido(ruta, hoja, columnas, fila_inicio, log)`

Devuelve {"COL": set(filas_que_TIENEN_formula)}.

A diferencia de leer_columnas_rapido, que lee el resultado, esto detecta la
PRESENCIA del nodo <f>, o sea si la celda es una formula o un valor escrito
a mano. Sirve para saber hasta donde se arrastro una formula.

Ojo con las formulas compartidas: la primera celda trae la formula completa
(<f t="shared" ref="L5:L120" si="0">...) y las siguientes solo <f t="shared"
si="0"/> sin texto. Como aca solo importa que exista un <f>, las dos formas
cuentan igual.

#### `def armar_tabla(datos, col_clave, cols_valor, log, etiqueta='', excluir=('0',), info=None)`

Convierte {"A":{fila:val}} en {clave_normalizada: (nombre, [valores])}.
Se salta las filas sin clave, que es lo que aparece como vacios al final.

excluir: claves normalizadas que NO son empresas y hay que descartar. Por
         defecto el "0", porque ninguna empresa se llama asi y se cuela
         cuando sobran formulas arrastrando ceros.
info:    dict opcional que se rellena con {"duplicadas", "excluidas",
         "vacias"} para que quien llame decida si eso es un fallo.

#### `def configurar(dependencias)`

Inyecta VALORES, CACHE y helpers del punto de entrada sin importarlo.

#### `def obtener_valor(clave, rutas, log, usar_cache=True)`

Devuelve (valor, mensaje_error_o_None).
Si el archivo no cambio desde la ultima lectura y se pide exactamente lo
mismo, devuelve el valor guardado sin abrir el archivo.


---

## `Revisor_Relq/__15min__/revisor/nombres.py`

> «Actualizar nombres»: que los entregables terminen en el proceso del balance.
>
> Al cerrar un mes hay que cambiar a mano el pre / def / R01P / R01D del nombre de
> cada archivo (Italo, 2026-12-29). Aca se calcula y se hace el cambio: el proceso
> viejo se reemplaza en su lugar, si no hay ninguno se agrega y si ya esta bien no se
> toca. El AAMM no se toca nunca. Solo cambia el nombre: el contenido y la fecha
> quedan igual, asi que las verificaciones siguen vigentes.

**Depende de (del repo):** `archivos`, `comprimir`, `entregables`

**Importa:** `os`, `pathlib`, `re`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `_CONOCIDOS` | `tupla de 10 elementos: 'R\\d{2}[A-Z]', 'pre', 'prel', …` | Como se escribe un proceso en los nombres, ademas de los del balance. |
| `_RE_VERSION` | `re.compile('[_ -]v\\d+$', re.IGNORECASE)` | Version al final: el proceso que falta se agrega antes («_R01D_v2»). |
| `_RE_ENTREGABLE` | `re.compile('^(\\d+_\|calculo_sobrecostossscc\|cprt_)')` | A estos se les agrega el proceso si no traen ninguno. |

### Funciones

#### `def nombre_nuevo(nombre, proceso, procesos=())`

El nombre con el proceso que corresponde (el mismo si ya esta bien).

#### `def planear(base, proceso, procesos=())`

(cambios, repetidos): dos listas de (ruta, nombre_nuevo). En repetidos van
los que no se pueden cambiar porque el nombre nuevo ya lo tiene otro archivo.

#### `def renombrar(cambios)`

Hace los cambios. Devuelve (hechos, fallidos): [(ruta, nombre)] y
[(ruta, error)]. Si uno falla (abierto en Excel) sigue con los demas.


---

## `Revisor_Relq/__15min__/revisor/planilla4.py`

> V14 (modo 15 minutos): la planilla 4 contra las planillas de donde sale.
> Tambien el reparto por suministrador del pagos_varios (V12, ver ``_reparto``).
>
> La planilla 4 de 15 minutos no se parece a la horaria: no tiene la hoja
> VERIFICADORES. Trae
>
>   PAGO_EMPRESAS_<tipo>   B1 tipo; A3:D empresa, RECIBE, PAGA, neto; fila TOTAL
>   PAGO_RETIRO            una fila por retiro: A mes, E suministrador, H tipo, J pago
>   PAGO_Configuracion     bloque x (empresa, central) de SC_SSCC + CO
>   Configuracion Empresa  A central, B empresa
>
> y la arma el prorrateador (Balance_SSCC, desarrollo/prorrateo_externo). Aca se
> compara por empresa y tipo de pago: lo que RECIBE cada empresa y lo que PAGA
> cada suministrador. No conoce la ventana: recibe las rutas y devuelve datos.
>
> *(el encabezado sigue arriba de todo en el archivo)*

**Importa:** `__comun__`, `datetime`, `pathlib`, `re`, `revisor`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `PREFIJO_EMPRESAS` | `'PAGO_EMPRESA'` |  |
| `HOJA_RETIRO` | `'PAGO_RETIRO'` |  |
| `HOJA_CONFIG` | `'PAGO_Configuracion'` |  |
| `HOJA_PRORRATA` | `'PRORRATA_RETIROS'` |  |
| `HOJA_CENTRALES` | `'Configuracion Empresa'` |  |
| `RENOMBRES` | `{'C.FREC': 'SC_SSCC'}` | El mismo pago se llama C.Frec en la 9 y SC_SSCC en la 4. |
| `SUBASTAS` | `('CPF(+)', 'CPF(-)', 'CSF(+)', 'CSF(-)', 'CTF(+)', 'CTF(-)')` |  |
| `_CACHE` | `{}` |  |
| `MODOS` | `dict de 8 claves: 'reparto', 'mes', 'totales', …` |  |

### Clases

#### `class SinDatos(Exception)`

No se pudo leer lo que hace falta: la comprobacion queda SIN DATOS.


#### `class Pagos`

Montos por (tipo, empresa), con los nombres originales.

- `def __init__(self)`
- `def sumar(self, tipo, empresa, monto)`
- `def solo(self, tipos, juntar=None)` — Los de esos tipos.

### Funciones

#### `def limpiar_cache()`

#### `def clave_tipo(tipo)`

#### `def leer_empresas(ruta, log)`

(recibe, paga, totales) de las hojas PAGO_EMPRESAS_*.
totales: {tipo: (recibe, paga)} de la fila TOTAL.

#### `def leer_retiros(ruta, log)`

(paga, meses) de PAGO_RETIRO (planilla 4) o del csv de la planilla 9:
las dos tienen las mismas columnas. meses: {(mes, clave_tipo): n filas}.

#### `def leer_configuracion(ruta, log)`

{clave_empresa: monto} de PAGO_Configuracion (SC_SSCC + CO). La fila 1
trae la empresa, combinada sobre todas sus centrales.

#### `def leer_filas_central(ruta, log)`

[(fila, central, empresa)] de «Configuracion Empresa» de la planilla 4.

#### `def leer_montos_central(ruta, log)`

{(clave_tipo, central): monto} del pagos_varios.

#### `def leer_por_central(ruta, ruta_p4, log)`

(recibe, sin_dueno) del pagos_varios: cada central se pasa a su empresa
con «Configuracion Empresa» de la planilla 4. sin_dueno: {central: monto}.

#### `def ubicar_tablas(d, fila_max=20)`

Las tablas RECIBE/PAGA de una hoja, de izquierda a derecha:
[{"fila", "empresa", "recibe", "paga"}] (letras de columna).

El encabezado puede llevar la unidad («RECIBE [$]»). La empresa es la
columna con texto mas cercana a la izquierda. «Paga+Recibe» es el neto.

#### `def leer_resumen(ruta, hoja, bloques, log)`

``_leer_resumen`` una sola vez por archivo: el diagnostico lo vuelve a
pedir. Los avisos se repiten siempre en el log.

#### `def leer_cuadro1(ruta, log)`

(recibe, paga) de 01.SSCC_Recurso_Técnico: B tipo, C empresa, D y E.

#### `def se_pasa(a, b, tol, tol_rel)`

True si a y b difieren en mas que la tolerancia (pesos o relativa).

#### `def comparar(p4, otro, que, nombre, tol, tol_rel, log, mio='P4')`

Compara dos ``Pagos`` empresa por empresa y tipo por tipo, en magnitud.
Lo que esta en un solo lado cuenta como 0 en el otro. Devuelve (n_ok, difs),
con difs = [(tipo / empresa, planilla 4, otro, diferencia)].

#### `def mes_del_nombre(ruta)`

#### `def mes_anterior(aamm)`

#### `def meses_ajenos(ruta, esperado, log)`

{mes: filas} de PAGO_RETIRO que no son del mes del archivo. La ventana 0
del BESS puede traer retiros del mes anterior (v12 del prorrateador).

#### `def pares_resumen(c, ruta, otra, log)`

(RECIBE o PAGA, bloque, planilla 4, la otra), ya filtrados por tipo.

#### `def copia_para_mover(mio, suyo)`

Copia de ``mio`` para ``mover_corregido``, con los nombres de los dos.

#### `def mover_corregido(s, r, suyo, tol)`

Mueve en ``r``, de la empresa vieja a la nueva, lo del cambio ``s`` que en
la planilla 1 (``suyo``) ya cambio, por tipo. Devuelve cuanto movio, o None
si alla cambio mas de lo que se salto (y entonces no mueve nada).

#### `def descontar_saltados(mio, suyo, que, saltados, tol, log)`

La planilla 4 con los cambios de dueno que se saltaron en V14 y que ya
estan corregidos en la planilla 1. Lo que falta no se avisa: se corrige en el
cuadro 0 y lo revisa V16 (Italo, 2026-12-28).

#### `def leer_pagos_bloque(ruta, log)`

{clave_tipo: (tipo, {bloque: monto})} del pagos_varios.

El bloque es el de la prorrata: en septiembre no existen los 4 del dia que
parte a la 01:00, y el prorrateador los descuenta desde la fecha.

#### `def leer_prorrata_pegada(ruta, log)`

{bloque: {suministrador: parte}} de PRORRATA_RETIROS: B8 «Hora» y los
suministradores hasta la primera vacia (mas a la derecha hay montos).

#### `def comprobar(c, rutas, log)`

Corre una comprobacion ``planilla4`` y devuelve su resultado (sin
``tipo`` ni ``desc``, que los pone el motor).


---

## `Revisor_Relq/__15min__/revisor/registro.py`

> La bitacora de la ventana (modo 15 minutos): colores, resumen de lo que fallo
> y enlaces a la parte del log donde fallo.
>
> No importa tkinter: recibe el ``Text`` y le habla. Un renglon es un ``str``, un
> ``Ancla`` (un lugar al que se puede saltar, no se ve) o un ``Enlace`` (un texto
> en el que se hace clic).
>
> Que se pinta de rojo (Italo, 2026-12-27: pintaba tambien lo que cuadraba):
>   * lo que empieza con ">>" y el detalle de una comprobacion que fallo;
>   * NO la fila que cuadra dentro de una comprobacion que fallo, ni lo que se
>     escribe despues de un ".." (todavia no se sabe si falla).

**Importa:** `re`, `revisor`, `typing`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `C_LOG_MALO` | `'#c00000'` |  |
| `C_LOG_DUDA` | `'#b45309'` |  |
| `C_LOG_BIEN` | `'#1d6b1d'` |  |
| `C_LOG_AQUI` | `'#fff2a8'` |  |
| `_PALABRAS_MALO` | `tupla de 12 elementos: 'FALTA ', 'FALTA EL ARCHIVO', 'NO CUADRA', …` | Palabras que pintan la linea sin importar el bloque en que caiga. |
| `_PALABRAS_DUDA` | `tupla de 13 elementos: 'OJO', 'AMARILLO', 'ADVERTENCIA', …` | Ojo: aca NO van "omitidas" ni "descartadas". |
| `_RE_CUADRA` | `re.compile('dif +-?0,00(?!\\d)\|cuadran dentro\|convención de la planilla\|^\\d+ fila\\(s\\)…` | Detalle que no es el problema aunque cuelgue de una comprobacion que fallo. |
| `_RE_ROTULO` | `re.compile('^(((Hoja\|Total por\|Pago por\|Contra\|Cambios de dueño) [^:]+\|Empresas y montos\|…` | Los cuadros Recibe / Paga / Neto: el rotulo no hereda el color de lo anterior y el que lleva el color es el renglon del resultado (Italo, 2026-12-28). |
| `_RE_NETO` | `re.compile('^(Neto +=\|Cuadro 1 \\+ Cuadro 2 =)')` |  |
| `SANGRIA_TITULO` | `4` | El titulo de una comprobacion va con a lo mas esta sangria; mas adentro, un ">>" o un "OK" es una fila de su detalle. |
| `_RE_VEREDICTO` | `'^ {0,%d}(>>\|\\?\|OK)' % SANGRIA_TITULO` |  |

### Clases

#### `class Ancla(NamedTuple)`


#### `class Enlace(NamedTuple)`


### Funciones

#### `def configurar_tags_log(widget)`

Deja el widget listo para recibir lineas con color.

#### `def clasificar_linea(linea, bloque=None)`

(tag, bloque_nuevo) para una linea del log.

bloque recuerda como termino la comprobacion en curso ("malo", "duda",
"bien" o None), para que su detalle herede el color. Devolverlo permite
pintar de a una linea (log en vivo) o una lista entera (el detalle).

#### `def poner(widget, item, bloque=None)`

Agrega un renglon al final. Devuelve el bloque en que quedo.

#### `def ir_a(widget, ancla)`

Muestra la comprobacion de esa ancla y destaca su titulo. Si el ancla ya
no esta (se limpio el log), no hace nada.

#### `def que_fallo(r)`

En pocas palabras, el resultado de una comprobacion que no paso.

#### `def fallas(comprobaciones, ancla)`

[Enlace] de las comprobaciones que no pasaron, con lo que dio cada una.
``ancla(i)`` da el nombre del lugar de la comprobacion i.

#### `def resumen_final(corridas)`

Lo que va al final del log despues de verificar.

corridas: [(vid, registro o None si se cayo, aprobado_manual, ancla(i))].


---

## `Revisor_Relq/__15min__/revisor/saltados.py`

> V16 (modo 15 minutos): ¿el cuadro 0 corrige los casos que se saltaron en V14?
>
> Un caso saltado es un pago que la planilla 4 deja en la empresa «a» y deberia
> estar en la «b». Italo lo arregla al final con un reemplazo en el cuadro 0
> (Italo, 2026-12-27): la hoja 01.SSCC_Recurso_Técnico trae en A la empresa como
> viene de la planilla 1 y en C la que se paga, segun EMPRESAS!H:I.
>
> El reemplazo mueve TODO lo de la empresa, no una central. Por eso no basta con
> que «a» pase a «b»: si a «a» le queda en la planilla 1 plata que no se salto, el
> reemplazo tambien se la lleva y el caso no se da por corregido.
>
> Solo informa: no cambia el resultado de V16.

**Importa:** `__comun__`, `revisor`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `HOJA_SSCC` | `'01.SSCC_Recurso_Técnico'` |  |
| `HOJA_REEMPLAZOS` | `'EMPRESAS'` |  |

### Clases

#### `class Reemplazos`

La empresa a la que se paga cada una, segun el cuadro 0.

- `def __init__(self, cuadro0, log)`
- `def final(self, empresa)` — El nombre final de esa clave; la misma clave si no se reemplaza.
- `def juntas(self, claves)` — True si todas terminan en la misma empresa.

### Funciones

#### `def revisar(cuadro0, cuadro1, planilla4, cambios, tipos, tol, log)`

{clave del caso: {"ok", "texto"}}.

cambios: los de ``diagnostico_planilla4.cambios_saltados``. tipos: los que
V14 compara por empresa con las planillas de origen.

#### `def corregidos(reg_verificado, reg_cuadro0)`

Los casos saltados que el cuadro 0 ya revisado deja corregidos, y True si
son todos. ``reg_cuadro0`` es el de V16, o None si no esta vigente.


---

## `Revisor_Relq/__15min__/revisor/verificaciones.py`

> Motor de las comprobaciones V4…V17 del Revisor.
>
> No importa el punto de entrada para evitar ciclos. ``configurar`` recibe una vez
> las constantes y adaptadores históricos que usa el motor; la ventana solo llama
> a ``comprobar`` y conserva el orden observable de ejecución.

**Importa:** `re`, `revisor`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `_CON_TABLA` | `tupla de 9 elementos: 'planilla4', 'pago_por_empresa', 'pago_por_concepto', …` | El detalle de estas trae un renglon por tipo de pago o el conteo de filas. |
| `_DATO_BREVE` | `dict de 8 claves: 'pago_por_empresa', 'pago_por_concepto', 'tabla', …` | Lo que se dice al lado de una que cuadra, con las claves de su resultado. |
| `_RE_FILA_BIEN` | `re.compile('^ {8,}(OK\|RECIBE\|PAGA)\\b.* vs ')` | Un renglon de esa tabla que cuadra (el que no, parte con ">>"). |

### Funciones

#### `def configurar(dependencias)`

Inyecta el espacio histórico del Revisor sin importar su ventana.

#### `def claves_de(c)`

Las claves de VALORES que usa una comprobacion, sin el signo.

#### `def fmt_clp(valor)`

610565216.77 -> '610,565,217 CLP', como lo pidio Italo (2026-12-28).

#### `def resumir_seccion(texto, resultados, renglones)`

Lo que se escribe de una hoja: un renglon si todo cuadra; si no, los
``renglones`` de cada una. Los que no son texto (anclas) van siempre.

#### `def solo_lo_que_falla(lineas, tipo)`

El titulo primero y, abajo, solo lo que no cuadra o hay que mirar.

#### `def comprobar(self, c, valores, L)`

Corre una comprobacion y devuelve un dict con su resultado.


---

## `Revisor_Relq/__Horario__/Reemplazos REUC/ActualizaRemplazos.py`

> ActualizaRemplazos.py
>
> Entradas (por ahora, en la carpeta desde donde se ejecuta el script):
> "Reemplazos forzados.xlsx"                                      Copiar del ultimo mes reliquidado y confirmar
> "datos_reuc_reemplazos_*.xlsx"                                  descargar de la pag REUC
> "datos_reuc_*.xlsx"                                             descargar de la pag REUC
> "Cuadros de Pago_Balances_SEN_*_Simplificado_def.xlsb"          de PLABACOM, el más actualizado
> "1_CUADROS_PAGO_SSCC_*.xlsm"                                    del disco T, el más actualizado
>
> Archivo destino (se selecciona en la ventana):
> "0_CUADROS_RELIQUIDACIÓN SSCC_*.xlsm"  -> el del mes que estamos trabajando.
>
> El programa:
>   1. Genera el archivo de salida "Reemplazos_AAAAMMDD_SSCC.xlsx" (igual que antes).
>   2. Escribe directamente en la hoja EMPRESAS del archivo destino:
>
> *(el encabezado sigue arriba de todo en el archivo)*

**Importa:** `datetime`, `json`, `os`, `pandas`, `pathlib`, `queue`, `re`, `shutil`, `socket`, `subprocess`, `sys`, `threading`, `time`, `tkinter`, `traceback`, `unicodedata`, `xlwings`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `_RAIZ_COMUN` | `Path(__file__).resolve().parents[2]` | Implementaciones compartidas; los envoltorios conservan la interfaz historica. |
| `DIR_CONFIG` | `_cfg.carpeta_config()` | La carpeta de auxiliares vive en __config__/, junto al resto de los datos intermedios del sistema, y es compartida por todos los usuarios. |
| `NOMBRE_AUXILIARES` | `'Auxiliares REUC'` |  |
| `CARPETA_AUXILIARES` | `DIR_CONFIG / NOMBRE_AUXILIARES` |  |
| `CARPETA_AUXILIARES_LEGADO` | `Path(__file__).resolve().parents[3] / 'Revisor_Relq' / 'Reemplazos REUC' / 'Auxiliares'` | Donde estaba antes: al lado del .py. |
| `CONFIG_PATH` | `DIR_CONFIG / 'reemplazos_reuc.json'` |  |
| `TRASPASO_ORIGEN` | `_traspaso.ORIGEN` | UTILIDADES TRASPASO DESDE EL REVISOR El Revisor escribe un JSON en __config__/AAAA/MM Mes/ y pasa su ruta como argv[1]. |
| `TRASPASO_VERSION_MAX` | `_traspaso.VERSION_ACTUAL` |  |
| **— BÚSQUEDA EN DISCO COMPARTIDO (PLABACOM) —** | | |
| `RAIZ_PLABACOM_DEFAULT` | `'T:\\Facturacion\\Plabacom'` |  |
| `PATRON_BALANCES` | `'balances_sen.*simplificado.*\\.xlsb$'` | Se compara contra el nombre normalizado (minúsculas, sin tildes). |
| **— BÚSQUEDA CONJUNTA: BALANCES SEN + 1_CUADROS_PAGO_SSCC —** | | |
| `RAIZ_FACTURACION_DEFAULT` | `'T:\\Facturacion'` |  |
| `NARANJO` | `'#d97706'` |  |
| `PATRON_SSCC` | `'1_cuadros_pago_sscc.*\\.xlsm$'` |  |
| `MESES_ES` | `lista de 12 elementos: 'enero', 'febrero', 'marzo', …` |  |
| **— Verificación de coherencia nombre de archivo vs carpeta —** | | |
| `MESES_ABR` | `dict de 13 claves: 'ene', 'feb', 'mar', …` |  |
| **— DESCARGA AUTOMÁTICA DESDE REUC (playwright) —** | | |
| `URL_REUC_EMPRESAS` | `'https://reuc.coordinador.cl/maestro_usuarios/empresas/exportar_reuc?&text_search='` |  |
| `URL_REUC_REEMPLAZADAS` | `'https://reuc.coordinador.cl/maestro_usuarios/empresas/export_reemplazadas_data?&text_sea…` |  |
| `PATRONES_AUXILIARES` | `('datos_reuc*.xlsx', 'Reemplazos forzados*.xlsx')` | Lo que la carpeta de auxiliares tiene que contener; sirve para saber si en la carpeta vieja quedo algo de verdad y no solo basura suelta. |
| `SELECTORES_CORREO` | `tupla de 9 elementos: 'input[type="email"]', 'input[name*="email" i]', 'input[id*="email" i]', …` | Campos donde el acceso unificado pide el correo. |
| `RE_CORREO` | `re.compile('^[^@\\s]+@[^@\\s]+\\.[^@\\s]+$')` |  |

### Funciones

#### `def leer_config()`

#### `def guardar_config(data)`

#### `def leer_traspaso(argv)`

#### `def abrir_en_explorador(ruta, es_archivo=False)`

#### `def buscar_archivo(ruta, patron)`

Busca por glob y devuelve el más reciente (ignora temporales ~$).

#### `def extraer_fecha(texto)`

Busca una fecha tipo AAAAMMDD dentro de un string.

#### `def extraer_fecha_aamm(texto)`

Extrae fecha AAMM.

#### `def fecha_aaaammdd_a_ddmmaaaa(aaaammdd)`

'20260722' -> '22-07-2026'. Si no calza el formato, devuelve tal cual.

#### `def col_letra_a_num(letra)`

#### `def subcarpeta_que_contiene(carpeta, *fragmentos)`

Devuelve la primera subcarpeta cuyo nombre normalizado contiene TODOS
los fragmentos dados. Tolera tildes, mayúsculas y espacios de más.

#### `def meses_hacia_atras(desde=None, cantidad=36)`

Genera tuplas (año, mes) desde el mes actual hacia atrás.

#### `def archivos_que_matchean(carpeta, patron)`

#### `def archivo_en_carpeta_resultados(carpeta_version, aamm, patron_regex, log=None)`

Dentro de "<version>/Publicar/01 Resultados_AAMM_.../" busca el archivo.
Si no lo encuentra por esa ruta, hace una búsqueda recursiva de respaldo
dentro de la carpeta de la versión. Devuelve la ruta o None.

#### `def buscar_plabacom(raiz=RAIZ_PLABACOM_DEFAULT, patron_regex=PATRON_BALANCES, meses=36, log=None)`

Recorre T:\Facturacion\Plabacom\<AAAA>\<AAMM>\<02 Definitivo | 01 Preliminar>
         \Publicar\01 Resultados_AAMM_...\<archivo>

Va del mes más reciente hacia atrás. En cada mes prueba primero
"02 Definitivo" y luego "01 Preliminar". Devuelve (ruta, descripcion) o
(None, mensaje de error).

log: callback opcional para ver el detalle del recorrido.

#### `def carpeta_mes_facturacion(raiz_facturacion, y, m)`

T:\Facturacion\<AAAA>\<MM Mes>   (ej: 2026\06 Junio)
Acepta que la carpeta se llame por número, por nombre, o ambos.

#### `def buscar_sscc_en_version(carpeta_version, patron_regex=PATRON_SSCC, log=None)`

Dentro de "<version>/SSCC/" busca 1_CUADROS_PAGO_SSCC_*.xlsm.

#### `def aamm_desde_nombre(nombre)`

Intenta sacar el AAMM del nombre del archivo. Reconoce dos formatos:
  - "..._2606_..."          -> 2606
  - "..._jun26_..."         -> 2606
Devuelve None si no logra determinarlo.

#### `def sufijo_desde_nombre(nombre)`

Devuelve 'def', 'pre' o None según el sufijo del archivo.

#### `def verificar_coherencia(ruta, aamm_carpeta, version_carpeta)`

Compara el nombre del archivo contra la carpeta donde está.
Devuelve una lista de avisos (vacía si todo calza).

#### `def buscar_par_mensual(raiz_facturacion=RAIZ_FACTURACION_DEFAULT, meses=36, log=None)`

Busca los DOS archivos exigiendo que vengan del MISMO mes y del MISMO
proceso (Definitivo o Preliminar):

    Balances SEN : <raiz>\Plabacom\<AAAA>\<AAMM>\<version>\Publicar\01 Resultados_...
    SSCC         : <raiz>\<AAAA>\<MM Mes>\<version>\SSCC

Recorre del mes más reciente hacia atrás. En cada mes prueba Definitivo y
después Preliminar; solo acepta la combinación si ENCUENTRA LOS DOS.

Devuelve (dict, info) o (None, mensaje).

#### `def carpeta_auxiliares()`

Carpeta ``__config__/Auxiliares REUC``. La crea si no existe.

#### `def carpeta_datos_guardada(cfg)`

Carpeta de datos del config, corrigiendo la que apunta a la carpeta vieja.

Esto es lo unico que se migra solo: un texto en el JSON de config. Los
archivos los mueve la persona (ver ``avisar_legado``).

#### `def pendientes_en_legado()`

Archivos de auxiliares que quedaron en la carpeta vieja, al lado del .py.

#### `def avisar_legado(log=print)`

Avisa que hay auxiliares en la carpeta vieja, al lado del .py.

No se mueve nada solo: es la misma regla que el resto de ``__config__``,
donde la migracion la hace la persona. Pero callarse tampoco sirve, porque
desde afuera solo se ve que "no encuentra los archivos".

#### `def buscar_archivo_con_respaldo(carpeta_preferida, patron, log=print)`

Busca primero en carpeta_preferida (la que eligio el usuario o quedo
guardada en config). Si ahi no esta, cae de respaldo a Auxiliares REUC
-- que es donde SIEMPRE deberia estar-- y avisa por log cual de las
dos uso, para que quede claro y no parezca que "no encuentra nada".

#### `def correo_valido(texto)`

Un correo con forma de correo. No valida que exista, solo el formato.

#### `def descargar_reuc(carpeta_destino=None, log=print, timeout_login_seg=600, espera_descarga_seg=180, correo=None, al_detectar_correo=None)`

Abre un navegador para que el usuario inicie sesion en REUC y, apenas
la sesion queda confirmada, descarga los dos exports:
  - datos_reuc_*.xlsx               (exportar_reuc)
  - datos_reuc_reemplazos_*.xlsx    (export_reemplazadas_data)

Los guarda en la carpeta de auxiliares (por defecto
``__config__/Auxiliares REUC``, compartida por todos los usuarios).

Flujo:
  1. Espera a que el usuario termine el login (el acceso unificado
     rebota entre dominios; solo se acepta la URL de REUC misma).
  2. Confirma la sesion con una peticion liviana.
  3. Descarga cada export UNA sola vez, esperando con paciencia.

Correo: si viene uno recordado se escribe solo en el campo del login
(sin pisar lo que la persona haya empezado a escribir) y el cursor queda
en la clave. Si en cambio lo escribe ella, se avisa por
``al_detectar_correo(correo)`` para poder recordarlo la proxima vez.

Seguridad: no se guarda nada de la sesion. Cada ejecucion abre un
navegador nuevo y sin memoria (sin perfil, sin cookies persistidas).
La CLAVE nunca pasa por este script ni se guarda en ninguna parte: se
escribe directamente en la pagina real de REUC, dentro del navegador.
Lo unico que se recuerda es el correo.

Devuelve un dict {"reuc": Path, "reemplazos": Path}.

#### `def ultima_fila(sheet, col_letra, desde)`

Última fila con contenido en una columna (considera fórmulas).

#### `def procesar_datos(carpeta_datos, archivo_cuadros, archivo_xlsb=None, archivo_xlsm=None, log=print)`

Devuelve un dict con los DataFrames que se usan tanto para el archivo
de salida como para escribir en el archivo destino.

archivo_xlsb / archivo_xlsm: rutas explícitas (disco compartido). Si vienen
en None, se buscan en la carpeta de datos como respaldo.

#### `def carpeta_reemplazos_reuc(ruta_destino)`

Dos niveles por encima de la carpeta del "0_CUADROS_RELIQUIDACION":

    ...\SSCC\02 CASO RELIQUIDACION\00 Entregables\0_CUADROS_...xlsm
         ^-- aca se crea "Reemplazos REUC"

O sea: <carpeta del archivo>.parents[2] / "Reemplazos REUC".

#### `def respaldar_fuentes(datos, carpeta, log=print)`

Copia a "Reemplazos REUC" los archivos que se usaron para armar el
resultado, para que quede todo junto y trazable. Si ya existen, se
reemplazan.

#### `def generar_archivo_salida(datos, carpeta_salida, log=print)`

#### `def escribir_en_destino(ruta_destino, datos, log=print, dejar_abierto=True)`

Hoja EMPRESAS del archivo destino:
  B:C -> EMPRESA / RUT           (desde df_salida)
  H:I -> Reemplazada / Reemplazante  (reemplazos válidos + forzados)
Fila 1 = encabezado en ambos bloques. Se limpia el contenido antes de pegar,
manteniendo el formato de las celdas.

**— VENTANA —**

#### `def main()`


---

## `Revisor_Relq/__Horario__/actualizadores/Actualiza_Access_P9.py`

> Actualiza el Access de la planilla 9
> (Ocupar_este_para_Reliquidacion_AAMM_*.mdb)
> Reemplaza a "para ricardo.py" + archivo_de_configuracion.yaml.
>
> Actualiza DOS tablas:
>
>   Sobrecostos      (Clave Año_Mes, Tipo_sobrecosto, Central, Hora Mensual,
>                     Sobrecosto), desde cuatro bloques de las planillas 3, 5 y 6
>   Central_Empresa  (Central, Empresa), desde tres hojas de propietarios
>
> DE DONDE SALE CADA DATO  —  replicado del script original
> Sobrecostos (4 bloques de 5 columnas cada uno):
>
>  | Fuente   | Archivo | Hoja                        | Cols    | Datos desde |
>  |----------|---------|-----------------------------|---------|-------------|
>
> *(el encabezado sigue arriba de todo en el archivo)*

**Importa:** `datetime`, `json`, `os`, `pathlib`, `queue`, `re`, `socket`, `subprocess`, `sys`, `threading`, `time`, `tkinter`, `traceback`, `unicodedata`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `DIR_SCRIPT` | `Path(__file__).resolve().parent` |  |
| `_RAIZ_COMUN` | `Path(__file__).resolve().parents[2]` | Implementaciones compartidas; los envoltorios conservan la interfaz historica. |
| `_RAIZ_COMUN` | `Path(__file__).resolve().parents[2]` | Implementaciones compartidas; los envoltorios conservan la interfaz historica. |
| **— motor de Access, reutilizado —** | | |
| `_AYUDA` | `f'Los dos archivos tienen que estar en la misma carpeta y ser de la\nmisma versión. Copia…` |  |
| `_NECESITA` | `conjunto de 5 elementos: 'fuentes_externas', 'filtro_por_valores', 'borrar_todo', …` | Las cuatro hacen falta: borrar_todo para vaciar la tabla, cols_no_cero para el filtro de Central != 0, y las otras dos para pasar fuentes propias. |
| `_TIENE` | `set(getattr(_ADA, 'CAPACIDADES', ()))` |  |
| **— CONFIGURACION —** | | |
| `TABLA_SOB` | `'Sobrecostos'` |  |
| `TABLA_CE` | `'Central_Empresa'` |  |
| `IDX_CLAVE` | `0` | Indices DENTRO del bloque de 5 columnas (0-based), segun el orden de la tabla: 0 Clave Año_Mes \| 1 Tipo_sobrecosto \| 2 Central \| 3 Hora Mensual \| 4 Sobrecosto |
| `IDX_CENTRAL` | `2` |  |
| `IDX_MONTO` | `4` |  |
| `RE_AAMM` | `re.compile('[_\\s](\\d{4})[_\\s]*[Rr]\\d')` | La Clave Año_Mes viene MAL desde el origen: siempre trae 23xx aunque el mes sea otro (2405 llega como 2305). |
| `ENCABEZADOS_ESPERADOS` | `('clave', 'tipo', 'central', 'hora', 'pago')` | Encabezados que se esperan, solo para avisar si el archivo cambio. |
| `PLANILLAS` | `dict de 3 claves: 'p3', 'p5', 'p6', …` | Todo se organiza POR PLANILLA: una casilla por planilla, y al marcarla se actualizan sus bloques de Sobrecostos Y sus propietarios. |
| `ORDEN_PL` | `['p3', 'p5', 'p6']` |  |
| `CARPETA_P9` | `'04 Planilla 9'` |  |
| `CONFIG_PATH` | `_cfg.carpeta_config() / 'config.json'` | CONFIG COMPARTIDO config.json es compartido con el Revisor y el resto de los actualizadores. |
| **— TRASPASO DESDE EL REVISOR —** | | |
| `TRASPASO_ORIGEN` | `_traspaso.ORIGEN` |  |
| `TRASPASO_VERSION_MAX` | `_traspaso.VERSION_ACTUAL` |  |

### Funciones

#### `def aamm_de_nombre(ruta)`

El AAMM del nombre de un archivo: '..._2502_R01P.xlsm' -> 2502.
None si no se puede sacar.

#### `def detectar_aamm(rutas, log)`

El AAMM comun a los archivos. Si no coinciden entre si, lo dice: son
archivos de meses distintos y eso es un problema en si mismo.

#### `def leer_config()`

#### `def guardar_config(data)`

#### `def abrir_en_explorador(ruta, es_archivo=False)`

#### `def leer_traspaso(argv)`

#### `def leer_propietarios(ruta, cfg, log)`

(Central, Empresa) de una hoja de propietarios, SIN abrir Excel.

El largo lo manda la columna de la CENTRAL: se corta en su primera celda
vacia aunque la de empresa siga con datos. En CONSUMOS_PROPIOS las dos
columnas no son contiguas (B y H) y HAY centrales sin propietario, que se
conservan con la empresa en None.

#### `def revisar_encabezados(ruta, cfg, log)`

Lee la fila de encabezado del bloque y avisa si no se parece a lo
esperado. No corta el proceso: los datos se leen por POSICION, asi que un
encabezado distinto no rompe nada, pero conviene saberlo.

#### `def cargar_central_empresa(ruta_mdb, filas, solo_lectura, log)`

Vacia Central_Empresa y carga UNA fila por central.

filas: lista de (central, empresa, origen). El origen es solo para poder
decir de que planilla vino cada una cuando hay conflicto.
Devuelve (ok, n_insertadas, n_sin_dueno).

Transaccion unica: si algo falla, se revierte y la tabla queda como estaba.
Las centrales SIN propietario se cargan igual, con la empresa en NULL: son
datos validos. El Revisor comprueba despues si alguna de esas tiene plata.

#### `def columnas_tabla_de(cur, tabla)`

Nombres de columna de una tabla cualquiera del Access.

#### `def guardar_excel_dump(ruta_mdb, tabla, encabezados, filas, log)`

Guarda en un Excel lo que se cargo, al lado del .mdb.

Es el equivalente del df_ricardo_salida.xlsx del script viejo, pero con el
nombre de la tabla y del mes, y junto al Access en vez del directorio de
trabajo del momento.

#### `def ejecutar(rutas, seleccion, solo_lectura, guardar_dump, log, progreso, aamm=None)`

seleccion: lista de planillas ('p3','p5','p6'). Por cada una se cargan sus
bloques de Sobrecostos Y sus propietarios.

aamm: el mes que se escribe en la Clave Año_Mes de TODAS las filas. Si no
viene, se saca del nombre de los archivos. Nunca se usa el valor del origen,
que viene mal (siempre 23xx).

Devuelve (ok, resumen).

**— VENTANA —**

#### `def main()`


---

## `Revisor_Relq/__Horario__/actualizadores/Actualiza_Cuadro0.py`

> Actualiza Cuadro 0   (0_CUADROS_RELIQUIDACION SSCC)
> ALCANCE: deja los DATOS y las FORMULAS al dia, nada mas.
>     - pega la tabla del 1_CUADROS
>     - la tasa de O2, si se le da una
>     - reescribe las listas de empresas (K de la hoja #3, I de 01.SSCC)
>     - estira o corta las formulas de L:P, R:U, A:G y J:K
> NO llama a Cuadro de pagos, NO llama a Actualiza Rango y NO refresca la tabla
> dinamica de CPRT: eso se hace a mano en Excel despues de correr esto. La
> dinamica cuelga de una Power Query ("Consulta - TEE") que depende de un libro
> externo, y automatizarla escondia los errores en vez de resolverlos.
>
> ES EL ARCHIVO QUE SE VA A PAGO, asi que cada paso queda escrito en el log con
> lo que habia antes y lo que quedo despues.
>
> COMO ESTA ARMADO EL LIBRO  (lo que hay que entender antes de tocar nada)
>
> *(el encabezado sigue arriba de todo en el archivo)*

**Importa:** `datetime`, `json`, `os`, `pathlib`, `queue`, `re`, `socket`, `subprocess`, `sys`, `threading`, `time`, `tkinter`, `traceback`, `unicodedata`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `DIR_SCRIPT` | `Path(__file__).resolve().parent` |  |
| `_RAIZ_COMUN` | `Path(__file__).resolve().parents[2]` | Implementaciones compartidas; los envoltorios conservan la interfaz historica. |
| **— Hojas y celdas —** | | |
| `IDX_HOJA_3` | `2` |  |
| `HOJA_SSCC` | `'01.SSCC_Recurso_Técnico'` |  |
| `HOJA_ORIGEN_CUADRO1` | `'01.SSCC_Recurso_Técnico'` |  |
| `CELDA_TASA` | `'O2'` |  |
| `ORIGEN_TABLA` | `('I', 'K')` | Tabla que se pega del 1_CUADROS: I9:K de su hoja -> A5:C de la hoja #3 |
| `ORIGEN_TABLA_FILA` | `9` |  |
| `DESTINO_TABLA` | `('A', 'C')` |  |
| `DESTINO_TABLA_FILA` | `5` |  |
| `BLOQUES_TABLA` | `[('D', 'D')]` | La D de la hoja #3 es una formula que acompaña a la tabla A:C: D5 = B5 + C5 (el neto por empresa: lo que paga mas lo que recibe) O sea que su largo lo manda la TABLA PEGADA, no la lista K. |
| `FILA_K` | `5` | --- Formulas que se escriben ---------------------------------------------- IMPORTANTE: por COM las formulas se escriben en INGLES y con COMA como separador, aunque en pantalla se vean en espanol con… |
| `FORMULA_K` | `'=LET(x,UNIQUE(VSTACK(F{f}:F{tope},A{f}:A{tope})),FILTER(x,(x<>0)*(x<>"")))'` |  |
| `TOPE_K` | `1000` |  |
| `FILA_I` | `9` |  |
| `FORMULA_I` | `'=LET(x,UNIQUE(C{f}:C{tope}),FILTER(x,(x<>0)*(x<>"")))'` |  |
| `TOPE_I` | `4345` |  |
| `BLOQUES` | `lista de 3 elementos: ('#3', 5, [('L', 'P'), ('R', 'U')], 'K'), ('SSCC', 9, [('A', 'G')], 'K'), ('SSCC', 9, [('J', 'K')], 'I'), …` | --- Bloques de formulas que hay que estirar o cortar ---------------------- (hoja, primera_fila, [(col_ini, col_fin), ...], que define el largo) "K" -> tantas filas como empresas haya en K de la hoja… |
| `CONFIG_PATH` | `_cfg.carpeta_config() / 'config.json'` | CONFIG COMPARTIDO config.json es compartido con el Revisor y el resto de los actualizadores. |
| **— TRASPASO DESDE EL REVISOR —** | | |
| `TRASPASO_ORIGEN` | `_traspaso.ORIGEN` |  |
| `TRASPASO_VERSION_MAX` | `_traspaso.VERSION_ACTUAL` |  |

### Funciones

#### `def leer_config()`

#### `def guardar_config(data)`

#### `def leer_tasa_guardada(cfg, aamm)`

(valor, fecha) de la tasa guardada para ese mes, o (None, None).

Se guarda POR MES a proposito: la tasa es del periodo. Guardada suelta, el
mes siguiente arrastraria la del anterior sin que se note.

#### `def guardar_tasa(aamm, valor)`

#### `def abrir_en_explorador(ruta, es_archivo=False)`

#### `def leer_traspaso(argv)`

#### `def buscar_hoja(wb, nombre)`

Busca la hoja tolerando tildes y mayusculas.

#### `def col_num(letra)`

#### `def ultima_fila(sh, col, desde=1)`

Ultima fila con ALGO en la columna, mirando de abajo hacia arriba.
Cuenta las cadenas vacias como contenido: para el desbordamiento un "" es
tan estorbo como un numero.

#### `def recalcular(app, log, motivo)`

Recalcula UNA vez y dice cuanto tardo.

El libro se queda en calculo MANUAL de punta a punta. Con automatico, cada
AutoFill dispara un recalculo completo, y las formulas de aca son caras: L5
es =SUMIF(A:A,K5,D:D), un SUMIF de COLUMNA ENTERA repetido por cada empresa,
y J9/K9 evaluan su SUMIF dos veces (una en la condicion y otra en el
resultado). Recalcular cuatro veces a proposito, en vez de una por cada
escritura, es la diferencia entre segundos y minutos.

Se cronometra y queda en el log: si algun mes se pone lento, se ve donde.

#### `def fmt_tiempo(seg)`

#### `def paso_pegar_tabla(sh1, sh3, log)`

I9:K del cuadro 1 -> A5:C de la hoja #3. Solo valores.

#### `def paso_tasa(sh3, valor, log)`

#### `def paso_formula_desbordada(sh, celda, formula, col, fila, log, etiqueta)`

Limpia la columna y escribe la formula. Devuelve la ultima fila ocupada.

Limpiar PRIMERO es obligatorio: cualquier celda no vacia debajo hace que la
formula desbordada tire #DESBORDAMIENTO, y al reliquidar el archivo llega
con los datos del mes anterior.

#### `def paso_estirar(sh, fila_ini, bloques, hasta, log)`

Deja las formulas de esos bloques cubriendo exactamente hasta 'hasta'.

#### `def paso_validar_signos(sh, log)`

AVISO, no corta. Comprueba lo mismo que valida CuadroPago antes de armar
la matriz: en la tabla I:K, todo numero de la columna J (paga) tiene que ser
NEGATIVO y todo numero de la K (recibe) POSITIVO.

Se avisa aca porque CuadroPago ATRAPA su propio error: muestra un MsgBox y
sale con Exit Sub sin escribir la matriz. Corriendola a mano se ve el cartel,
pero conviene saber de antemano si va a fallar. Devuelve True si esta OK.

#### `def ejecutar(rutas, op, log, progreso)`

Corre la secuencia completa. Lo unico opcional es la tasa, porque puede
llegar al final del mes, y guardar.

op: {"tasa": float o None para no tocarla, "guardar": bool}
Devuelve (ok, resumen).

**— VENTANA —**

#### `def main()`


---

## `Revisor_Relq/__Horario__/actualizadores/Actualiza_Data_Access.py`

> Actualiza la tabla [Sobrecostos] de un Access .mdb consolidando la informacion
> de tres archivos Excel con macros (.xlsm).
>
> Estructura de carpetas esperada:
>
> *(el encabezado sigue arriba de todo en el archivo)*

**Importa:** `datetime`, `decimal`, `json`, `os`, `pathlib`, `queue`, `re`, `socket`, `subprocess`, `sys`, `threading`, `time`, `tkinter`, `traceback`, `unicodedata`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `FUENTES` | `dict de 3 claves: 'SSCC', 'CO', 'CCA', …` | base: de donde cuelga la "carpeta" de cada fuente. |
| `ORDEN_FUENTES` | `['SSCC', 'CO', 'CCA']` |  |
| `CAPACIDADES` | `frozenset({'fuentes_externas', 'filtro_por_valores', 'borrar_todo', 'cols_no_cero', 'forz…` | Capacidades que este modulo le ofrece a quien lo importe (Actualiza_Energia.py). |
| `TABLA_ACCESS` | `'Sobrecostos'` |  |
| `COLUMNAS_ESPERADAS` | `['Clave Año_Mes', 'Tipo_sobrecosto', 'Central', 'Hora Mensual', 'Sobrecosto']` |  |
| `_RAIZ_COMUN` | `Path(__file__).resolve().parents[2]` | Implementaciones compartidas; los envoltorios conservan la interfaz historica. |
| `CONFIG_PATH` | `_cfg.carpeta_config() / 'config.json'` | CONFIG POR PC/USUARIO config.json es compartido con el Revisor y el resto de los actualizadores. |
| `TRASPASO_ORIGEN` | `_traspaso.ORIGEN` | TRASPASO DESDE EL REVISOR El Revisor escribe un JSON en __config__/AAAA/MM Mes/ y pasa su ruta como argv[1]. |
| `TRASPASO_VERSION_MAX` | `_traspaso.VERSION_ACTUAL` |  |
| `NS_XL` | `_excel_xml.NS_XL` | Lectura rapida: el .xlsx/.xlsm como ZIP, sin abrir Excel Las planillas son pesadas y aca solo hay que LEERLAS. |
| `NS_REL` | `_excel_xml.NS_REL` |  |

### Funciones

#### `def leer_config()`

#### `def guardar_config(data)`

#### `def leer_traspaso(argv)`

**— UTILIDADES —**

#### `def abrir_en_explorador(ruta, es_archivo=False)`

#### `def buscar_carpeta(base, nombre)`

Busca una subcarpeta comparando nombres normalizados (tildes/mayusculas).

#### `def buscar_archivo(carpeta, patron_regex, extensiones=('.xlsm', '.xlsx', '.xlsb'))`

Archivo mas reciente cuyo nombre normalizado calza con el patron.

#### `def col_letra(n)`

4 -> "D".  Al reves de col_letra_a_num.

#### `def col_letra_a_num(letra)`

#### `def fmt_tiempo(seg)`

#### `def es_vacio(v)`

#### `def es_cero(v)`

**— LECTURA DE EXCEL (xlwings, solo lectura) —**

#### `def buscar_hoja(wb, nombre)`

#### `def ultima_fila(sheet, col_num, desde)`

Ultima fila con contenido en una columna, usando .formula (capta formulas).

#### `def leer_bloque(sheet, f1, c1, f2, c2)`

Devuelve siempre una lista de filas (listas).

#### `def leer_matriz_rapida(ruta, cfg, log)`

La matriz de la fuente leyendo el ZIP, sin Excel. None si no se pudo.

#### `def leer_fuente(app, ruta_xlsm, cfg, log)`

La matriz de 5 columnas de una fuente, ya filtrada.

Primero intenta el lector rapido (ZIP + XML, sin Excel). Si el archivo no es
un .xlsx/.xlsm o algo falla, cae a xlwings.

`app` puede ser una instancia de xlwings, None, o una FUNCION que la crea al
llamarla. Lo ultimo es lo que usa proceso(): asi Excel se abre solo si de
verdad hace falta, que con planillas normales no pasa nunca.

#### `def driver_access()`

El nombre del driver ODBC de Access. Lanza con un mensaje util si no hay.

El mensaje LISTA los drivers que pyodbc si ve, y dice que Python se esta
usando. Sin eso no se puede distinguir entre "no hay ningun driver ODBC"
(instalacion rota o pyodbc mal), "hay drivers pero ninguno de Access"
(falta el Access Database Engine) y "hay uno de Access pero de otra
arquitectura" (Office de 32 bits con Python de 64).

Tambien importa cuando el mismo script funciono antes en el mismo PC: casi
siempre significa que se lanzo con OTRO Python (otra instalacion, otro
entorno virtual, o pythonw vs python), y por eso se muestra el ejecutable.

#### `def conectar_access(ruta_mdb)`

#### `def columnas_tabla(cur)`

Devuelve [(nombre, tipo_python)] de la tabla, en orden.

#### `def mapear_columnas(cols_tabla, log)`

Elige las 5 columnas destino: por nombre si calzan, si no las 5 primeras.

#### `def a_numero(valor)`

Convierte a int/float lo que venga (numero, o texto con formato chileno/ingles).
Devuelve None si no se puede.

#### `def clave_a_numero(valor)`

La columna 'Clave Año_Mes' SIEMPRE se entrega como numero (AAAAMM).
Acepta 202506, '202506', '2025-06', '06/2025', ' 202.506 ' o una fecha.

#### `def coercionar(valor, tipo)`

Adapta el valor leido de Excel al tipo de la columna en Access.

#### `def coercionar_clave(valor, tipo)`

Igual que coercionar pero forzando la clave a numero, sea cual sea el tipo destino.

#### `def armar_lote(filas, destino, log)`

Convierte las filas leidas a los tipos del Access. La columna 1 (clave) va a numero.
Devuelve (lote, excluidas).

#### `def clave_tipo(t)`

Clave homogenea para comparar tipos entre el Access y los Excel.

#### `def estado_access(cur, col_tipo, col_valor, con_suma=True)`

{clave_tipo: {'n': filas, 'suma': monto o None}} agrupado por Tipo_sobrecosto.

#### `def fmt_int(n, signo=False)`

#### `def fmt_monto(v, signo=False)`

#### `def resumen_cambios(antes, despues, log, proyectado=False)`

Detalle de diferencias por tipo y total, antes vs despues (o proyectado).

#### `def proceso(ruta_mdb, archivos, seleccion, solo_lectura, log, progreso, fuentes=None, borrar_todo=False)`

archivos: {clave: ruta_xlsm}; seleccion: lista de claves a actualizar.

fuentes: diccionario de configuracion de las fuentes. Por omision el FUENTES
de este modulo (SSCC/CO/CCA); Actualiza_Energia.py y Actualiza_Access_P9.py
pasan el suyo para reusar todo este motor de Access sin duplicarlo.

borrar_todo: vaciar la tabla entera en vez de borrar solo los
Tipo_sobrecosto que vienen en los Excel. Lo usa el .mdb de la planilla 9,
que se arma COMPLETO desde sus fuentes; ahi el borrado por tipo dejaria
filas viejas si un tipo desaparece del origen. El vaciado ocurre UNA sola
vez, antes de insertar (ver ya_vaciada mas abajo).

Si se agrega un parametro nuevo aca, hay que sumarlo tambien a CAPACIDADES,
o los scripts que lo usen se caen con un TypeError en vez de decir "copia el
archivo actualizado".

**— VENTANA —**

#### `def actualizar_color_label(lbl, valor, es_archivo=False)`

#### `def main()`


---

## `Revisor_Relq/__Horario__/actualizadores/Actualiza_Energia.py`

> Actualizar Energia
> Actualiza los dos entregables de "01.a Sobrecostos de Energia" a partir del
> "02 Consolidado_Tabulado", hoja "Sobrecostos":
>
>   1) 03b ENTRADA_SOB_AAMM_*.mdb   (tabla [Sobrecostos] del Access)
>   2) Consolidado_AAMM_*.xlsm      (hoja "Sobrecostos")
>
> En los dos casos se toman SOLO las filas cuyo Tipo sobrecosto es SCMT o SCPC,
> que es justo lo que el revisor comprueba en V5 y V6.
>
> El motor de Access se reutiliza de Actualiza_Data_Access.py en vez de
> copiarlo: es el mismo destino (tabla [Sobrecostos], mismas 5 columnas, misma
> regla de "borrar solo los tipos que trae el Excel"). Los dos .py tienen que
> estar en la misma carpeta.
>
> *(el encabezado sigue arriba de todo en el archivo)*

**Importa:** `json`, `os`, `pathlib`, `queue`, `re`, `socket`, `subprocess`, `sys`, `threading`, `time`, `tkinter`, `traceback`, `unicodedata`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `DIR_SCRIPT` | `Path(__file__).resolve().parent` |  |
| `_RAIZ_COMUN` | `Path(__file__).resolve().parents[2]` | Implementaciones compartidas; los envoltorios conservan la interfaz historica. |
| `_AYUDA_COPIAR` | `f'Los dos archivos tienen que estar en la misma carpeta y ser de la misma\nversion. Copia…` | --- motor de Access, reutilizado ------------------------------------------ Este script NO duplica el motor de Access: usa el de Actualiza_Data_Access.py, que tiene que estar en la MISMA carpeta y se… |
| `_RAIZ_COMUN` | `Path(__file__).resolve().parents[2]` | Implementaciones compartidas; los envoltorios conservan la interfaz historica. |
| `_NECESITA` | `{'fuentes_externas', 'filtro_por_valores'}` |  |
| `_TIENE` | `set(getattr(_ADA, 'CAPACIDADES', ()))` |  |
| `FILA_DATOS_TABULADO` | `3` | CONFIGURACION El encabezado del "02 Consolidado_Tabulado" (hoja Sobrecostos) esta en la fila 2, asi que los datos arrancan en la 3. |
| `TIPOS` | `('SCMT', 'SCPC')` | Tipos que se traen. |
| `HOJA_ORIGEN` | `'Sobrecostos'` |  |
| `HOJA_DESTINO_CONSOLIDADO` | `'Sobrecostos'` |  |
| `FUENTES_ENERGIA` | `dict de 1 claves: 'MDB', …` | ---- 1) Access ------------------------------------------------------------- Columnas AA:AE del tabulado, que ya vienen en el mismo orden que la tabla: AA Clave Año_Mes \| AB Tipo sobrecosto \| AC Cent… |
| `BLOQUES_CONSOLIDADO` | `[('A', 'G'), ('I', 'J'), ('H', 'H')]` | ---- 2) Consolidado_AAMM --------------------------------------------------- Bloques de origen EN ESTE ORDEN -> se pegan corridos en A:J del destino. |
| `COL_FILTRO_CONSOLIDADO` | `'AB'` |  |
| `COL_DESTINO_INI` | `'A'` |  |
| `FILA_DESTINO_INI` | `2` |  |
| `N_COLS_CONSOLIDADO` | `10` |  |
| `CONFIG_PATH` | `_cfg.carpeta_config() / 'config.json'` | CONFIG COMPARTIDO (mismo config.json que el Revisor y los otros dos) config.json es compartido con el Revisor y el resto de los actualizadores. |
| **— TRASPASO DESDE EL REVISOR —** | | |
| `TRASPASO_ORIGEN` | `_traspaso.ORIGEN` |  |
| `TRASPASO_VERSION_MAX` | `_traspaso.VERSION_ACTUAL` |  |

### Funciones

#### `def leer_config()`

#### `def guardar_config(data)`

#### `def abrir_en_explorador(ruta, es_archivo=False)`

#### `def leer_traspaso(argv)`

#### `def buscar_tabulado(carpeta_reliq)`

01 Sobrecostos/<Detalles diarios>/02 Consolidado_Tabulado_AAMM_*

#### `def carpeta_energia(carpeta_reliq)`

#### `def buscar_mdb_energia(carpeta_reliq)`

#### `def buscar_consolidado_energia(carpeta_reliq)`

#### `def actualizar_consolidado(app_xw, ruta_tabulado, ruta_destino, log, progreso=None)`

Pega en el Consolidado_AAMM las filas SCMT/SCPC del tabulado.
Devuelve la cantidad de filas escritas.

#### `def ejecutar(rutas, hacer_mdb, hacer_consolidado, solo_prueba, log, progreso)`

rutas: {"tabulado","mdb","consolidado"}. Devuelve (ok, resumen:str).

**— VENTANA —**

#### `def main()`


---

## `Revisor_Relq/__Horario__/actualizadores/Actualiza_SC_CO.py`

> Actualiza la hoja "SC y CO" de la planilla 5_
> Pega los SC y los CO de los EMBALSES, con su prorrata de instruccion directa.
>
> *(el encabezado sigue arriba de todo en el archivo)*

**Importa:** `datetime`, `json`, `os`, `pathlib`, `queue`, `re`, `socket`, `subprocess`, `sys`, `threading`, `time`, `tkinter`, `traceback`, `unicodedata`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `DIR_SCRIPT` | `Path(__file__).resolve().parent` |  |
| `CENTRALES_EMBALSE` | `lista de 27 elementos: 'CANUTILLAR-1', 'CANUTILLAR-2', 'ELTORO-1', …` | Centrales de embalse OJO: esta lista esta TAMBIEN en Revisor_Reliquidacion.py. |
| **— Configuracion de origenes y destino —** | | |
| `HOJA_DESTINO` | `'SC y CO'` |  |
| `FILA_DESTINO` | `9` |  |
| `COLS_ID` | `('C', 'G')` | Bloque de identificacion (C:G) y de prorrata (I:X), y las formulas (Y:AF). |
| `COLS_PRO` | `('I', 'X')` |  |
| `BLOQUES_FORMULA` | `[('Y', 'AB'), ('AD', 'AF')]` | Bloques de formulas, EN BLOQUES y no un rango corrido: la AC queda AFUERA a proposito. |
| `COL_TIPO` | `'D'` |  |
| `COL_CLAVE` | `'C'` |  |
| `COL_CENTRAL` | `'E'` |  |
| `N_ID` | `5` |  |
| `N_PRO` | `16` |  |
| `TIPO_SC` | `'SCCF'` |  |
| `TIPO_CO` | `'CO'` |  |
| `FUENTES` | `dict de 2 claves: 'SC', 'CO', …` |  |
| `ORDEN` | `['SC', 'CO']` |  |
| `RE_UNIDAD` | `re.compile('-\\d+\\s*$')` | Una central "-numero" que no este en la lista es sospechosa: el sufijo indica unidad, y las unidades son justamente lo que tienen los embalses. |
| `CONFIG_PATH` | `_cfg.carpeta_config() / 'config.json'` | config.json es compartido con el Revisor y el resto de los actualizadores. |
| **— TRASPASO DESDE EL REVISOR —** | | |
| `TRASPASO_ORIGEN` | `_traspaso.ORIGEN` |  |
| `TRASPASO_VERSION_MAX` | `_traspaso.VERSION_ACTUAL` |  |

### Funciones

#### `def leer_config()`

#### `def guardar_config(data)`

#### `def abrir_en_explorador(ruta, es_archivo=False)`

#### `def leer_traspaso(argv)`

#### `def buscar_hoja(wb, nombre)`

#### `def col_num(letra)`

#### `def col_letra(n)`

#### `def ultima_fila(sh, col, desde=1)`

#### `def fmt_tiempo(seg)`

#### `def leer_fuente(app, ruta, cfg, log)`

Devuelve (filas_id, filas_pro, avisos).

filas_id: lista de listas de 5 valores (C:G). Si la fuente no trae la Clave
          Año_Mes, el primer valor queda en None y se completa despues.
filas_pro: lista de listas de 16 valores (I:X), alineada con filas_id.

#### `def leer_bloque_destino(sh, tipo, log)`

Lee del propio destino las filas de un tipo (SCCF o CO).

Sirve para conservar el bloque que el usuario NO eligio actualizar: como los
dos bloques van uno debajo del otro, hay que reescribirlos juntos.

#### `def ejecutar(rutas, hacer, aamm_respaldo, log, progreso)`

hacer: subconjunto de ["SC", "CO"]. Devuelve (ok, resumen).

**— VENTANA —**

#### `def main()`


---

## `Revisor_Relq/__Horario__/actualizadores/Actualiza_datos.py`

**Importa:** `json`, `os`, `pathlib`, `re`, `socket`, `subprocess`, `sys`, `time`, `tkinter`, `traceback`, `unicodedata`

### Constantes

| Nombre | Valor | |
|---|---|---|
| **— Constantes configurables —** | | |
| `INSTRUCCIONES` | `"Selecciona la carpeta '02 CASO RELIQUIDACION'.\nEl script detecta automáticamente todos …` |  |
| `_RAIZ_COMUN` | `Path(__file__).resolve().parents[2]` | Implementaciones compartidas; los envoltorios conservan la interfaz historica. |
| `CONFIG_PATH` | `_cfg.carpeta_config() / 'config.json'` | config.json es compartido con el Revisor y el resto de los actualizadores. |
| `TRASPASO_ORIGEN` | `_traspaso.ORIGEN` | ── Traspaso desde el Revisor ─────────────────────────────────────────────── El Revisor escribe un JSON en __config__/AAAA/MM Mes/ y pasa su ruta como argv[1]. |
| `TRASPASO_VERSION_MAX` | `_traspaso.VERSION_ACTUAL` |  |
| `MAPEO_SOBRECOSTOS_FD` | `lista de 6 elementos: {'hoja_origen': 'CT Diario', 'cols_origen': [('D', 'I')], 'fila_ini_origen': 12, 'fila_det_origen': 'D', 'hoja_destino': 'FD_CT', 'cols_destino': [('C', 'H')], 'fila_ini_destino': 12, 'fila_det_destino': 'C', 'cols_formulas': [('B', 'B')]}, {'hoja_origen': 'CPF Horario', 'cols_origen': [('B', 'J')], 'fila_ini_origen': 12, 'fila_det_origen': 'B', 'hoja_destino': 'FD_CPF', 'cols_destino': [('C', 'K')], 'fila_ini_destino': 12, 'fila_det_destino': 'C', 'cols_formulas': [('B', 'B'), ('L', 'P')]}, {'hoja_origen': 'CSF Horario', 'cols_origen': [('B', 'H')], 'fila_ini_origen': 12, 'fila_det_origen': 'B', 'hoja_destino': 'FD_CSF', 'cols_destino': [('C', 'I')], 'fila_ini_destino': 12, 'fila_det_destino': 'C', 'cols_formulas': [('A', 'B'), ('J', 'M')]}, …` |  |
| `MAPEO_SOBRECOSTOS_CONSOLIDADO` | `lista de 1 elementos: {'hoja_origen': 'Sobrecostos', 'cols_origen': [('A', 'G'), ('I', 'J'), ('Q', 'W')], 'fila_ini_origen': 3, 'fila_det_origen': 'A', 'hoja_destino': 'SOBRECOSTOS', 'cols_destino': [('A', 'G'), ('I', 'J'), ('K', 'Q')], 'fila_ini_destino': 7, 'fila_det_destino': 'A', 'cols_formulas': [('R', 'EB')], 'filtro_col': 'C', 'filtro_valor': 'C.Frec', 'detectar_fin_primera_vacia': True, 'ajustar_formulas': True}, …` |  |
| `MAPEO_P3_FD` | `lista de 3 elementos: {'hoja_origen': 'CPF Horario', 'cols_origen': [('B', 'J')], 'fila_ini_origen': 12, 'fila_det_origen': 'B', 'hoja_destino': 'CPF_FD', 'cols_destino': [('D', 'L')], 'fila_ini_destino': 9, 'fila_det_destino': 'D', 'cols_formulas': [('A', 'B'), ('N', 'P')]}, {'hoja_origen': 'CSF Horario', 'cols_origen': [('B', 'H')], 'fila_ini_origen': 12, 'fila_det_origen': 'B', 'hoja_destino': 'CSF_FD', 'cols_destino': [('E', 'K')], 'fila_ini_destino': 9, 'fila_det_destino': 'E', 'cols_formulas': [('A', 'D'), ('M', 'N'), ('P', 'X')]}, {'hoja_origen': 'CTF Horario', 'cols_origen': [('B', 'I')], 'fila_ini_origen': 12, 'fila_det_origen': 'B', 'hoja_destino': 'CTF_FD', 'cols_destino': [('E', 'L')], 'fila_ini_destino': 9, 'fila_det_destino': 'E', 'cols_formulas': [('A', 'D'), ('N', 'P'), ('R', 'Y')]}, …` |  |
| `MAPEO_P5_FD` | `lista de 3 elementos: {'hoja_origen': 'CPF Horario', 'cols_origen': [('B', 'J')], 'fila_ini_origen': 12, 'fila_det_origen': 'B', 'hoja_destino': 'FD_CPF', 'cols_destino': [('B', 'J')], 'fila_ini_destino': 7, 'fila_det_destino': 'B', 'cols_formulas': [('A', 'A')]}, {'hoja_origen': 'CSF Horario', 'cols_origen': [('B', 'H')], 'fila_ini_origen': 12, 'fila_det_origen': 'B', 'hoja_destino': 'FD_CSF', 'cols_destino': [('B', 'H')], 'fila_ini_destino': 7, 'fila_det_destino': 'B', 'cols_formulas': [('A', 'A')]}, {'hoja_origen': 'CTF Horario', 'cols_origen': [('B', 'I')], 'fila_ini_origen': 12, 'fila_det_origen': 'B', 'hoja_destino': 'FD_CTF', 'cols_destino': [('B', 'I')], 'fila_ini_destino': 7, 'fila_det_destino': 'B', 'cols_formulas': [('A', 'A')]}, …` |  |
| `MAPEO_P6_FD` | `lista de 1 elementos: {'hoja_origen': 'CT Diario', 'cols_origen': [('B', 'B'), ('D', 'I')], 'fila_ini_origen': 12, 'fila_det_origen': 'B', 'hoja_destino': 'FD', 'cols_destino': [('B', 'H')], 'fila_ini_destino': 7, 'fila_det_destino': 'B', 'cols_formulas': []}, …` |  |
| `PRORRATA_CONFIG` | `dict de 9 claves: 'hoja_origen', 'fila_ini_origen', 'col_hora', …` | ── Configuración Prorrata (pivot tabla→matriz) ────────────────────────────── Origen: hoja PRORRATA_HORARIA_TABULAR, fila 2 en adelante Col A: Hora Mensual \| Col B: Suministrador \| Col C: Prorrata_ho… |

### Funciones

#### `def leer_config()`

#### `def guardar_config(data)`

#### `def leer_traspaso(argv)`

**— Utilidades —**

#### `def abrir_en_explorador(ruta: str, es_archivo: bool=False)`

#### `def buscar_sscc_desempeno(carpeta_reliq: Path) -> Path | None`

FD está un nivel arriba de 02 CASO RELIQUIDACION.

#### `def buscar_consolidado(carpeta_reliq: Path) -> Path | None`

01 Sobrecostos/Detalles diarios/02 Consolidado_Tabulado_AAMM…

#### `def buscar_sobrecostos_xlsm(carpeta_reliq: Path) -> Path | None`

#### `def buscar_planilla9(carpeta_reliq: Path, prefijo: str) -> Path | None`

#### `def buscar_prorrata(carpeta_reliq: Path) -> Path | None`

04 Planilla 9/Prorrata_Retiros_AAMM…

**— Lógica xlwings —**

#### `def col_letra_a_num(letra: str) -> int`

#### `def expandir_cols(rangos: list) -> list`

#### `def ultima_fila(sheet, col_letra: str, desde: int) -> int`

Última fila con valor O fórmula en la columna, desde 'desde'.

#### `def sheet_last_row_col(sheet, col_num: int, desde: int) -> int`

Última fila con valor o fórmula en columna por número, desde 'desde'.

#### `def ultima_fila_usedrange(sheet, fila_ini: int) -> int`

Última fila usada en la hoja según UsedRange (incluye fórmulas y formatos).

#### `def fmt_tiempo(segundos)`

#### `def aplicar_mapeo(app_xw, wb_o, wb_d, mapeo: list, log_func=print, progreso_func=None)`

Aplica una lista de mapeos entre wb_o (origen) y wb_d (destino).

#### `def aplicar_prorrata(app_xw, wb_o, wb_d, cfg: dict, log_func=print, progreso_func=None)`

Transforma tabla larga (Hora,Suministrador,Valor) a matriz pivote en destino.

#### `def ejecutar_actualizacion(carpeta_reliq: Path, planilla: str, hacer_fd: bool, hacer_otro: bool, log_func=print, progreso_func=None, rutas: dict | None=None) -> tuple[bool, list]`

planilla: 'sc' | 'p3' | 'p5' | 'p6'
hacer_fd: actualizar FD
hacer_otro: para sc=Consolidado; p3/p5/p6=Prorrata (próximamente)
rutas: dict del traspaso del Revisor. Las claves que vengan se usan tal
       cual y NO se vuelve a buscar el archivo; las que falten caen al
       buscar_* de siempre.
Retorna (ok, lista_rutas_modificadas)

**— Ventana —**

#### `def main()`


---

## `Revisor_Relq/__Horario__/actualizadores/Carga_Retiros.py`

> Carga Retiros_h.parquet a SQL Server
> Version con ventana del script original. Lo que hace es lo mismo:
>     1. lee el parquet
>     2. BORRA del servidor los periodos que trae el parquet (o la tabla entera)
>     3. carga por trozos
>     4. verifica que la cuenta cuadre
>
> ESTO ESCRIBE EN UNA BASE DE DATOS Y BORRA FILAS. Por eso:
>   - antes de borrar muestra exactamente que va a borrar y pide confirmacion
>   - hay un modo SOLO MIRAR que hace los conteos y no toca nada
>   - todo queda en el log con las cuentas antes y despues
>
> SI FALLA A MITAD DE LA CARGA: el borrado ya se hizo y quedan filas a medias.
> No es grave: volver a correrlo borra ese periodo otra vez y recarga. Lo que NO
> hay que hacer es dejarlo asi, porque la tabla queda con datos incompletos.
>
> *(el encabezado sigue arriba de todo en el archivo)*

**Importa:** `datetime`, `json`, `os`, `pathlib`, `queue`, `re`, `socket`, `subprocess`, `sys`, `threading`, `time`, `tkinter`, `traceback`, `unicodedata`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `DIR_SCRIPT` | `Path(__file__).resolve().parent` |  |
| `_RAIZ_COMUN` | `Path(__file__).resolve().parents[2]` | Implementaciones compartidas; los envoltorios conservan la interfaz historica. |
| **— Configuracion —** | | |
| `NOMBRE_PARQUET` | `'Retiros_h.parquet'` |  |
| `CARPETA_PARQUET` | `'04 Planilla 9'` |  |
| `TABLA` | `'Retiros'` |  |
| `SERVER` | `'SRV-DTE'` |  |
| `DRIVER` | `'ODBC Driver 17 for SQL Server'` |  |
| `BASES` | `['02_RETIROS', '14_RETIROS_RELIQUIDACION']` | Las bases entre las que se puede elegir. |
| `CHUNK` | `50000` |  |
| `LARGO_TEXTO` | `255` | Largo de las columnas de texto SI HAY QUE CREAR la tabla. |
| `COL_PERIODO` | `'Clave Año_Mes'` | Los nombres de columna NO se escriben igual en todos lados: el parquet a veces trae "Clave Año_Mes" (con espacio y ñ) y a veces "Clave_Anio_Mes" o "Clave_anio_mes", y la tabla de SQL Server tiene el… |
| `COL_SUMINISTRADOR` | `'Suministrador'` |  |
| `COL_HORA` | `'Hora Mensual'` |  |
| `HORA_CAMBIO_POR_OMISION` | `145` | El mes del cambio de hora de primavera tiene una hora MENOS: esa hora no existe. |
| `CONFIG_PATH` | `_cfg.carpeta_config() / 'config.json'` | CONFIG COMPARTIDO config.json es compartido con el Revisor y el resto de los actualizadores. |
| **— TRASPASO DESDE EL REVISOR —** | | |
| `TRASPASO_ORIGEN` | `_traspaso.ORIGEN` |  |
| `TRASPASO_VERSION_MAX` | `_traspaso.VERSION_ACTUAL` |  |

### Funciones

#### `def resolver_columna(columnas, objetivo)`

El nombre REAL de la columna, o None. Primero exacto, despues normalizado.

#### `def leer_config()`

#### `def guardar_config(data)`

#### `def abrir_en_explorador(ruta, es_archivo=False)`

#### `def leer_traspaso(argv)`

#### `def fmt_tiempo(seg)`

#### `def fmt_n(n)`

12345 -> '12.345'  (separador de miles chileno).

#### `def buscar_parquet(carpeta_reliq)`

El Retiros_h.parquet dentro de '04 Planilla 9'.

#### `def aplicar_cambio_hora(df, col_hora, hora_cambio, log)`

Empuja una hora hacia arriba todo lo que este DESDE hora_cambio.

En el mes del cambio de primavera la hora `hora_cambio` no existe. Si el
archivo viene corrido (1..719), lo que esta guardado como 145 es en realidad
la 146, lo que esta como 146 es la 147, y asi. Sumando 1 desde ahi queda
1..144 y 146..720, con la 145 ausente, que es lo correcto.

Devuelve (df, aplicado, motivo).

COMO SE DETECTA SI YA VIENE APLICADO: mirando si la hora del cambio EXISTE
en los datos.
  - si existe  -> todavia no se aplico, hay que empujar
  - si no esta -> ya se aplico (o no hay retiros a esa hora), no se toca
Es la comprobacion correcta porque el desplazamiento es justamente lo que
deja ese hueco: no se puede aplicar dos veces sin que se note.

#### `def ejecutar(ruta_parquet, base_datos, hora_cambio, log, progreso)`

Carga el parquet en la tabla, vaciandola antes.

hora_cambio: None, o la hora mensual del cambio de horario de primavera.
Si viene, se empuja una hora todo lo que este desde ahi (ver
aplicar_cambio_hora). El parquet NO se toca.

Devuelve (ok, resumen).

**— VENTANA —**

#### `def main()`


---

## `Revisor_Relq/__Horario__/actualizadores/Prorratear.py`

> Prorratear: del Access a SQL Server
> Automatiza lo que hoy se hace a mano en SQL Server Management Studio:
>
>   1. Borrar de la base de sobrecostos las tablas:
>        Central_Empresa, Pago_Retiro_reporte_tabla, Sobrecostos, TIPOS
>   2. Importarlas del Access (el "Tasks -> Import Data"):
>        Central_Empresa_Actualizada  ->  Central_Empresa
>          (el .mdb de la planilla 9 no la tiene: ahi la tabla ya se llama
>           Central_Empresa y se copia tal cual)
>        Sobrecostos                  ->  Sobrecostos
>
> *(el encabezado sigue arriba de todo en el archivo)*

**Importa:** `datetime`, `json`, `os`, `pathlib`, `queue`, `re`, `socket`, `subprocess`, `sys`, `threading`, `time`, `tkinter`, `traceback`, `unicodedata`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `DIR_SCRIPT` | `Path(__file__).resolve().parent` |  |
| `_RAIZ_COMUN` | `Path(__file__).resolve().parents[2]` | Implementaciones compartidas; los envoltorios conservan la interfaz historica. |
| **— Configuracion —** | | |
| `SERVER` | `'SRV-DTE'` |  |
| `DRIVER_SQL` | `'ODBC Driver 17 for SQL Server'` |  |
| `ESCENARIOS` | `dict de 2 claves: 'normal', 'reliq', …` | Los dos escenarios. |
| `ORDEN_ESC` | `['normal', 'reliq']` |  |
| `TABLAS_A_BORRAR` | `['Central_Empresa', 'Pago_Retiro_reporte_tabla', 'Sobrecostos', 'TIPOS']` | Tablas que se borran antes de importar, en la base de sobrecostos. |
| `IMPORTAR` | `lista de 3 elementos: {'destino': 'Central_Empresa', 'origen': ['Central_Empresa_Actualizada', 'Central_Empresa']}, {'destino': 'Sobrecostos', 'origen': ['Sobrecostos']}, {'destino': 'TIPOS', 'origen': ['TIPOS']}, …` | Que se copia del Access. |
| `COL_CLAVE_ACCESS` | `'Clave Año_Mes'` | Columnas del periodo, para comprobar que los retiros y los sobrecostos sean del MISMO mes antes de prorratear. |
| `COL_CLAVE_RETIROS` | `'Clave_Anio_Mes'` |  |
| `TABLA_RETIROS` | `'Retiros'` |  |
| `VISTA_PAGO` | `'10_Pago_retiros'` |  |
| `TABLA_REPORTE` | `'Pago_Retiro_reporte_tabla'` |  |
| `SQL_REPORTE` | `'\nSELECT Tipo_sobrecosto, Concepto, Barra, Suministrador, Retiro, clave, Tipo,\n SUM(pag…` |  |
| `CHUNK` | `20000` |  |
| `LARGO_TEXTO` | `255` | Largo de las columnas de texto al crear las tablas. |
| `CONFIG_PATH` | `_cfg.carpeta_config() / 'config.json'` | CONFIG COMPARTIDO config.json es compartido con el Revisor y el resto de los actualizadores. |
| **— TRASPASO DESDE EL REVISOR —** | | |
| `TRASPASO_ORIGEN` | `_traspaso.ORIGEN` |  |
| `TRASPASO_VERSION_MAX` | `_traspaso.VERSION_ACTUAL` |  |

### Funciones

#### `def leer_config()`

#### `def guardar_config(data)`

#### `def abrir_en_explorador(ruta, es_archivo=False)`

#### `def leer_traspaso(argv)`

#### `def fmt_tiempo(seg)`

#### `def fmt_n(n)`

#### `def driver_access()`

#### `def tablas_access(ruta_mdb)`

Nombres de las tablas de usuario del .mdb.

#### `def elegir_origen(disponibles, candidatos)`

El primer candidato que exista, comparando sin mayusculas ni tildes.

#### `def objeto_existe(cn, nombre, text, tipos=('U',))`

True si el objeto existe en la base conectada.

OJO con el tipo: en OBJECT_ID(nombre, tipo) la 'U' es TABLA DE USUARIO y la
'V' es VISTA. Preguntando por 'U' una vista devuelve NULL aunque exista,
que es justo lo que pasaba con 10_Pago_retiros.

Se consulta sys.objects, que no obliga a elegir un tipo y ademas permite
preguntar por varios de una.

#### `def tabla_existe(cn, nombre, text)`

Solo tablas: es lo que se puede borrar con DROP TABLE.

#### `def vista_o_tabla_existe(cn, nombre, text)`

Vista o tabla. La 10_Pago_retiros es una VISTA, pero si algun dia fuera
una tabla el paso final funcionaria igual, asi que se aceptan las dos.

#### `def contar(cn, nombre, text)`

#### `def tipos_sql(df)`

(tipos, avisos) para crear la tabla en SQL Server.

Hace falta porque to_sql, sin decirle nada, crea las columnas de texto como
NVARCHAR(MAX). Y NVARCHAR(MAX) **no se puede indexar**: un join sobre esa
columna obliga al servidor a recorrer la tabla entera. El asistente
"Import Data" de Management Studio crea longitudes concretas, y por eso las
tablas que hizo el asistente andan mas rapido que las que haria to_sql a
secas.

El texto va en NVARCHAR(255), igual que lo que crea el asistente y que lo
que tienen hoy las tablas. Solo se agranda si algun dato no entra.

#### `def periodos_access(ruta_mdb, tabla, columna)`

Los Clave Año_Mes que hay en una tabla del .mdb.

#### `def periodos_retiros(base_retiros, text, create_engine)`

Los Clave_Anio_Mes que hay hoy en la tabla Retiros de esa base.

#### `def ejecutar(ruta_mdb, escenario, solo_mirar, log, progreso)`

Devuelve (ok, resumen).

**— VENTANA —**

#### `def main()`


---

## `Revisor_Relq/__Horario__/revisor/archivos.py`

> Búsqueda de carpetas y archivos con caché acotada a una relectura.
>
> Por qué existe el caché: una relectura completa hacía 68 recorridos de carpeta
> para 13 carpetas distintas — cada nodo del árbol recorría la carpeta entera de
> nuevo, y encima ``resolver_carpeta`` recorría la raíz una vez por nodo. En un
> disco local no se nota; en la T: cada recorrido es un viaje de red y ahí está el
> tiempo.
>
> Se usa ``os.scandir`` y no ``iterdir`` porque trae la fecha y el tamaño en el
> mismo recorrido: con ``Path.iterdir`` + ``.stat()`` cada archivo cuesta un viaje
> aparte.
>
> El caché está **apagado por omisión** y solo se enciende dentro de
> ``with cache_directorios():``. Fuera de ahí todo lee del disco como siempre, que
> es lo que hace falta para que ``mtime()`` no devuelva datos viejos cuando se
>
> *(el encabezado sigue arriba de todo en el archivo)*

**Importa:** `__comun__`, `datetime`, `os`, `pathlib`, `re`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `TOL_MTIME` | `2` | Segundos de tolerancia al comparar fechas de modificacion entre una copia y su maestro. |
| `RE_COPIA` | `_archivos.PATRON_COPIA` |  |
| `_DIR_CACHE` | `{'on': False, 'datos': {}, 'hits': 0, 'scans': 0}` | Apagado por omisión: fuera del context manager las fechas siempre vienen del disco. |

### Clases

#### `class cache_directorios`

Enciende el caché durante un bloque y publica ``(scans, hits)`` al salir.


### Funciones

#### `def leer_dir(carpeta)`

Obtiene el listado de una carpeta, usando el caché si está encendido.

#### `def buscar_carpeta(base, nombre)`

Busca una subcarpeta tolerando tildes, mayúsculas y espacios extra.

#### `def resolver_carpeta(base, partes)`

Resuelve partes sucesivas; cada una puede ofrecer nombres alternativos.

#### `def buscar_archivo(carpeta, patron_regex, extensiones)`

Devuelve el archivo original más reciente que coincide con el patrón.

#### `def listar_diarios(carpeta, patron_regex, extensiones)`

Devuelve ``{fecha_AAAAMMDD: Path}`` para las planillas diarias.

#### `def mtime(ruta)`

Fecha de modificación, tomada del recorrido cuando el caché está activo.

#### `def tamano(ruta)`

Tamaño, tomado del recorrido cuando el caché está activo.

#### `def fmt_fecha(ts)`

#### `def iguales_mtime(a, b)`

#### `def fmt_monto(valor)`


---

## `Revisor_Relq/__Horario__/revisor/estado.py`

> Persistencia del estado de verificaciones y del caché de valores.

**Importa:** `datetime`, `json`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `ARCHIVO_ESTADO` | `'_revisor_verificaciones.json'` |  |
| `ARCHIVO_CACHE` | `'_revisor_cache_valores.json'` |  |

### Clases

#### `class Estado`

Verificaciones de un mes. Se guardan en ``__config__/AAAA/MM Mes``.

Las rutas, la escritura y la firma se reciben explícitamente.

- `def __init__(self, dir_mes, escribir_json, firma_verificador)`
- `def cargar(self, aamm)`
- `def existe(self)`
- `def guardar(self)`
- `def get(self, vid)`
- `def vigente(self, vid)` — El registro guardado, si hay alguno.
- `def firma_guardada_distinta(self, vid)` — True si hay un registro pero es de una definición anterior.
- `def set(self, vid, registro)`

#### `class CacheValores`

Guarda el valor ya leído de cada origen junto con la ruta y la fecha de
modificación del archivo. Si el archivo no cambió y se pide lo mismo, no se
vuelve a abrir. Se guarda en ``__config__/AAAA/MM Mes`` entre ejecuciones.

Las dependencias de disco las inyecta el punto de entrada.

- `def __init__(self, dir_mes, escribir_json, mtime, tamano, fmt_fecha)`
- `def cargar(self, aamm)`
- `def guardar(self)`
- `def obtener(self, clave, ruta, huella)`
- `def poner(self, clave, ruta, huella, valor, filas=None)`
- `def descartar(self, claves=None)`

### Funciones

#### `def leer_estado_mes(aamm, dir_mes)`

Lee el estado de otro mes sin modificar la instancia activa.


---

## `Revisor_Relq/__Horario__/revisor/lanzamiento.py`

> Traspaso y lanzamiento de los actualizadores desde el Revisor.
>
> Las dependencias de UI, rutas y configuración se inyectan desde el punto de
> entrada para que este módulo no lo importe ni forme ciclos.

**Importa:** `pathlib`, `re`

### Funciones

#### `def configurar(dependencias)`

Inyecta el espacio histórico del Revisor sin importar su ventana.

#### `def bloqueado_para_escritura(self, ruta)`

True si otro proceso tiene el archivo tomado y no se va a poder
guardar. Es la prueba DIRECTA de lo que importa: se pide permiso de
escritura y se cierra al instante, sin escribir ni un byte.

Es mejor que mirar el "~$": Excel deja ese archivo huérfano cuando se
cae o lo matan, y entonces el "~$" existe para siempre aunque el libro
esté cerrado. Esta prueba, en cambio, dice la verdad de ahora.

#### `def lock_excel(self, ruta)`

Ruta del "~$" que Excel deja al lado del libro abierto, si existe.

#### `def dueno_del_lock(self, lock)`

Nombre de quien tiene el libro abierto. Excel lo guarda dentro del
"~$": un byte con el largo y despues el nombre, a veces en ANSI y a
veces en UTF-16. El formato no esta documentado, asi que esto es al
mejor esfuerzo: si no se entiende se devuelve None y listo.

#### `def armar_traspaso(self, aamm, planilla, nid=None)`

JSON que reciben los actualizadores. Solo se escriben las rutas que
el revisor pudo resolver; el actualizador tolera que falte alguna.

nid: la fila DESDE LA QUE se apreto el boton. Hace falta cuando el mismo
script cuelga de varias filas (Prorratear esta en los tres .mdb): sin
esto el script no puede saber a cual le dieron y tiene que adivinar.
Se manda el id del nodo y tambien la clave de su ruta, ya resuelta.

#### `def lanzar_actualizador(self, nid, indice=0)`


---

## `Revisor_Relq/__Horario__/revisor/lectores.py`

> Adaptadores de lectura Excel usados por los verificadores del Revisor.
>
> Este módulo no conoce la ventana ni las reglas V4…V17. Conserva los fallbacks
> openpyxl/xlwings y los diagnósticos OOXML del punto de entrada histórico.

**Importa:** `__comun__`, `pathlib`, `re`, `revisor`, `sys`

### Constantes

| Nombre | Valor | |
|---|---|---|
| `CACHE_COLUMNAS` | `{}` |  |
| `NS_XL` | `_excel_xml.NS_XL` |  |
| `NS_REL` | `_excel_xml.NS_REL` |  |

### Funciones

#### `def col_letra(n)`

4 -> "D".  Al reves de col_letra_a_num.

#### `def col_letra_a_num(letra)`

#### `def leer_columna_excel(ruta, hoja, columna, fila_inicio, col_filtro, valores_filtro, log)`

Suma una columna completa desde fila_inicio hacia abajo.
Si se indica col_filtro, suma solo las filas cuyo valor de esa columna esta
en valores_filtro (comparacion sin tildes ni mayusculas).
Devuelve (suma, n_filas, {valor_filtro: suma}) o (None, 0, {}).

#### `def buscar_marcas_rapido(ruta, hoja, fila_inicio, reglas, log, tope_detalle=30)`

Busca errores de fórmula y textos prohibidos en columnas puntuales,
escaneando el XML de la hoja por trozos en vez de cargar el libro.

reglas: [{"rangos": ["CF:CI"], "errores": True, "textos": ["REVISAR"]}, ...]
Devuelve {"conteo": {motivo: n}, "marcas": [(celda, motivo, valor)]} o None.

#### `def leer_celdas_rapido(ruta, hoja, celdas)`

Lee celdas puntuales de un .xlsx/.xlsm sin cargar el libro completo.

Un .xlsm es un ZIP con XML adentro. Se recorre el XML de la hoja en
streaming y se corta en cuanto se pasa de la ultima fila pedida, asi que
para celdas de las primeras filas (H1, EE6) casi no se lee nada, aunque el
archivo tenga miles de filas y millones de formulas.

Devuelve {celda: valor} con los valores YA CALCULADOS que Excel dejo
guardados. Si el archivo nunca fue calculado y guardado, no habra valores.
Devuelve None si no se pudo (formato distinto, hoja inexistente, etc.).

#### `def diagnosticar_celda(ruta, hoja, celda, log)`

Cuando una celda no entrega valor, explica POR QUE mirando el XML crudo:
si esta vacia, si tiene formula sin resultado guardado, si trae texto, si es
un error, o si es parte de una celda combinada.

#### `def resolver_hoja(nombres, hoja)`

Traduce lo pedido al nombre real de la hoja: acepta '#1' (por posicion) y
tolera tildes y mayusculas. Devuelve None si no calza ninguna.

#### `def es_significativo(v)`

Sirve para decidir si una celda 'cuenta' al buscar el ultimo dato de una
columna: se omiten vacios, ceros y errores de formula (#REF!, #N/D...).

#### `def leer_formulas_rapido(ruta, hoja, columnas, fila_inicio, log)`

Devuelve {"COL": set(filas_que_TIENEN_formula)}.

A diferencia de leer_columnas_rapido, que lee el resultado, esto detecta la
PRESENCIA del nodo <f>, o sea si la celda es una formula o un valor escrito
a mano. Sirve para saber hasta donde se arrastro una formula.

Ojo con las formulas compartidas: la primera celda trae la formula completa
(<f t="shared" ref="L5:L120" si="0">...) y las siguientes solo <f t="shared"
si="0"/> sin texto. Como aca solo importa que exista un <f>, las dos formas
cuentan igual.

#### `def armar_tabla(datos, col_clave, cols_valor, log, etiqueta='', excluir=('0',), info=None)`

Convierte {"A":{fila:val}} en {clave_normalizada: (nombre, [valores])}.
Se salta las filas sin clave, que es lo que aparece como vacios al final.

excluir: claves normalizadas que NO son empresas y hay que descartar. Por
         defecto el "0", porque ninguna empresa se llama asi y se cuela
         cuando sobran formulas arrastrando ceros.
info:    dict opcional que se rellena con {"duplicadas", "excluidas",
         "vacias"} para que quien llame decida si eso es un fallo.

#### `def configurar(dependencias)`

Inyecta VALORES, CACHE y helpers del punto de entrada sin importarlo.

#### `def conexion_mdb(ruta)`

#### `def listar_tablas_mdb(ruta, log)`

#### `def obtener_tablas_columnas(ruta)`

{tabla: [columnas]} de una base Access. {} si no se pudo abrir.

#### `def desglose_por_tipo(ruta, tabla, columna, columna_tipo, where, log)`

Escribe en el log la suma agrupada por tipo. Solo informativo.

#### `def leer_valor_mdb(ruta, tabla, columna, where, log)`

#### `def obtener_valor(clave, rutas, log, usar_cache=True)`

Devuelve (valor, mensaje_error_o_None).
Si el archivo no cambio desde la ultima lectura y se pide exactamente lo
mismo, devuelve el valor guardado sin abrir el archivo.


---

## `Revisor_Relq/__Horario__/revisor/verificaciones.py`

> Motor de las comprobaciones V4…V17 del Revisor.
>
> No importa el punto de entrada para evitar ciclos. ``configurar`` recibe una vez
> las constantes y adaptadores históricos que usa el motor; la ventana solo llama
> a ``comprobar`` y conserva el orden observable de ejecución.

### Funciones

#### `def configurar(dependencias)`

Inyecta el espacio histórico del Revisor sin importar su ventana.

#### `def comprobar(self, c, valores, L)`

Corre una comprobacion y devuelve un dict con su resultado.


---

## Constantes definidas en más de un archivo

Cada una es un punto donde un cambio hay que hacerlo en varios lados a la vez. Candidatas a mudarse a `__comun__/`.

| Constante | Archivos |
|---|---|
| `APP_TITULO` | `Revisor_Relq/Herramientas/Comparador_Etapas.py`, `Revisor_Relq/Herramientas/Comparador_Tabulado.py` |
| `BASE` | `Revisor_Relq/Herramientas/Comparador_Etapas.py`, `Revisor_Relq/Herramientas/Comparador_Tabulado.py` |
| `BLOQUES_POR_DIA` | `Revisor_Relq/__15min__/actualizadores/Actualiza_Pagos_Varios.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_SC_CO.py` |
| `BLOQUES_POR_HORA` | `Revisor_Relq/__15min__/actualizadores/Actualiza_Pagos_Varios.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_datos.py` |
| `CARPETA` | `Revisor_Relq/__comun__/config.py`, `Revisor_Relq/__comun__/salidas.py` |
| `CARPETA_ANTERIOR` | `Revisor_Relq/__comun__/config.py`, `Revisor_Relq/__comun__/salidas.py` |
| `CENTRALES_EMBALSE` | `Revisor_Relq/Revisor_Reliquidacion.py`, `Revisor_Relq/Revisor_Reliquidacion_15min.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_SC_CO.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_SC_CO.py` |
| `CHUNK` | `Revisor_Relq/__Horario__/actualizadores/Carga_Retiros.py`, `Revisor_Relq/__Horario__/actualizadores/Prorratear.py` |
| `CLAVE_JSON_PROPIA` | `Revisor_Relq/Herramientas/Comparador_Etapas.py`, `Revisor_Relq/Herramientas/Comparador_Tabulado.py` |
| `COLORES` | `Revisor_Relq/Herramientas/Comparador_Etapas.py`, `Revisor_Relq/Herramientas/Comparador_Tabulado.py` |
| `COLUMNAS_VISTA` | `Revisor_Relq/Herramientas/Comparador_Etapas.py`, `Revisor_Relq/Herramientas/Comparador_Tabulado.py` |
| `COL_HORA` | `Revisor_Relq/Herramientas/Comparador_Etapas.py`, `Revisor_Relq/__Horario__/actualizadores/Carga_Retiros.py` |
| `CONFIG_PATH` | `Revisor_Relq/Herramientas/Comparador_Etapas.py`, `Revisor_Relq/Herramientas/Comparador_Tabulado.py`, `Revisor_Relq/Herramientas/Consolidado_tabulado.py`, `Revisor_Relq/Herramientas/Exporta_Retiros.py`, `Revisor_Relq/Herramientas/Paga-Recibe_planilla01.py`, `Revisor_Relq/Revisor_Reliquidacion.py`, `Revisor_Relq/Revisor_Reliquidacion_15min.py`, `Revisor_Relq/__15min__/Reemplazos REUC/ActualizaRemplazos.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_Cuadro0.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_Cuadro1.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_Pagos_Varios.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_SC_CO.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_datos.py`, `Revisor_Relq/__15min__/actualizadores/Reorganiza_SC_Cfrec.py`, `Revisor_Relq/__Horario__/Reemplazos REUC/ActualizaRemplazos.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_Access_P9.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_Cuadro0.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_Data_Access.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_Energia.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_SC_CO.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_datos.py`, `Revisor_Relq/__Horario__/actualizadores/Carga_Retiros.py`, `Revisor_Relq/__Horario__/actualizadores/Prorratear.py` |
| `CONFIG_RAIZ` | `Revisor_Relq/Herramientas/Comparador_Etapas.py`, `Revisor_Relq/Herramientas/Comparador_Tabulado.py` |
| `DIR_CONFIG` | `Revisor_Relq/Revisor_Reliquidacion.py`, `Revisor_Relq/Revisor_Reliquidacion_15min.py`, `Revisor_Relq/__15min__/Reemplazos REUC/ActualizaRemplazos.py`, `Revisor_Relq/__Horario__/Reemplazos REUC/ActualizaRemplazos.py` |
| `DIR_REVISOR` | `Revisor_Relq/Herramientas/Comparador_Etapas.py`, `Revisor_Relq/Herramientas/Comparador_Tabulado.py`, `Revisor_Relq/Herramientas/Consolidado_tabulado.py`, `Revisor_Relq/Herramientas/Exporta_Retiros.py`, `Revisor_Relq/Herramientas/Paga-Recibe_planilla01.py` |
| `DIR_SCRIPT` | `Revisor_Relq/Revisor_Reliquidacion.py`, `Revisor_Relq/Revisor_Reliquidacion_15min.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_Cuadro0.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_Cuadro1.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_Pagos_Varios.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_SC_CO.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_Sobrecostos.py`, `Revisor_Relq/__15min__/actualizadores/Reorganiza_SC_Cfrec.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_Access_P9.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_Cuadro0.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_Energia.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_SC_CO.py`, `Revisor_Relq/__Horario__/actualizadores/Carga_Retiros.py`, `Revisor_Relq/__Horario__/actualizadores/Prorratear.py` |
| `EPS_CERO` | `Revisor_Relq/__15min__/actualizadores/Actualiza_Cuadro1.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_Pagos_Varios.py` |
| `ETAPAS` | `Revisor_Relq/Herramientas/Comparador_Etapas.py`, `Revisor_Relq/Herramientas/Comparador_Tabulado.py`, `Revisor_Relq/__15min__/revisor/comprimir.py` |
| `ETIQUETA` | `Revisor_Relq/Herramientas/Comparador_Etapas.py`, `Revisor_Relq/Herramientas/Comparador_Tabulado.py` |
| `ETIQUETA_SLOT` | `Revisor_Relq/Herramientas/Comparador_Etapas.py`, `Revisor_Relq/Herramientas/Comparador_Tabulado.py` |
| `FALTAN` | `Revisor_Relq/Herramientas/Comparador_Etapas.py`, `Revisor_Relq/Herramientas/Comparador_Tabulado.py` |
| `FILA_DESTINO` | `Revisor_Relq/__15min__/actualizadores/Actualiza_Cuadro1.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_SC_CO.py` |
| `FUENTES` | `Revisor_Relq/__15min__/actualizadores/Actualiza_Pagos_Varios.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_SC_CO.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_Data_Access.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_SC_CO.py` |
| `HOJAS_PROPIAS_FIJAS` | `Revisor_Relq/Herramientas/Comparador_Etapas.py`, `Revisor_Relq/Herramientas/Comparador_Tabulado.py` |
| `HOJA_DESTINO` | `Revisor_Relq/__15min__/actualizadores/Actualiza_Cuadro1.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_SC_CO.py` |
| `HOJA_SSCC` | `Revisor_Relq/__15min__/actualizadores/Actualiza_Cuadro0.py`, `Revisor_Relq/__15min__/revisor/saltados.py` |
| `INSTRUCCIONES` | `Revisor_Relq/Herramientas/Consolidado_tabulado.py`, `Revisor_Relq/Herramientas/Paga-Recibe_planilla01.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_datos.py` |
| `LARGO_TEXTO` | `Revisor_Relq/__Horario__/actualizadores/Carga_Retiros.py`, `Revisor_Relq/__Horario__/actualizadores/Prorratear.py` |
| `LIMITE_FILAS_HOJA` | `Revisor_Relq/Herramientas/Comparador_Etapas.py`, `Revisor_Relq/Herramientas/Comparador_Tabulado.py` |
| `MESES` | `Revisor_Relq/__comun__/balance.py`, `Revisor_Relq/__comun__/salidas.py` |
| `NOMBRE_JSON_MES` | `Revisor_Relq/Herramientas/Comparador_Etapas.py`, `Revisor_Relq/Herramientas/Comparador_Tabulado.py` |
| `NS_REL` | `Revisor_Relq/__comun__/excel_xml.py`, `Revisor_Relq/__15min__/revisor/lectores.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_Data_Access.py`, `Revisor_Relq/__Horario__/revisor/lectores.py` |
| `NS_XL` | `Revisor_Relq/__comun__/excel_xml.py`, `Revisor_Relq/__15min__/revisor/lectores.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_Data_Access.py`, `Revisor_Relq/__Horario__/revisor/lectores.py` |
| `PAT_COPIA` | `Revisor_Relq/Herramientas/Comparador_Etapas.py`, `Revisor_Relq/Herramientas/Comparador_Tabulado.py` |
| `PAT_SOB` | `Revisor_Relq/Herramientas/Comparador_Etapas.py`, `Revisor_Relq/Herramientas/Comparador_Tabulado.py` |
| `PAT_SSCC` | `Revisor_Relq/Herramientas/Comparador_Etapas.py`, `Revisor_Relq/Herramientas/Comparador_Tabulado.py` |
| `PLANILLAS` | `Revisor_Relq/__15min__/actualizadores/Actualiza_Pagos_Varios.py`, `Revisor_Relq/__15min__/revisor/entregables.py` |
| `REQUISITOS` | `Revisor_Relq/Herramientas/Comparador_Etapas.py`, `Revisor_Relq/Herramientas/Comparador_Tabulado.py` |
| `SALIDAS` | `Revisor_Relq/Herramientas/Comparador_Etapas.py`, `Revisor_Relq/Herramientas/Comparador_Tabulado.py` |
| `SECCION_CONFIG` | `Revisor_Relq/Revisor_Reliquidacion_15min.py`, `Revisor_Relq/__15min__/Reemplazos REUC/ActualizaRemplazos.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_Cuadro0.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_Cuadro1.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_Pagos_Varios.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_SC_CO.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_datos.py`, `Revisor_Relq/__15min__/actualizadores/Reorganiza_SC_Cfrec.py` |
| `SERVER` | `Revisor_Relq/__Horario__/actualizadores/Carga_Retiros.py`, `Revisor_Relq/__Horario__/actualizadores/Prorratear.py` |
| `SLOTS` | `Revisor_Relq/Herramientas/Comparador_Etapas.py`, `Revisor_Relq/Herramientas/Comparador_Tabulado.py` |
| `TRAMOS_DEF` | `Revisor_Relq/Herramientas/Comparador_Etapas.py`, `Revisor_Relq/Herramientas/Comparador_Tabulado.py` |
| `TRASPASO_ORIGEN` | `Revisor_Relq/__15min__/Reemplazos REUC/ActualizaRemplazos.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_Cuadro0.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_Cuadro1.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_Pagos_Varios.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_SC_CO.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_datos.py`, `Revisor_Relq/__Horario__/Reemplazos REUC/ActualizaRemplazos.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_Access_P9.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_Cuadro0.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_Data_Access.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_Energia.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_SC_CO.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_datos.py`, `Revisor_Relq/__Horario__/actualizadores/Carga_Retiros.py`, `Revisor_Relq/__Horario__/actualizadores/Prorratear.py` |
| `TRASPASO_VERSION_MAX` | `Revisor_Relq/__15min__/Reemplazos REUC/ActualizaRemplazos.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_Cuadro0.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_Cuadro1.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_Pagos_Varios.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_SC_CO.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_datos.py`, `Revisor_Relq/__Horario__/Reemplazos REUC/ActualizaRemplazos.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_Access_P9.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_Cuadro0.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_Data_Access.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_Energia.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_SC_CO.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_datos.py`, `Revisor_Relq/__Horario__/actualizadores/Carga_Retiros.py`, `Revisor_Relq/__Horario__/actualizadores/Prorratear.py` |
| `_CACHE_DIR` | `Revisor_Relq/Herramientas/Comparador_Etapas.py`, `Revisor_Relq/Herramientas/Comparador_Tabulado.py` |
| `_CACHE_DIRECTORIOS` | `Revisor_Relq/Herramientas/Comparador_Etapas.py`, `Revisor_Relq/Herramientas/Comparador_Tabulado.py` |
| `_NECESITA` | `Revisor_Relq/__Horario__/actualizadores/Actualiza_Access_P9.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_Energia.py` |
| `_RAIZ_COMUN` | `Revisor_Relq/__15min__/Reemplazos REUC/ActualizaRemplazos.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_Cuadro0.py`, `Revisor_Relq/__15min__/actualizadores/Actualiza_datos.py`, `Revisor_Relq/__Horario__/Reemplazos REUC/ActualizaRemplazos.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_Access_P9.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_Access_P9.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_Cuadro0.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_Data_Access.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_Energia.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_Energia.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_datos.py`, `Revisor_Relq/__Horario__/actualizadores/Carga_Retiros.py`, `Revisor_Relq/__Horario__/actualizadores/Prorratear.py` |
| `_TIENE` | `Revisor_Relq/__Horario__/actualizadores/Actualiza_Access_P9.py`, `Revisor_Relq/__Horario__/actualizadores/Actualiza_Energia.py` |
