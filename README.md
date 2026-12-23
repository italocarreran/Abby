# Reliquidación SSCC — repositorio de códigos

Scripts en Python del proceso de reliquidación: el revisor, los actualizadores, el
prorrateador y los cargadores de datos.

## Para descargar y usar

**`Revisor_Relq/` es la carpeta de los programas, con todo adentro.** Descargás el
repositorio (`Code` → `Download ZIP`), lo descomprimís y entrás ahí.
`00_Salidas/` contiene solamente Excel/resultados, `__config__/` concentra todos
los JSON, estados y datos intermedios, `__comun__/` el código compartido y
`Herramientas/` los comparadores, el actualizador y otras utilidades.

Lo que no se sube y aparece solo al usarlo: `00_Salidas/` y `__config__/`.
Ambas usan la estructura `AAAA/MM Mes` cuando corresponde. La segunda guarda
`config.json`, `reemplazos_reuc.json`, `Auxiliares REUC/`, los estados, rutas,
parquet y vistas.

### Traer los cambios sin volver a bajar el ZIP

```
python Revisor_Relq/Herramientas/Actualizar_desde_GitHub.py
```

Se elige la rama (`main` por defecto) y se aprieta *Revisar*. Lo que cambió
aparece como un árbol de carpetas con casillas, todo marcado: la flecha abre la
carpeta y marcar una carpeta marca lo que cambió adentro. *Actualizar lo
marcado* copia solo eso, encima de lo que hay (sin respaldo: lo anterior queda
en GitHub).

- **Trae:** `Revisor_Relq/`.
- **No trae:** notas (`.md`), `docs/`, `scripts/`, pruebas (`test_*.py`),
  `.vscode/` ni lo suelto en la raíz.
- **Nunca toca** `__config__/` ni `00_Salidas/`, y nunca borra nada: si un
  archivo se movió, el viejo queda.

**Si actualizás desde antes del 2026-12-23**, con todos los programas cerrados:

1. Mover las carpetas `__config__/` y `00_Salidas/` enteras adentro de
   `Revisor_Relq/`. Mientras no se muevan, los programas siguen usando las de
   afuera.
2. Borrar `Herramientas/`, `Comparadores/`, `Revisor_Relq_15min/` y `__comun__/`
   de la raíz (el actualizador se abre ahora desde `Revisor_Relq/Herramientas/`) y,
   dentro de `Revisor_Relq/`, las carpetas sueltas `actualizadores/`,
   `revisor/`, `Reemplazos REUC/`, `Horario/` y `15min/` (ahora es todo
   `__Horario__/` y `__15min__/`). Si alguna `Reemplazos REUC/` tiene `Auxiliares/` con archivos, pasarlos antes a
   `__config__/Auxiliares REUC/`.

## Si sos un asistente y entrás — Claude, ChatGPT, el que sea

**Leé `REGLAS.md` primero, entero, siempre — antes que cualquier otra cosa de
esta tabla.** Es obligatorio: dos asistentes distintos pueden estar editando
este repositorio, y esas reglas son lo único que evita que uno pise el
trabajo del otro sin enterarse.

Después, `AGENTS.md` entero — es corto y trae la regla de expansión, las
convenciones del código y las trampas conocidas. Después:

| Querés… | Leé |
|---|---|
| saber qué se hizo en sesiones anteriores y qué quedó pendiente | `BITACORA.md` |
| entender el sistema | `MAPA.md` — un bloque por script, dos páginas |
| conectar código nuevo con el existente | `INTERFACES.md` — firmas sin cuerpos |
| saber en qué hoja/celda/columna vive un dato | `docs/ESTRUCTURA_CASO_RELIQUIDACION.md` (buscá la sección, no lo leas entero) |
| modificar un script | ahí sí, abrí ese `.py` completo — **y solo ese** |
| configurar Codex para que vea lo que sube Claude | `docs/FLUJO_CLAUDE_CODEX.md` |

## Estructura

```
REGLAS.md                       obligatorio — leer primero, siempre
BITACORA.md                     registro de sesiones, qué quedó pendiente
AGENTS.md                       cómo se trabaja acá (documento vivo)
MAPA.md                         qué hace cada script y de qué depende
INTERFACES.md                   generado — firmas, constantes y dependencias
generar_interfaces.py           el generador de INTERFACES.md
docs/                           referencia de dominio y flujo de trabajo
scripts/                        sincronizar.sh, verificar.sh, codex_setup.sh
Revisor_Relq/                   ← CARPETA DEL REVISOR (se entra acá)
├── Revisor_Reliquidacion.py         el que se abre para un mes horario
├── Revisor_Reliquidacion_15min.py   el que se abre para un mes de 15 minutos
├── __Horario__/                     lo que ocupa el horario
│   ├── actualizadores/              los 8 que se lanzan por botón
│   ├── Reemplazos REUC/             el noveno (ActualizaRemplazos.py)
│   └── revisor/                     componentes internos (no se ejecutan)
├── __15min__/                       lo que ocupa el de 15 minutos
│   ├── actualizadores/
│   ├── Reemplazos REUC/
│   └── revisor/
├── Herramientas/
│   ├── Actualizar_desde_GitHub.py   trae los cambios de GitHub a esta carpeta
│   ├── Comparador_Etapas.py         comparadores anuales
│   ├── Comparador_Tabulado.py
│   ├── Consolidado_tabulado.py      compara dos versiones de un mes (Excel y HTML)
│   ├── Exporta_Retiros.py           filtra Retiros_h.parquet y lo pasa a Excel
│   └── Paga-Recibe_planilla01.py    compara dos cuadros de pago
├── __comun__/                       código común (también lo usan los comparadores)
├── __config__/                      configuración/estado/caché local (ignorada por Git)
└── 00_Salidas/                      resultados, por AAAA/MM Mes (ignorada por Git)
```

**Horario o 15 minutos:** cada mes es de un solo modo. Para un mes horario se
abre `Revisor_Relq/Revisor_Reliquidacion.py`; para uno de 15 minutos,
`Revisor_Relq/Revisor_Reliquidacion_15min.py`. Las dos comparten
`__comun__/`, `__config__/` y `00_Salidas/`; la de 15 minutos guarda sus ajustes
dentro de `"modo_15min"` en `config.json`, así que no se pisan.

Dos cosas que **no son un descuido** y no conviene reordenar a mano:

- `Reemplazos REUC`, con espacio y mayúsculas: el Revisor lo busca así, literal.
- `__config__/config.json` es **compartido** entre el Revisor, los 8
  actualizadores y los comparadores. Ningún JSON se guarda fuera de `__config__/`.

`__config__/` se crea automáticamente al primer guardado y está ignorada por Git,
por lo que no viene en el ZIP. Su estructura refleja la de las salidas: los JSON
mensuales están en `AAAA/MM Mes/`, y cada comparador guarda estado, rutas, parquet
y vistas en `AAAA/_comparador*`. Los Excel finales siguen en `00_Salidas/`.

### Si VS Code subraya `from __comun__ import ...`

Está resuelto y **no hay que tocar el código**. Cada carpeta trae un
`.vscode/settings.json` con `python.analysis.extraPaths`, que es lo único que
hace falta: los scripts agregan `__comun__/` al `sys.path` al arrancar, pero
Pylance no ejecuta nada, solo mira esas rutas. Si el subrayado aparece igual,
es una de estas tres:

1. `__comun__/` no está todavía adentro de `Revisor_Relq/` — bajá el
   repositorio de nuevo, esa carpeta es código y viaja con los programas.
2. Abriste una carpeta que no trae el `.vscode/` (por ejemplo una subcarpeta
   suelta). Abrí la carpeta de trabajo, `Revisor_Relq/` o `Revisor_Relq/Herramientas/`.
3. VS Code quedó con el análisis viejo: `Ctrl+Shift+P` →
   *Developer: Reload Window*.

## Después de tocar cualquier `.py`

```
python generar_interfaces.py          # regenera INTERFACES.md
python Revisor_Relq/__comun__/test_config.py   # pruebas del módulo común
```

Solo biblioteca estándar, Python 3.9 o superior. Subí el `INTERFACES.md` resultante
junto con el `.py`.
