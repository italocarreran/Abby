# BITÁCORA — registro de sesiones

> Se agrega, nunca se edita ni se borra una entrada vieja — ni siquiera la
> propia (ver `REGLAS.md`). Entradas más nuevas arriba. Esto es lo que un
> `git log` no cuenta: qué quedó pendiente, qué se probó y qué no, qué se
> decidió y por qué.
>
> La única excepción es la sección **"Pendientes abiertos"**, de acá abajo:
> esa sí se edita — se tacha o se saca el ítem cuando se resuelve, porque es
> un estado actual, no un historial. Quien resuelve un pendiente edita esta
> lista **y** agrega la entrada correspondiente en la bitácora.
>
> Formato de cada entrada: fecha · quién · qué se hizo · qué queda
> pendiente. El hash entre paréntesis ubica el commit exacto en `git log`.

---

## Pendientes abiertos ahora mismo

- [ ] **RESUMEN de la planilla 1, columnas E y F** (2026-12-27). Falta verlo en
      el Excel de Italo: que en E y F de las filas 10 a 28 no hubiera otra cosa.
- [ ] **V14 (planilla 4) — de qué archivo sale el RECIBE de SC_SSCC y CO**
      (2026-12-26). Hoy se compara solo con `PAGO_Configuracion`, que es de la
      misma 4. Con las 3, 5, 6, 9 y 11 reales ya se probó: se leen bien.
- [ ] **Planilla 4 de 2606 R01D con `Clave_Anio_Mes` 2611** (2026-12-26). Las
      454.001 filas de `PAGO_RETIRO`. Italo tiene que revisar con qué retiros
      corrió el prorrateo.
- [ ] **Verificador nuevo de Cálculo_SobrecostosSSCC (15 min)** (2026-10-30).
      Se sacó V8 porque no aplicaba. La usuaria va a dar cómo verificar esa
      planilla.
- [ ] **Versión 15 minutos — definir qué reemplaza lo quitado** (2026-10-22).
      En `Revisor_Relq_15min/` se sacaron detalles diarios, CCA, 02
      Consolidado_Tabulado y los Access. La usuaria va de a poco, actualizador
      por actualizador; no adelantarse. Falta saber: (a) de dónde sale la hoja
      `SOBRECOSTOS` de `Cálculo_SobrecostosSSCC` (antes "Traer Consolidado")
      (resuelto 2026-10-29: del csv para Coyailen, A7:R);
      (b) qué arma `Pago_Retiro_reporte_tabla` sin `Prorratear.py`, y si
      `Carga_Retiros.py` sigue haciendo falta (resuelto 2026-10-23: no, se
      sacó); (c) `Consolidado_AAMM` y `Pago_Sobrecostos`: resuelto
      2026-10-23, la carpeta 01.a ya no se usa; (d) contra qué se cuadra la planilla 4
      (resuelto 2026-12-26: V14 nueva).
- [ ] **Prorrata 15 min de las planillas 3, 5 y 6 — probar con Excel real**
      (2026-10-22). Formato confirmado el 2026-10-23 (hoja `Prorrata 15min`,
      mismas columnas). Falta correrlo con Excel y que las fórmulas de las
      planillas lleguen a ~2984 filas.
- [ ] **Comparador de etapas: se cerró solo al consolidar un mes** (2026-10-01).
      Causa desconocida, probablemente una caída nativa. Pedir a la usuaria el
      final de `__config__/_comparador_etapas.log` después de reproducirlo.
- [ ] **Validar el Revisor modularizado de punta a punta en Windows con un mes
      real:** arranque de la ventana, árbol completo, V4…V17, OOXML y fallback
      Excel, lectura Access, estado/caché, lanzamiento de un actualizador e
      igualdad de `_traspaso_actualizador.json`. La extracción de la Fase 4 está
      completa; este control requiere Excel, Access y los archivos reales.
- [ ] **La usuaria tiene que armar `__config__/` a mano** (no se sube al
      repo, está gitignoreada), con la misma estructura `AAAA/MM Mes` que
      `00_Salidas`, migrando ahí sus `config.json`,
      `_revisor_verificaciones.json`, `_revisor_cache_valores.json`,
      `_traspaso_actualizador.json`, `estado.json`, `rutas.json`, `parquet/`
      y `vistas/` existentes — el código no los mueve solo. El propio
      `config.json` compartido va en `__config__/config.json` y el de
      `ActualizaRemplazos.py` en `__config__/reemplazos_reuc.json`. Se suma el
      contenido de `Reemplazos REUC/Auxiliares/` (los `datos_reuc_*` y el
      `Reemplazos forzados*`), que ahora se lee de
      `__config__/Auxiliares REUC/`; el script avisa en su log lo que quedó
      sin mover, pero tampoco mueve nada solo.
- [ ] Queda abierta una pregunta chica, no decidida con la usuaria: los dos
      comparadores guardan sus respaldos de los últimos 5 Excel anuales en
      `00_Salidas/AAAA/respaldos/` (los dos comparadores comparten esa misma
      carpeta, sin colisión porque el nombre del archivo ya distingue cuál es
      cuál). No es exactamente un "resultado", pero tampoco es state/caché —
      se dejó ahí a criterio propio al corregir la Tarea 2. Confirmar con la
      usuaria si eso también debería vivir en `__config__/AAAA/_comparador*/`
      en vez de en `00_Salidas/`.
- [ ] `docs/ESTRUCTURA_CASO_RELIQUIDACION.md` tiene 5 diferencias conocidas
      contra el código real, listadas en `MAPA.md` → "Diferencias con el
      documento de dominio". El documento de dominio todavía no se corrigió.
- [ ] Confirmar si el `1_CUADROS_PAGO` que busca `ActualizaRemplazos.py` en
      `T:\Facturacion\<mes>\<versión>` es el mismo archivo que el
      `00 Entregables` que usa el Revisor (documento de dominio, sección 10).

---

## 2026-12-29 — Claude — 15 min: botones «Actualizar nombres» y «Comprimir entregables»

Italo cambiaba a mano, al cerrar el mes, el pre / def / R01P del nombre de cada
entregable. Ahora hay un botón junto a «Bloquear caso» (`revisor/nombres.py`).
Alcance elegido por Claude: `00 Entregables` y `00 Entregables/01 Sobrecostos`; las
entradas quedan igual. Probado con carpetas inventadas en Linux; falta en Windows
con los archivos reales. Si una planilla tiene vínculos de Excel a otra, siguen
apuntando al nombre anterior, igual que al renombrar a mano.

«Comprimir entregables» (`revisor/comprimir.py`) deja el .zip dentro de
`00 Entregables` con todo lo que hay ahí, menos los comprimidos de versiones
anteriores, que se conservan (Italo). Elegido por Claude: el nuevo queda con el nombre
limpio y el que había pasa a « - v1», y R01D se escribe «Definitivo».

---

## 2026-12-29 — Claude — 15 min: pagos_varios de abril con la hora extra

- La hora 721 de abril (día de 25 horas) armaba una fecha 31/04 y el
  pagos_varios se caía. Ahora la fecha se corre una hora desde ese día; el
  Bloque_15min sigue correlativo (hasta 2884), como los retiros.
- Probado con una planilla de prueba, no con la de abril. **Sin tocar:** la
  matriz de REA sigue suponiendo 96 bloques por día; en abril lo dirá la V12.

---

## 2026-12-29 — Claude — 15 min: Subastas de marzo, la hora no es el bloque

- La V12 de marzo (2603) no cuadraba en el PAGA de Subastas de 88
  suministradores, con el mismo total. La `DB` de la 3 solo trae «Hora Mensual»,
  con la hora del mes, y el pagos_varios la tomaba como Bloque_15min: el mes
  entero quedaba en los primeros 8 días. Confirmado con la salida de
  `Revisar_Desglose_P3.py` de Italo: el csv ponía en los cuartos 1 y 2 el total
  de las horas 1 y 2 de la planilla.
- `Actualiza_Pagos_Varios.py`: si «Hora Mensual» es la única columna de tiempo y
  no pasa de 745, es la hora y se reparte en sus 4 cuartos.
- Probado con una planilla de prueba. **Falta:** generar de nuevo el pagos_varios
  de marzo en el PC de Italo y correr la V12.

---

## 2026-12-28 — Claude — Reorganiza_SC_Cfrec descarta fuegos adicionales sin SSCC

**Qué se hizo:** en `__15min__/actualizadores/Reorganiza_SC_Cfrec.py`, las filas
del `SC_CfrecSinFD` con `FA` = 1 y ninguna bandera CPF/CSF/CTF ya no pasan al
csv para Coyailen. Se cuentan y se listan en el log (bloque y configuración) con
el sobrecosto sin FD descartado. Caso que lo motivó: enero 2026, cuatro bloques de
NUEVARENCA_TG1+TV1+FA1_GNL_A el 14-01 entre 23:00 y 23:45 ($7,0 MM sin FD). La FA
venía con la misma generación que la fila base y sin servicios; la base sí traía
CSF(−). Pagos_finales le copia a la FA el Tipo de NUEVARENCA, por eso llegaba como
C.Frec, y en el Cálculo_SobrecostosSSCC daba `#N/D` porque los archivos FD no
tienen unidad para la FA. En el R01P se borró a mano; la usuaria decidió que esas
filas no se pagan por Cfrec. Una FA que sí trae algún servicio se mantiene. Sin
columna `FA` (SinFD anteriores a marzo 2026) no se descarta nada.
`procesar` devuelve lo mismo que antes. Prueba nueva en `test_sc_cfrec.py`.
Probado también con el SC_CfrecSinFD_2601 real: descarta exactamente esas 4.

**Qué queda pendiente:** nada en el repo. La raíz está en `Pagos_finales_v2.py`
(fuera del repo), que copia el Tipo de NUEVARENCA a la FA sin mirar si la FA
presta servicio.
---

## 2026-12-29 — Claude — 15 min: aviso y «Traer» solo si hay diferencia

Italo: iguales, que no salga nada; desactualizado, en amarillo y con el botón de traer.

- Se usa siempre el de `00 Entregables`. Si afuera (`04 Planilla 9` o `01
  Sobrecostos`) hay uno más nuevo, la fila sale DESACTUALIZADO con «Traer». Si el más
  nuevo es el de entregables no sale nada: es lo normal, porque ahí se trabaja.
- «Traer» copia (no borra el de afuera) y pregunta solo si reemplaza algo.

Probado en Linux con archivos inventados. Sin probar en su Windows.

---

## 2026-12-29 — Claude — 15 min: fuera los botones «Dejar solo en Entregables»

Pedido de Italo. El aviso amarillo sigue, y de los dos se usa el más nuevo. El
Revisor ya no mueve ni borra archivos: los de la carpeta antigua los saca él.

---

## 2026-12-28 — Claude — 15 min: los entregables se trabajan en 00 Entregables

Italo: el disco T tiene poco espacio, así que no se duplican. En `04 Planilla 9`
quedan solo las entradas (prorrata, Reporte_CRA) y el pagos_varios.

- El árbol muestra una sola fila de cada una, en `00 Entregables`, con su
  verificación y su botón. Los actualizadores también las buscan ahí.
- Meses que ya las tienen en `04 Planilla 9`: se usa la más nueva de las dos, en
  amarillo, y «Dejar solo en Entregables» deja una sola. Pregunta siempre y no se
  mueve ni borra nada por su cuenta.
- Cálculo_SobrecostosSSCC igual: se trabaja en `00 Entregables/01 Sobrecostos`, y en
  `01 Sobrecostos` quedan los SC_Cfrec (Italo). «Traer maestro» se fue: ya no hay copias.
- Solo la versión de 15 minutos, confirmado por Italo.

Probado con pruebas unitarias y con las ventanas en Linux. Sin probar en su
Windows ni en el disco T.

---

## 2026-12-29 — Claude — 15 min: V16 con el formato corto y sin celdas

- Tres secciones: «Empresas y montos», «Reemplazos» y «Cuadro de pago», con un
  renglón por comprobación si cuadra. No cambia qué se compara.
- Lo retenido se lista por empresa, no por fila, y se avisa aunque cuadre.
- Los nombres son propuestos por Claude. **Falta** que Italo los confirme, sobre
  todo «cuadro anterior» (el segundo listado de la primera hoja visible).
- Probado con un libro inventado. **Falta** verlo en Windows con enero.

## 2026-12-28 — Claude — 15 min: V15 con el formato corto

- Dos secciones, «Contra la planilla 9» y «Contra la planilla 4», con un renglón
  por comprobación si cuadra. Se comparan los mismos montos con las mismas
  tolerancias. Si algo falla, sale solo lo que no cuadra; esto también rige en
  la V12.
- Se avisa si un tipo de pago está en un solo lado.
- Los cambios de dueño saltados en V14 se corrigen en el cuadro 0, no en la 1
  (Italo): la V15 ya no los avisa; los revisa la V16.
- **Regla de Italo:** el log no nombra celdas ni columnas, sino el dato, salvo
  que él diga lo contrario. Aplicada de la V9 a la V15 y en las etiquetas;
  falta la V16, donde hay que preguntarle los nombres de las tablas.
- Probado con datos inventados. **Falta** verlo en Windows con enero.

## 2026-12-28 — Claude — 15 min: Subastas de enero con la hora de su fila

- La V12 de enero (2601) no cuadraba en el PAGA de Subastas de 82
  suministradores, con el mismo total. En la DB de la planilla 3,
  `BI3 = 1+(J5-1)*4`: el Bloque_15min toma la hora de dos filas más abajo. El
  DESGLOSE_HORARIO cobra con la hora de la misma fila (J).
- `Actualiza_Pagos_Varios.py`: si la tabla trae «Hora Mensual» y el bloque cae
  en otra hora, manda la Hora Mensual y se avisa cuántas filas eran.
- Probado con planillas de prueba. **Falta:** generar de nuevo el pagos_varios
  de enero en el PC de Italo y correr la V12. También arreglar BI en la 3 (la
  de enero y la plantilla) y su «Clave Año_Mes», que dice 2301.

## 2026-12-28 — Claude — 15 min: V12 con el formato corto

- Los totales por tipo de pago quedan en un renglón con el monto, y el pago por
  suministrador, en otro. Si falla, lista las 5 diferencias mayores.
- Pendiente: en enero (2601) las Subastas del pagos_varios no reparten como la
  planilla 3 (82 suministradores, mismo total). Italo va a correr
  `Revisar_Subastas_P3.py` sobre sus archivos; hasta verlo, `repartir_horas` no
  se toca.

---

## 2026-12-28 — Claude — 15 min: log limpio al iniciar y de alto ajustable

Italo: al abrir salía un montón de texto que ya se ve en la ventana.

- Se fueron la bienvenida y el detalle de cada ACTUALIZAR (fechas de copia y
  maestro, faltantes, caché, dónde está el estado). La cantidad de faltantes
  queda abajo, al lado de la hora. Los avisos «OJO» y los errores siguen.
- El borde superior de la Bitácora se arrastra. El alto se recuerda por usuario
  (`alto_bitacora` en la sección de 15 min del config).

Probado con la ventana en Linux. Sin probar en Windows.

---

## 2026-12-28 — Claude — 15 min: V9, V10 y V11 con el formato de Italo

Italo pidió menos texto repetido y los cuadros con nombre. Dio los títulos y el
formato (Total Recibe, Total Paga, Neto; el color va en el Neto).

- La V9 muestra los 5 cuadros de RESUMEN y RESUMEN_DESGLOSADO. Se fue la lista
  de celdas del comienzo; las celdas salen solo si algo no cuadra. La prorrata
  queda en un renglón si cuadra.
- Comparación nueva, aprobada por Italo: el Totalizador de RESUMEN = la suma de
  los dos cuadros de RESUMEN_DESGLOSADO.
- La V10 usa el mismo formato en RESUMEN y en la prorrata. Las de «SC y CO»
  revisan lo mismo y toda la hoja queda en un renglón si cuadra
  (`RESUMEN_SECCION`). Si algo falla, salen todas y va en rojo solo la causa.
- Las verificaciones vencidas ya no se listan en el log (pedido de Italo): se ven
  en la ventana, y el motivo, en «detalle».
- Cambió la definición, así que las V9, V10 y V11 guardadas piden verificarse de nuevo.
- La V11 también, con los cuadros REA y CO.

Probado con planillas inventadas en Linux. Sin probar en su Windows.

---

## 2026-12-28 — Claude — 15 min: guardar en otra carpeta los de 04 Planilla 9

A Italo se le corta el guardado en el disco compartido: carga, se pega al final,
no guarda y deja un `.tmp`. En las planillas 3, 5 y 6 ese `.tmp` lo hace Excel.

- Casilla «Guardar en otra carpeta» en las ventanas de las planillas 3, 5 y 6 y
  de pagos_varios. Parte sin marcar y recuerda la última carpeta. El original no
  se toca y él copia el resultado al disco compartido.
- Si guardar falla, el libro ya no se cierra: queda abierto en Excel con los
  cambios para usar «Guardar como». Antes se perdía todo lo actualizado. Vale
  también para Cálculo_SobrecostosSSCC, que usa el mismo motor.
- pagos_varios borra su `.tmp` ante cualquier error de disco.

Probado con un xlwings falso y las ventanas en Linux. Sin probar con Excel ni con
el disco compartido.

---

## 2026-12-27 — Claude — 15 min: «Actualizar RESUMEN» es una sola casilla

Italo prefirió una casilla como las de arriba en vez de las dos opciones. Parte
sin marcar: marcada, C pasa a E antes de actualizar; sin marcar, E y F no se
tocan. El aviso final si algo queda en 0 sigue igual.

---

## 2026-12-27 — Claude — 15 min: el actualizador de la planilla 1 pregunta por el RESUMEN

Italo: al actualizar la planilla 1 la resta del RESUMEN queda en cero. Pasa al
actualizar más de una vez: la segunda copia a E lo recién actualizado.

- La ventana pide elegir «Copiar lo de ahora a E» o «No tocar E ni F». No trae
  ninguna marcada, porque las dos equivocaciones pierden lo anterior.
- Después de recalcular avisa si la resta da 0 en todas las filas o si un tipo de
  pago que tenía monto quedó en 0 (como pasó con CO ERNC en C12).

Probado con pruebas unitarias y la ventana en Linux. Sin probar con Excel.

---

## 2026-12-27 — Claude — 15 min: V16 confirma si el cuadro 0 corrige lo saltado en V14

Italo corrige los cambios de empresa que se salta en V14 con un reemplazo en el
cuadro 0 y pidió que, al aprobar V16, esos casos pasen de amarillo a verde, con
una nota chica y un botón.

- `revisor/saltados.py` (nuevo): al correr V16 revisa cada caso saltado. Está
  corregido si se arregló en la planilla 1, o si en el cuadro 0 las dos empresas
  del caso terminan en la misma (A y C de `01.SSCC_Recurso_Técnico`, y
  `EMPRESAS!H:I` para las que no están en la A).
- El reemplazo mueve toda la empresa: si le queda plata que no se saltó, el caso
  sigue en amarillo y dice cuánto se está moviendo de más.
- V14 queda en verde, «OK, corregido», solo con V16 aprobada y vigente
  y todos los casos corregidos. «ver nota» muestra quién saltó cada caso y cómo
  se corrigió. No cambia el resultado de V16 ni el guardado de V14.

Probado con pruebas unitarias y en la ventana en Linux, con archivos inventados.
Sin probar con el cuadro 0 real ni en Windows.

---

## 2026-12-27 — Claude — 15 min: el log pinta solo lo que falla y termina con un resumen con enlaces

Italo: con una falla se pintaban de rojo muchas líneas que cuadraban (por
ejemplo la 4 contra la 1 con diferencia 0,00) y costaba encontrar el error.
Causa: una comprobación nueva heredaba el rojo de la anterior hasta saberse su
resultado, y todo el detalle de una que fallaba iba en rojo.

- `revisor/registro.py` (nuevo, sin tkinter; sale del archivo de la ventana):
  colores, `Ancla`/`Enlace` y `resumen_final`. VENCIDA pasa de rojo a ámbar.
- Al terminar de verificar, el log muestra «QUÉ FALLÓ»: una línea por
  comprobación, con su diferencia, que al hacer clic salta a esa parte y la
  destaca. Lo mismo arriba en la ventana «detalle».

Probado en la ventana real en Linux, con resultados simulados. Sin probar en
Windows. El Revisor horario sigue como estaba.

---

## 2026-12-27 — Claude — V15: el redondeo de la 9 no descuadra los totales

Primera V15 de junio en el PC de Italo. El total por tipo (9 contra 1) fallaba en
9 tipos por redondeo (de 1 a 694 pesos, unas 4 partes en 100 millones), porque
usaba 1 peso. Ahora usa la tolerancia de V14, `max(150; 1e-7 del monto)`, y lo
mismo el total de RESUMEN contra la 9 (1.073 pesos en 27.730 millones).

Lo que sí está malo, en su archivo: `RESUMEN!C12` da 0, igual que en 2601 (ver
2026-11-23): busca «CO ERNC» y la tabla dice «CO_ERNC» ($191.021.378). También
falta corregir ahí el dueño de Ventanas. Italo pidió que `Actualiza_Cuadro1.py`
pegue ese tipo como «CO ERNC», con espacio, en la columna B: queda hecho
(`nombres_de_la_1`), y B12 no se toca. Sin probar en su Excel. Además, la planilla 8 que toma el Revisor se
llama `..._may26_Definitivo`. Avisado a Italo.

---

## 2026-12-27 — Claude — Planilla 1: el RESUMEN guarda lo anterior y la resta

Italo pidió que al actualizar la planilla 1, `RESUMEN!C10:C28` se copie como
valor en `E10:E28` y `F10:F28` sea `E - C`. Se copia **antes** de traer los datos
(si no, la resta daría siempre 0): E es lo que había y F, cuánto cambió. Si se
actualiza dos veces seguidas, E pasa a ser lo de la primera y F queda en 0.

Probado con una hoja simulada, sin Excel. También: Italo corrió junio con el
pagos_varios nuevo (entrada de abajo): V12 OK con las 3, 5 y 6 reales, y en V14
solo queda el cambio de dueño de Ventanas, ya saltado.

---

## 2026-12-27 — Claude — pagos_varios: las Subastas por hora se reparten en sus 4 cuartos

En junio la V14 dejaba 76 suministradores con PAGA de Subastas distinto entre la
4 y la 3, con el mismo total. Italo sospechó del pagos_varios y de la V12, y tenía
razón en las dos. Corrió en su PC un revisor sobre los archivos reales: la `DB`
de 2606 trae una fila por hora con el pago completo en el primer cuarto (bloques
1, 5, 9… 2877; 720 en total), y la planilla 3 cobra cada hora pareja en sus 4
cuartos. Con ese reparto el csv calza con la 3 en 0,00; tal como salía, difería
en 1.028.386. En el 2609 de referencia cada hora ya venía en sus 4 cuartos, por
eso no se vio en octubre.

- `Actualiza_Pagos_Varios.repartir_horas`: si todos los bloques de Subastas son
  primeros cuartos, cada fila sale como 4 con un cuarto del pago.
- **V12** suma tres comprobaciones, una por planilla: el csv repartido con la
  prorrata pegada contra el PAGA por suministrador del RESUMEN.

Probado con planillas sintéticas; el reparto de Subastas, además, con el
resultado del revisor sobre los archivos reales. **Sin probar en su PC:** el csv
nuevo, y V12 sobre las 5 y 6 reales. Los meses 15 min ya entregados cuya `DB`
venga por hora tienen la misma diferencia.

---

## 2026-12-26 — Claude — 15 min: V14 en amarillo, «APROBADO MANUAL»

Italo pidió que lo aprobado saltando casos se vea en amarillo, y tiene un cambio
de suministrador que quiere saltar.

- Fila, leyenda, detalle y log dicen «APROBADO MANUAL».
- Los cambios de suministrador (PAGA) también son casos cuando el suministrador
  conserva parte de sus retiros; antes solo si desaparecía entero. Es un caso
  por cambio, aunque se repita en varias planillas.
- Italo aclaró que el caso es AES_GENER → Empresa Electrica Ventanas, y que el
  dueño lo corrige en el cuadro de pago (la 1), porque la 4 es solo un reporte.
  Por eso V15 ya no marca esa diferencia si se saltó en V14, y avisa si falta
  corregirla en la 1.
- **Probado** con pruebas y la ventana en Linux. El caso real de Italo no se vio.

---

## 2026-12-26 — Claude — 15 min: botón «Saltar casos» en V14

Italo pidió que V14 no apruebe sola, pero que se pueda pasar igual, central por
central, lo que él corrige en la planilla final.

- Solo se saltan los cambios de dueño. Retiros de otro mes, otro reparto,
  totales distintos o algo sin explicar siguen bloqueando.
- La fila queda «OK, N por corregir», no como un OK normal, y el detalle lista
  qué se saltó, quién y cuándo.
- **Ojo:** si el dueño se corrige en la planilla 1 y no en la 4, la comparación
  4 = 1 de V15 va a mostrar esa diferencia. No se tocó.
- **Probado** con la ventana real en Linux (tkinter con Xvfb) y casos de
  ejemplo. Falta en Windows.

---

## 2026-12-26 — Claude — 15 min: V14 explica por qué no cuadra

Italo corrió V14 con los archivos reales de 2606 R01D (se leyeron bien) y pidió
que el reporte traiga solo, sin IA, el resumen de causas que se le dio en el chat.

- Nuevo `revisor/diagnostico_planilla4.py`. Ver `MAPA.md`.
- En 2606 da dos causas: retiros de 2611 (cambia el PAGA contra 3, 5, 6 y 11) y
  cuatro cambios de dueño en RECIBE. Italo los corrige en la planilla final, así
  que V14 sigue en NO CUADRA: el resumen explica, no perdona.
- Si dos centrales pueden explicar el monto, lo dice y no elige.
- **Probado** con la 4 real y planillas 3, 5, 6, 11 y `pagos_varios` armadas con
  los montos del reporte de Italo. Falta verlo con las reales.

---

## 2026-12-26 — Claude — 15 min: V14 rehecha, la planilla 4 contra sus orígenes

Italo pidió rehacer la verificación de la planilla 4: en 15 minutos viene muy
distinta (sin hoja VERIFICADORES, así que `K6 = -L6` no podía correr) y hay que
comparar por empresa lo que recibe y por suministrador lo que paga.

- Nuevo `revisor/planilla4.py` (tipo `planilla4`) y `test_planilla4.py`. V14
  tiene diez comprobaciones; ver `MAPA.md`.
- Nodo nuevo `a_11_bess` en `00 Entregables` (supuesto). El de la 9 ya no toma
  el `9_Pagos_Retiros_PLABACOM_*`.
- V15: la comparación 4 = 1 leía las columnas de la horaria (A, G, H) y la L6.
  Ahora compara RECIBE y PAGA de `PAGO_EMPRESAS_*` contra la planilla 1.
- Tolerancia relativa `TOL_PAGO_REL` (1e-7), además de los 150 pesos: en 2606 la
  suma por retiro queda 5e-8 más abajo que la suma por suministrador.
- **Probado** con la 4 real de 2606 R01D: lo interno cuadra, salvo el mes de los
  retiros (2611). Lo demás, con planillas sintéticas.
- **Ojo, no se tocó:** los totales de V15 contra la 9 usan 1 peso de tolerancia;
  si la 9 trae ese mismo redondeo (unos 1.300 pesos en 2606), no van a cuadrar.

---

## 2026-12-23 — Claude — pagos_varios: CABAÑA salía «CABAÃ‘A»

Italo vio «BESS PE LA CABAÃ‘A». El csv estaba en UTF-8 sin BOM, y Excel lo abría
como Windows-1252.

- `Actualiza_Pagos_Varios.py` escribe ahora UTF-8 con BOM, como el csv para
  Coyailen. El prorrateador (v11 y v12, en Balance_SSCC) y V12 ya lo leen así.
- Si la central viene dañada desde la planilla, el csv la lleva reparada y se
  avisa. La planilla no se toca.
- **Pendiente:** Italo no dijo en qué archivo lo vio; confirmar que era este csv
  y probarlo en Windows.

---

## 2026-12-23 — Claude — Procesos R01P y R01D

Italo pidió que el selector de los dos Revisores diga R01P y R01D en vez de
Reliquidación Preliminar y Definitiva, y «Agregar más» para el resto
(Definitivo, R02P...).

- Lo ya guardado no se pierde: al abrir, `renombrar_procesos` pasa la carpeta de
  cada balance y copia su estado. La carpeta vieja de `__config__/` queda.
- Para saber el proceso por el nombre de la carpeta ahora se busca «R01P» o
  «R01D». Si no lo dice, pregunta, como antes.
- **Pendiente:** probarlo en Windows.

---

## 2026-12-23 — Claude — `__Horario__/` y `__15min__/`

Italo pidió que las carpetas a las que no entra se distingan de las que sí
(`Herramientas/`, `00_Salidas/`): `Horario/` pasa a `__Horario__/` y `15min/` a
`__15min__/`. Solo cambian los nombres. Las entradas de abajo usan los viejos.

- **Convención:** en `Revisor_Relq/`, `__nombre__/` es lo que usan los scripts;
  sin guiones, lo que abre la persona.
- **Pendiente:** probarlo en Windows.

---

## 2026-12-23 — Claude — `Herramientas/` adentro de `Revisor_Relq/`

Lo pidió Italo: ahora toda la herramienta cabe en `Revisor_Relq/`.

- El actualizador reconoce las dos ubicaciones (`carpeta_proyecto()`), así que la
  copia vieja, afuera, sirve para traer esta. Después se borra a mano.
- Los comparadores toman la carpeta de arriba; se sacó la búsqueda entre
  hermanas, también `hallar_revisor` de `__comun__/comparadores.py`, sin uso.
- Entran tres scripts de Italo: `Consolidado_tabulado.py`, `Exporta_Retiros.py` y
  `Paga-Recibe_planilla01.py`. No se tocó ningún cálculo; solo guardan sus
  ajustes en el `config.json` compartido y dejan los resultados en
  `00_Salidas/AAAA/MM Mes` (antes `Salidas/AAMM`, al lado del script). Con
  archivos de ejemplo, los Excel de las dos comparaciones salen iguales a los
  originales.
- **Pendiente:** probarlo en Windows, con archivos reales.

---

## 2026-12-23 — Claude — Los dos Revisores en una sola carpeta

Italo pidió entrar a una sola carpeta y ver ahí los dos scripts y un par de
carpetas con lo que ocupan, ordenado.

- `Revisor_Relq/` tiene los dos Revisores sueltos y `Horario/` y `15min/`, cada
  una con `actualizadores/`, `Reemplazos REUC/` y `revisor/`. Desaparece
  `Revisor_Relq_15min/`. Las entradas de abajo usan las rutas viejas.
- También pidió `__comun__/`, `__config__/` y `00_Salidas/` adentro de `Revisor_Relq/`, y los
  comparadores en `Herramientas/` (desaparece `Comparadores/`).
- Las rutas de `__config__/` y `00_Salidas/` salen ahora de un solo lugar cada
  una, `_cfg.carpeta_config()` y `_sal.raiz_salidas()`: la de adentro o, si no
  existe, la de antes. Así nadie pierde sus ajustes por
  actualizar; la carpeta la mueve la persona, no el código.
- Cada Revisor pone su `DIR_VERSION` primera en `sys.path`: las dos versiones
  tienen un paquete `revisor`, y en un PC actualizado puede quedar el viejo.
- **Ojo:** el actualizador no borra; las carpetas viejas se borran a mano
  (`README.md`, «Traer los cambios»).
- Va encima del cambio de año, mes y proceso (entrada de abajo). De ese cambio
  se corrige que el horario solo ofrecía años desde 2025: ahora parte en 2020
  (`ANO_INICIAL_HORARIO`), porque el AAMM a mano sí dejaba ir a esos meses.
- **Pendiente:** probarlo en Windows.

---

## 2026-12-23 — Claude — Año, mes y proceso en los dos Revisores

Italo pidió elegir año, mes y proceso en la ventana principal, como en
`Balance_SSCC`, con reliquidación preliminar y reliquidación definitiva por
ahora, y que se pueda ampliar a definitivo.

- El recuadro «Balance del caso» del 15 min pasó también al horario y
  reemplaza «Carpeta 02 CASO RELIQUIDACION» y «Mes reliquidado (AAMM)».
  Incluye «Bloquear caso»; el aviso de cambio de hora no, porque cuenta
  bloques de 15 minutos.
- `revisor/balance.py` se mudó a `__comun__/balance.py`. `PROCESOS_FIJOS` ahora
  es Reliquidación Preliminar / Reliquidación Definitiva para los dos. Lo que
  el 15 min guardó como «Preliminar» o «Definitivo» sigue abriendo. Las pruebas
  de cambio de hora quedaron en `revisor/test_cambio_hora.py` del 15 min.
- Nuevo: una carpeta guardada solo por mes se ofrece y «Ir a este balance»
  pregunta de qué proceso es.
- Corregido en el 15 min: tras «Reiniciar este balance», el siguiente
  ACTUALIZAR volvía a copiar el estado viejo del mes. Ahora se hereda solo la
  primera vez.
- Probado con tkinter bajo xvfb en las dos ventanas, con carpetas de prueba.
- **Pendiente:** probarlo en Windows con casos reales. Sin confirmar por Italo:
  que vaya en los dos Revisores.

---

## 2026-12-23 — Claude — Actualizador desde GitHub

El usuario pidió el mismo actualizador de `Balance_SSCC`, apuntando a este
repositorio y trayendo solo lo que sirve para correr, con opción de elegir.

- Nuevo `Herramientas/Actualizar_desde_GitHub.py` y su prueba. La ventana y el
  flujo son los de `Balance_SSCC`; cambian el repositorio, el alcance y que
  `__config__` es siempre el de esta carpeta (allá se busca hacia arriba).
- `Herramientas/` entra a `generar_interfaces.py`.
- **Pendiente:** que el usuario revise la lista de lo que viaja, y probarlo en
  su PC con Windows.

---

## 2026-11-24 — Claude — 15 min: recuadro «Balance del caso» como el del BESS

La usuaria pidió que el principio de la ventana del Revisor 15 min (donde se
ponía el AAMM) quede como el de la ventana del BESS
(`Balance_SSCC/Balance_BESS.py`). Respuestas de la usuaria: casillas Año _
Mes _ Proceso, un solo recuadro, aviso de cambio de hora y «Bloquear caso», y
el estado de las verificaciones separado por proceso.

- Nuevos `revisor/balance.py` (lógica sin tkinter) y `revisor/cambio_hora.py`
  (copiado del BESS). Detalle en `MAPA.md`.
- El Revisor: `_armar_balance` y sus métodos; `examinar` e `ir_a_mes` ahora
  son «Examinar» e «Ir a este balance» del balance de las casillas;
  `dir_config_balance`; `actualizar()` carga el estado por balance;
  «Reiniciar este balance» y «Ver estado guardado» por balance; bloqueo en
  `_traer_maestro`, `_exportar_cprt` y `lanzamiento.lanzar_actualizador`.
- Probado en este contenedor con tkinter bajo xvfb, sobre una copia del repo y
  carpetas de prueba: capturas del recuadro, cambio de proceso, estado viejo
  del mes copiado a `01 Enero/Definitivo/`, Preliminar con estado propio,
  bloqueo frenando «Traer maestro» y un actualizador, vuelta al Definitivo.
- **Pendiente:** probarlo en Windows con los casos reales. Decisiones mías
  sin confirmar: el año arranca en 2025 (como el BESS, más los años ya
  recordados); con el caso bloqueado se puede verificar; el traspaso sigue en
  la carpeta del mes. La versión horaria no se tocó.

---

## 2026-11-23 — Claude — 15 min: V15 con C.Frec = SC_SSCC, y el total de RESUMEN corregido

La usuaria respondió lo pendiente de la entrada de abajo: el CO está en
RESUMEN, el C.Frec de la planilla 9 es el SC_SSCC de la planilla 1, y SCMT y
OTRO quedan fuera porque van por otro camino.

- `pago_por_concepto` acepta `equivalencias`; en V15, `{"C.Frec": "SC_SSCC"}`.
  Fuera solo SCMT, OTRO y EDAC-BF.
- La comprobación de totales de V15 pasa a ser `C10 + C11 + C12 + C14 + C15 +
  C16 + suma(C17:C25)` de RESUMEN = `P9_TOTAL_P1` (la 9 sin SCMT ni OTRO).
  `P9_TOTAL` queda definido, sin uso.
- `excel_col` acepta `excluir_filtro` (`leer_columna_excel(..., excluir=)`):
  suma todo menos esos valores. La huella del caché solo cambia para los
  valores que lo usan.
- Pruebas: `revisor/test_pago_por_concepto.py` (7). Corrido con el
  1_CUADROS_2601 real y la 9 recortada: los dos NO CUADRA, esperado.
- **Ojo, en el archivo de la usuaria (no en el código):** `RESUMEN!C12` del
  `1_CUADROS_PAGO_SSCC_2601_R01P` da 0. Su SUMIFS busca «CO ERNC» y en
  `01.SSCC_Recurso_Técnico` el concepto es «CO_ERNC» (45.490.373,92). Con la
  9 completa, el total de RESUMEN va a descuadrar por eso hasta que se arregle
  la fórmula o el texto de B12. Avisado a la usuaria.
- **Pendiente:** correr V15 con la planilla 9 completa de 2601. No se tocó
  `C10 + C11 + C13 = planilla 4 (L6)`.

---

## 2026-11-23 — Claude — 15 min: V15 compara el total de cada tipo de pago (corrige la entrada anterior)

La entrada de abajo («V15 compara el CRA…») quedó mal: comparaba solo el CRA
y contra `RESUMEN!C15`. La usuaria aclaró que van **todos los tipos**, por
tipo de pago y desde `01.SSCC_Recurso_Técnico` (la hoja RESUMEN no sirve), y
mandó una planilla 9 recortada con la estructura real: encabezado en la fila
1, H = `Tipo_pago`, J = `pago`; tipos BESS, CRA, REA, CSF(±), CPF(-),
CTF(±), CO, CO_ERNC, C.Frec, SCMT y OTRO.

- Se sacaron `P9_CRA` y la comprobación `P1_C15 = P9_CRA`.
- Tipo nuevo de comprobación `pago_por_concepto` (`revisor/verificaciones.py`
  y su resumen en el informe del Revisor): suma cada lado por concepto y
  compara tipo por tipo, en magnitud, con `TOLERANCIA` (1,0). En V15, junto a
  `pago_por_empresa`, que sigue igual (son los dos verificadores que pidió la
  usuaria: total y por empresa, porque las prorratas son distintas).
- Fuera C.Frec, SCMT y OTRO (pedido de la usuaria) y EDAC-BF (como en
  `pago_por_empresa`). CO_ERNC se encuentra con o sin guión bajo.
- Probado con el 1_CUADROS_PAGO_2601_R01P real y la 9 recortada: 10 tipos en
  común, NO CUADRA porque la 9 está recortada (esperado). Pruebas en
  `revisor/test_pago_por_concepto.py`.
- **Pendiente:** correrlo con la planilla 9 completa de 2601. **Ojo:** la
  comprobación de totales que ya tenía V15 (`C12 + C14 + C15 + C17:C25` de
  RESUMEN = total de la 9) no se tocó, pero en 15 min la 9 trae también CO,
  BESS, C.Frec, SCMT y OTRO, así que probablemente no cuadra; falta que la
  usuaria diga qué hacer con ella.

---

## 2026-11-23 — Claude — 15 min: V15 compara el CRA del cuadro de pago con la planilla 9

Observación de la revisión preliminar de enero 2026: el monto definitivo del
CRA del `1_CUADROS_PAGO_SSCC_2601` no coincidía con el CRA del
`9_Pagos_Retiros_..._2601`. En la horaria eso solo se veía dentro del total
(`C12 + C14 + C15 + C17:C25 = planilla 9`), sin decir de qué concepto venía.

- Valor nuevo `P9_CRA`: suma de J del csv de la planilla 9 filtrando H = `CRA`
  (comparación sin tildes ni mayúsculas; `CRA_DEV_RH` queda fuera).
- V15 suma la comprobación «CRA: C15 del 1_CUADROS_PAGO = CRA de la planilla
  9» (`absoluto`, `TOLERANCIA`), entre el total y el pago por empresa.
- Se ubicó la celda en el `1_CUADROS_PAGO_SSCC_2601_R01P.xlsm` que mandó la
  usuaria: `RESUMEN!B15` = «CRA», `C15` = SUMIFS de la columna D (RECIBE > 0)
  de `01.SSCC_Recurso_Técnico`; se lee por XML en 0 s.
- **No probado contra el csv real:** el `9_Pagos_Retiros_2601.csv` pesa 69 MB
  y el conector de Drive no lo baja. Se probó con un csv sintético. Si el tipo
  de pago en la H no se llama «CRA», el log de V15 lista los valores presentes
  de la columna H, y basta con corregir `valores_filtro` de `P9_CRA`.
- Solo versión 15 min; la horaria no se tocó.

---

## 2026-10-30 — Claude — 15 min: V10 pregunta si una central «-número» nueva es embalse

V10 salía NO CUADRA porque «PE-CANELA-2» (eólica) del Reporte_CRA termina en
«-número» y no está en la lista de embalses. La usuaria no quiso un filtro
automático: pidió confirmar a mano si se agrega o no. Ahora, al terminar la
verificación, se abre una ventana con cada central sospechosa y tres
opciones: Sí, agregar / No, no avisar más / Después. Las decisiones quedan en
`__config__/centrales_embalse_15min.json` (`revisor/embalses.py`), y las
toman el Revisor (lista e ignoradas) y `Actualiza_SC_CO.py` (lista).

Pruebas:
- `revisor/test_embalses.py`, 5 pruebas.
- Con el Revisor real y un csv de prueba, el chequeo pasa de NO CUADRA
  (PE-CANELA-2, RALCO-3) a OK después de decidir.
- La ventana, manejada con clics bajo Xvfb.

Mientras probaba, una prueba escribió en el `__config__` real del contenedor
(los argumentos por defecto capturaban la ruta): se borró, y ahora la ruta se
resuelve al llamar. `__config__/` está en `.gitignore`. Hay que volver a
verificar para que el resultado guardado se actualice.

## 2026-10-30 — Claude — 15 min: se saca el verificador V8 (Cálculo_SobrecostosSSCC)

La usuaria pidió sacar el verificador de la planilla de sobrecostos: no se usa
y salía desaprobado porque la información no está. Se sacaron V8 de
`VERIFICADORES` y su valor `SSCC_H1` (`'SOBRECOSTOS TOTAL'!H1`). V14 quedó
sin previas, como fondo de la cadena del cuadro cero. Un V8 que quede guardado
en el estado de un mes se ignora, porque todo recorre `VERIFICADORES`.
**Pendiente:** la usuaria va a dar la forma nueva de verificar esa planilla.

## 2026-10-30 — Claude — 15 min: Sobrecostos con ventana propia y sin ventanas congeladas

La usuaria pidió dos cosas.

**Ventanas congeladas.** Algunas ventanas se quedaban bloqueadas mientras
corrían, y el log no se movía aparte de la ventana. Había dos causas:
- el canvas con scroll y `bind_all` de la rueda, que ya se sacaron con las
  ventanas chicas;
- `Actualiza_datos.py`, que corría todo en el hilo de la ventana.

Ahora Actualiza_datos corre en un hilo (`ejecutar_en_hilo`, que inicializa COM
como ya hacían Cuadro0, Cuadro1 y SC_CO). Las demás ya usaban un hilo.

**Sobrecostos aparte.** El actualizador de Cálculo_SobrecostosSSCC (FD y
SOBRECOSTOS) se separó de las planillas 3, 5 y 6:
- `Actualiza_Sobrecostos.py`, nuevo, solo ventana, usa el motor de
  Actualiza_datos;
- el Revisor lanza ese script desde `a_calc_sscc_01`;
- la ventana de Actualiza_datos quedó con 3, 5 y 6.

Probado con Xvfb, con `ejecutar_actualizacion` falso:
- en las dos ventanas el motor corre fuera del hilo principal y la ventana
  sigue respondiendo y mostrando el log mientras trabaja;
- llegan bien la planilla y las casillas.

Falta con Excel real.

## 2026-10-30 — Claude — 15 min: ventanas chicas en todos los actualizadores

La usuaria pidió ventanas más simples, intuitivas y chicas, como la de la
planilla 1, menos en el Revisor: los botones justos, con su descripción justa,
sin tantos links ni tanta información. Se armó `actualizadores/ventana_chica.py`
y con él se rehízo el `main()` de Actualiza_datos, Pagos_Varios, Cuadro0,
Cuadro1, SC_CO, Reorganiza_SC_Cfrec y ActualizaRemplazos. Qué cambia:
- de 900–1000 px con scroll a ~560×330–440;
- los archivos, solo por nombre;
- sin LabelFrame por ruta, sin bloque de carpeta (queda el botón
  «Carpeta…») y sin instrucciones;
- confirmaciones más cortas.

La lógica no se tocó: las mismas funciones `ejecutar*`/`generar`/`procesar` y
las mismas validaciones. Lo que se perdió a propósito:
- el campo Mes de la ventana de SC_CO (usa el mes del Revisor o `ultimo_mes`);
- la ventana de «Completado» de Actualiza_datos (ahora es un aviso con los
  nombres);
- el botón «Abrir carpeta Reemplazos REUC» (ahora se pregunta al terminar).

Se sacaron las `abrir_en_explorador`/`fmt_tiempo` y los imports que quedaron
sin uso. Al probar con Xvfb apareció un error: con `root.after` desde el hilo
del trabajo, el fin podía no llegar. Ahora vuelve por la cola de la ventana.

Probado con python3.12 + tkinter bajo `xvfb-run`:
- fotos de las 8 vistas con un caso de prueba;
- un clic real en GENERAR de Reorganiza_SC_Cfrec, que escribió la salida;
- 4 pruebas de `test_ventana_chica.py`.

Sin Excel no se probó correr los que lo usan.

## 2026-10-29 — Claude — 15 min: la REA de pagos_varios sale de una matriz

La usuaria cambió el origen de la REA: ahora es una matriz en
`CALCULO_REA_CENTRAL`. Las centrales están en D11 hacia la derecha («detectar
la primera vacía», porque puede crecer), el día en B13:B, el bloque diario
1–96 en C13:C y el monto en el cruce. El tipo es fijo REA. Quedó en
`leer_matriz` (`FUENTES` REA con la clave `matriz`). Lee hasta la columna IV.
El día puede venir como fecha o como número de día, y si está solo en la
primera fila del día se arrastra. El orden es central por central. 6 pruebas
de pagos_varios en verde. **Supuestos:** que la fila 12 no trae datos (es
encabezado o vacía) y que el V12 sigue cuadrando la REA contra `E7` de la
planilla 6. Falta correrlo con la planilla real.

## 2026-10-29 — Claude — pagos_varios funciona con un `__comun__` sin `fila_fin`

En el NAS, la usuaria tenía `Revisor_Relq_15min/` actualizado pero
`__comun__/excel_xml.py` viejo, y pagos_varios cayó con «unexpected keyword
argument 'fila_fin'». Ahora `leer_zona` toma ese `TypeError` y lee la hoja
entera, quedándose con las primeras filas. Probado con la firma vieja
simulada. Hay que copiar también `__comun__/` al NAS: los demás cambios del
día no lo necesitan, pero así la búsqueda de encabezados es más rápida.

## 2026-10-29 — Claude — 15 min: SC_CfrecSinFD por encabezado (estructura de marzo)

El `SC_CfrecSinFD_2603.csv` trae una columna menos antes de `Fecha` (y
CMg-CV, Regla especial, FA, ERNC al final). Con las letras fijas del script
original, `Embalse` quedaba en L y no en M, así que el archivo se rechazaba;
sin ese control, se habrían pegado las columnas corridas. Ahora
`Reorganiza_SC_Cfrec.py` ubica cada campo por su encabezado. Con la
estructura vieja la salida sigue idéntica byte a byte a la del original. Con
la de marzo (armada con el encabezado que pasó la usuaria), sale lo mismo.
5 pruebas en `test_sc_cfrec.py`. Falta correrlo con el archivo real de marzo.

## 2026-10-29 — Claude — 15 min: pagos_varios busca las tablas por encabezado

Al correr abril, las tablas de la planilla 3 (DB) y de la 6
(ENERGIA_Y_CALCULO_CO_ERNC y CALCULO_REA_CENTRAL) estaban en otras columnas.
La usuaria pidió buscar los encabezados (Clave Año_Mes, Tipo_pago, Central,
Hora Mensual, Pago). Ahora `Actualiza_Pagos_Varios.py` busca la tabla en las
filas 1–20 de A:EZ (`leer_zona`, `ubicar_encabezado`), anclada en «Pago». Las
tablas con «Clave Año_Mes» no traen fecha, así que la fecha sale del bloque
(«Hora Mensual» o «Periodo»). Las columnas fijas de respaldo pasaron a las de
abril. En `__comun__/excel_xml.leer_columnas_rapido` se agregó el argumento
opcional `fila_fin`, compatible con todo lo que ya lo usa. 5 pruebas de
pagos_varios: tabla corrida, dos tablas en la hoja, sin encabezados. También
`test_excel_xml` con `fila_fin`. **Supuestos:** que «Hora Mensual» y
«Periodo» son el bloque de 15 min del mes (1 = 00:00 del día 1), y que la 5
trae «Fecha_Hora», «Central», «Pago», «Tipo_pago» y un bloque. Si no, cae a
las columnas fijas y avisa. Falta correrlo con las planillas reales de abril.

## 2026-10-29 — Claude — 15 min: SOBRECOSTOS extiende y recorta las fórmulas de S:EH

La usuaria pidió que, al pegar el csv para Coyailen en A7:R, las fórmulas de
S:EH queden del mismo largo. Ahora `ajustar_formulas_al_largo` lee la fila 7
de S:EH. A cada columna que tiene fórmula ahí le asigna esa fórmula hasta la
última fila pegada (Excel corre las referencias relativas) y borra lo que
tenga debajo, hasta donde llegaba antes. Las columnas vacías o con un valor
fijo en la fila 7 no se tocan; la usuaria preguntó por las vacías del medio.
5 pruebas en `test_sobrecostos_coyailen.py`, en verde. Falta en Excel.

## 2026-10-29 — Claude — 15 min: SOBRECOSTOS se llena con el csv para Coyailen

La usuaria pidió que Cálculo_SobrecostosSSCC tenga una opción para
actualizarse con la salida del script SC sin FD, pegada en A7:R. Confirmó que
va en la hoja `SOBRECOSTOS` y que se pegan solo los datos, borrando lo que
sobre. En `Actualiza_datos.py` la casilla «otro» de `sc`, que estaba apagada
desde que se sacó «Traer Consolidado», ahora hace eso
(`pegar_sobrecostos_coyailen`, `leer_csv_coyailen`, `valor_csv`,
`buscar_sc_cfrec_coyailen`). Antes de pegar quita el filtro de la hoja. El
Revisor manda la ruta en `sc_cfrec_coyailen`. Esto resuelve el pendiente (a).
4 pruebas en `test_sobrecostos_coyailen.py`, con una hoja falsa. Falta
correrlo en Excel. **Supuesto:** las fechas del csv vienen como DD-MM-AAAA,
DD/MM/AAAA o AAAA-MM-DD; si vienen de otra forma quedan como texto.

## 2026-10-29 — Claude — 15 min: se quitan los filtros del destino antes de pegar

La usuaria preguntó si un filtro aplicado afecta al pegar los FD en
Cálculo_Sobrecostos. Respondí que no debería (los valores se escriben con
`Range.Value`), y **me equivoqué**. Con un filtro puesto quedó una fila con
`01-04-2026` en todas las columnas pegadas; sin el filtro salió bien. Ahora
`quitar_filtros` (en `Actualiza_SC_CO.py`, usado también por
`Actualiza_datos.py` en `aplicar_mapeo` y `aplicar_prorrata`) hace
`ShowAllData` en la hoja destino y en sus ListObjects si tienen un filtro
activo, y lo anota en el log. 3 pruebas en `test_quitar_filtros.py`, con hojas
falsas. Falta verlo en Excel con un filtro puesto. No se tocó la horaria, que
tiene el mismo riesgo.

## 2026-10-29 — Claude — 15 min: SC_CfrecSinFD para Coyailen integrado al Revisor

La usuaria mandó `reorganizar_sc_cfrec.py` y pidió integrarlo, con la entrada
y la salida en `01 Sobrecostos`. Quedó como
`Revisor_Relq_15min/actualizadores/Reorganiza_SC_Cfrec.py`, con la ventana
estándar de 15 min (sin barra de progreso). El Revisor tiene los nodos
`a_sc_cfrec` (entrada) y `a_sc_cfrec_coyailen` (salida, `crea_salida`) con el
botón «Generar para Coyailen». La clave de traspaso es `sc_cfrec`. El mes ya
no va fijo (`CLAVE`): se toma el archivo más nuevo. Se agregó la salida por
`.tmp` y un error claro si la estructura no calza; el original salía con
`None`. Con una entrada sintética, la salida es idéntica byte a byte a la del
script original. 3 pruebas en `test_sc_cfrec.py`, en verde. Falta correrlo
con un SC_CfrecSinFD real.

## 2026-10-29 — Claude — 15 min: reemplazos REUC sin hoja fija

Con la descarga desde el navegador, la usuaria obtuvo «Worksheet named
'pyexcel_sheet1' not found» al leer `datos_reuc_reemplazos_*`. Ahora se toma
la hoja que tenga las columnas que se usan (`hoja_con_columnas`,
`COLUMNAS_REEMPLAZOS`), y si ninguna las tiene el error muestra qué trae el
archivo. 14 pruebas en verde. Falta que la usuaria lo corra con el archivo
real; si las columnas también cambiaron, el error nuevo lo va a mostrar.

## 2026-10-29 — Claude — 15 min: el export de empresas del REUC se llama Reporte_SEC_*

La usuaria avisó que `datos_reuc_*` (el que no es de reemplazos) ahora baja
como `Reporte_SEC_*`. En el `ActualizaRemplazos.py` de 15 min se cambió el
reconocimiento en Descargas (`clase_descarga`), el nombre en auxiliares, la
búsqueda de `procesar_datos` y los textos. Al mover uno nuevo se borran
también los `datos_reuc_*` viejos, nunca los de reemplazos. 12 pruebas en
verde. **Supuesto sin confirmar:** que el `Reporte_SEC` trae las mismas
columnas (A razón social, C RUT, encabezado `Rut`) y una fecha AAAAMMDD en el
nombre para F1; si no la trae, F1 no se actualiza. La horaria no se tocó.

## 2026-10-29 — Claude — 15 min: REUC se baja con el navegador de siempre (sin Playwright)

A la usuaria le fallaba la verificación de Cloudflare al actualizar la data
REUC: Cloudflare reconoce el Chromium que maneja Playwright. No se intentó
esconder la automatización. En
`Revisor_Relq_15min/Reemplazos REUC/ActualizaRemplazos.py` se sacaron
`_sesion_lista`, `_confirmar_sesion`, `_intentar_descarga` y el
`descargar_reuc` con Playwright. Ahora el botón abre el login en el navegador
por defecto, espera que la persona presione Aceptar, abre los dos exports con
`webbrowser` y vigila Descargas (`carpeta_descargas`, `descargas_nuevas`,
`esperar_descargas`, `mover_a_auxiliares`). Se agregaron 5 pruebas
(`DescargaNavegadorTest`); son 12 en total y pasan. **Falta probarlo en
Windows con la sesión real**: confirmar que el navegador baja directo sin
preguntar dónde guardar y que los nombres empiezan con `datos_reuc`. La
horaria no se tocó.

## 2026-10-30 — Claude — 15 min: ActualizaRemplazos sin el correo del REUC

La usuaria pidió sacar lo del mail del actualizador de reemplazos REUC. En
`Revisor_Relq_15min/Reemplazos REUC/ActualizaRemplazos.py` se quitaron el
campo «Correo REUC» de la ventana, el autollenado del login
(`SELECTORES_CORREO`, `correo_valido`, `_campo_correo`, `_rellenar_correo`,
`_correo_en_pantalla`), los argumentos `correo` / `al_detectar_correo` de
`descargar_reuc` y el guardado en `reemplazos_reuc.json`. Se borraron sus
pruebas (`CorreoTest` y los falsos de página); quedan las 7 de auxiliares, en
verde. La horaria conserva el correo.

---

## 2026-10-29 — Claude — 15 min: cuadro 0 sin tasa y ventanas sin barra de progreso

La usuaria pidió sacar lo de la tasa de interés del actualizador del cuadro 0 y
las barras de progreso de las ventanas, dejando solo el tiempo.

- `Revisor_Relq_15min/actualizadores/Actualiza_Cuadro0.py`: la tasa (O2) ya no
  se pide ni se escribe; el paso 2 solo anota en el log el valor que tiene.
  Fuera el campo de tasa, el del mes y el guardado por mes en `config.json`.
  Se corrigió de paso la confirmación, que decía que el script corría Cuadro
  de pagos / Actualiza Rango / la dinámica (lo hace la usuaria a mano).
- Sin `ttk.Progressbar` en: Revisor 15 min, `Actualiza_datos`, `Actualiza_SC_CO`,
  `Actualiza_Pagos_Varios`, `Actualiza_Cuadro1`, `Actualiza_Cuadro0` y
  `ActualizaRemplazos` (15 min). Los mensajes de progreso siguen llegando y
  actualizan el texto de estado; el tiempo sigue corriendo. Convención anotada
  en AGENTS §4. La horaria no se tocó.

No probado con ventana (sin tkinter en el contenedor); `pyflakes` limpio y
`scripts/verificar.sh` en `TODO OK`.

---

## 2026-10-29 — Claude — 15 min: traer maestro, planilla 1 sin ceros con UNICOS, planilla 9 csv y V15

Pedidos de la usuaria y lo hecho (solo `Revisor_Relq_15min/`):
- **«Traer maestro»**: sin avisos cuando la copia no existe; pregunta corta
  solo si reemplaza o borra; sin el «Listo» al final.
- **Planilla 1** (`Actualiza_Cuadro1.py`): no se pegan las filas con RECIBE y
  PAGA en 0; `I9:K` pasa a fórmulas de matriz dinámica (`UNIQUE`, `FILTER`,
  `SUMIF` sobre `I9#`) escritas con `Formula2`, sin vacíos ni empresas con
  total 0. Con los datos reales de 2601 (escritura simulada): 1.084 filas
  (992 de la 4 + 92 de la 8), 772 en 0 fuera, A/G a la 1092, I9:K9 con rangos
  a la 1092 y el resto de I:K vacío.
- **Planilla 9** ahora es `9_Pagos_Retiros_*.csv`: nodo `.csv`, V13 fuera,
  `P9_TOTAL` sobre la J. **V15** compara por suministrador y tipo de pago
  (E, H, J del csv) contra B/C/E de la planilla 1, sin los EDAC
  (`excluir_conceptos` en `pago_por_empresa`). Probado con un csv sintético.

**No probado con Excel real**: `Formula2` y el derrame de I9:K (requiere
Excel 365/2021), y que `Actualiza_Cuadro0.py` siga leyendo bien I9:K con
valores derramados.

---

## 2026-10-29 — Claude — planilla 1: confirmados la carpeta y el tipo de la planilla 8

La usuaria confirmó los dos supuestos de la entrada anterior: la planilla 8
(`8_REMUNERACIÓN_CONTROL_CONTINGENCIAS_*`) está en `00 Entregables`, y su tipo
de pago es `EDAC-BF`. No cambia código: el nodo `a_8_cc` ya la busca ahí y el
tipo se lee de su columna C.

---

## 2026-10-29 — Claude — 15 min: planilla 1 desde las planillas 4 y 8

La usuaria mandó una planilla 4 (`4_REMUNERACIÓN_SC_CO_Y_Pagos_Retiros_2601_rpre`)
y una planilla 1 (`1_CUADROS_PAGO_SSCC_2601_def.xlsm`) reales (no versionadas)
y pidió llenar `01.SSCC_Recurso_Técnico` desde las hojas `PAGO_EMPRESAS_*` de la
4 (tipo en `B1:D1` → B; `A3:D` → `C:F`; apiladas; A y G estiradas; I:K con
fórmula, al largo justo) y, opcionalmente, desde el RESUMEN de la planilla 8
(C tipo, D empresa, E recibe, F paga, G neto), con una ventana chica que deje
elegir 4, 8 o las dos y conserve lo que no se elige.

Lo que se vio en los archivos: 11 hojas `PAGO_EMPRESAS_*` de 111 empresas y una
fila TOTAL al final; la planilla 1 tenía 1.701 filas del formato anterior
(conceptos repetidos, `CPF(-) ID`, `CCA`, `EDAC-BF`, `CO ERNC`), con las filas
en 0 incluidas, y el `4346` fijo solo en esa hoja (F3:G5 e I:K). Se asumió que
la planilla 8 está en `00 Entregables`, como las demás.

- Nuevo `Revisor_Relq_15min/actualizadores/Actualiza_Cuadro1.py` + prueba
  `test_cuadro1.py`; sumado a `test_seccion_config.py`.
- Revisor 15 min: botón en `a_1_cuadros`, nodo `a_8_cc`, traspaso `p4`/`p8`.

**Probado** con la planilla 4 real (1.221 filas en 0,2 s) y con la escritura
simulada sobre los datos y fórmulas reales de la planilla 1: 1.856 filas, A/G
hasta la 1864, I:K de 113 empresas con rangos a la 1864, F3:G5 al mismo largo,
lo de abajo limpio. **No probado con Excel real** (AutoFill, recálculo de I:K,
guardado). Sin la planilla 8 a mano, las filas viejas que no son de la 4
(`CCA`, `CPF(-) ID`…) se conservan como "de la 8": la primera vez conviene
marcar las dos.

Pendientes: confirmar la carpeta de la planilla 8; que EDAC-BF sea su tipo.

---

## 2026-10-28 — Claude — pagos_varios: verificador V12 y botón de detalle

La usuaria pidió que la fila del pagos_varios tenga su verificador y su
detalle: la suma de cada cosa igual a lo que hay en el resumen de cada cosa.

- Revisor 15 min: **V12** sobre `a_pagos_varios` (el id del V12 horario, que
  hacía lo mismo contra el `Ocupar_este.mdb`). Cuatro igualdades: Subastas
  (CPF/CSF/CTF ±) = P3 `RESUMEN!U7`; CRA = P5 `RESUMEN!D7`; CO_ERNC = P6
  `RESUMEN!L7`; REA = P6 `RESUMEN!E7`. Depende de las planillas 3, 5 y 6;
  previas V9, V10, V11. Los botones «Verificar» y «detalle» salen solos al
  tener verificador.
- Valores `PV_SUBASTAS`, `PV_CRA`, `PV_CO_ERNC`, `PV_REA`: `excel_col` sobre
  el csv (columna D filtrada por E, hoja de relleno `(csv)`).
- `revisor/lectores.leer_columna_excel`: un `.csv` se suma con
  `__comun__/csv_columnas.py` (antes iba a openpyxl y después a Excel).

Probado: las cuatro sumas sobre el pagos_varios generado con los datos de
referencia, y V12 en OK / NO CUADRA según el resumen. Sin Excel real.

**Corrección de la entrada anterior** (la bitácora no se edita): la suma de
Subastas del pagos_varios_2609 de referencia es **671.162.121,70**, no
671.161.321,70 (error de suma a mano; este es el que da el Revisor).

---

## 2026-10-28 — Claude — pagos_varios: Subastas sin ×4 (resuelto)

La usuaria confirmó que las Subastas son horarias pero la prorrata es de 15
minutos, así que en la planilla 3 cada hora ya se reparte en sus 4 bloques
(BH = pago de la hora / 4): por eso los 4 bloques de una hora tienen el mismo
pago. El total de Subastas del pagos_varios es igual al del RESUMEN. No hay
nada que corregir; el script copia BH tal cual. Se saca el pendiente.

(Corrección de un número dicho en la conversación, no en esta bitácora: la
suma de Subastas del pagos_varios_2609 de referencia es 671.161.321,70.)

---

## 2026-10-28 — Claude — 15 min: pagos_varios_AAMM.csv en vez del Access de la planilla 9

La usuaria: lo que `Actualiza_Access_P9.py` consolidaba de las planillas 3, 5 y
6 en el Access ahora tiene que salir en un CSV con la estructura de su
`pagos_varios_2609.csv` (adjunto en la conversación, no versionado). Dio las
columnas de cada bloque en 15 min (ver MAPA), sin Central_Empresa, fecha en
una sola forma `DD/MM/AAAA` (el de referencia mezcla dos), salida en
`04 Planilla 9`, roja si no existe pero creable desde su botón.

- Nuevo `Revisor_Relq_15min/actualizadores/Actualiza_Pagos_Varios.py` (+ su
  prueba stdlib `test_pagos_varios.py`, y sumado a `test_seccion_config.py`).
- Revisor 15 min: nodo `a_pagos_varios` con `crea_salida`; `_releer` deja el
  botón activo y `lanzamiento.lanzar_actualizador` acepta destino `None` en
  ese caso. Clave de traspaso `pagos_varios`.

**Validación:** con planillas armadas desde el CSV de referencia (más filas con
pago 0 que se descartan): 40.248 filas, mismos totales por tipo, fecha,
central, tipo y bloque idénticos. Las únicas diferencias estaban en el texto
del pago y eran del Excel de prueba (openpyxl redondea a 15 dígitos al
escribir); el script copia el número tal cual está en el archivo.
**No probado con las planillas reales.**

**Para mirar con la usuaria:** en el de referencia, cada hora de Subastas
aparece en sus 4 bloques con el MISMO pago (8.084 de 8.084 horas). Si el pago
de la planilla 3 es horario, el CSV lleva 4 veces el total de Subastas. El
script copia lo que haya en la columna BH, fila por fila: si eso está mal, se
corrige en la planilla o hay que decidir dividir. Pendiente de confirmar.

---

## 2026-10-28 — Claude — 15 min: "SC y CO" dentro de «Actualizar data» de la planilla 5

La usuaria no quiere el botón aparte de «Actualizar "SC y CO"»: quiere que, al
elegir la planilla 5 en la ventana de `Actualiza_datos.py`, junto con FD y
prorrata estén las opciones de SC y de CO, por separado como hasta ahora.

- `Actualiza_SC_CO.py` (15 min): el trabajo se separó en
  `actualizar_en_libro(app, wb_d, ...)`, que opera sobre un libro ya abierto
  y no recalcula ni guarda. `ejecutar()` (su ventana propia) la llama y sigue
  igual. **No se copió el motor**: hay uno solo.
- `Actualiza_datos.py` (15 min): casillas «Actualizar SC» y «Actualizar CO»
  en la planilla 5, con sus orígenes a la vista; `buscar_reporte_cra()`;
  `ejecutar_actualizacion(..., hacer_sc_co=...)` importa `Actualiza_SC_CO`
  (guardado, con mensaje si falta el archivo) y corre el paso después de FD y
  prorrata, sobre el mismo libro, con un solo guardado al final.
- Revisor 15 min: la fila de la planilla 5 queda con un solo botón
  («Actualizar data»).

**Probado** con un Excel simulado (xlwings falso): planilla 5 con SC + CO
desde rutas de traspaso (2 SC + 5.686 CO del Reporte_CRA real, AA:AC, fórmulas
AD/AF:AG/AI estiradas hasta la última fila, AT intacta, un solo guardado), y
con solo CO (las 2 filas SC del destino se conservan). **No probado con Excel
real.** `scripts/verificar.sh` en `TODO OK`.

---

## 2026-10-23 — Claude — 15 min: fuera 01.a, 02 Costo de Oportunidad y Retiros_h

La usuaria: en 15 minutos ya no se usan la carpeta `01.a Sobrecostos de
Energia`, el `Retiros_h` ni la carpeta `00 Entregables/02 Costo de
Oportunidad`. El `Reporte_CRA_15min_AAMM.csv` va en **`04 Planilla 9`** (no
donde estaba el `Calculo_CO`, como se había supuesto en la entrada anterior).

En `Revisor_Relq_15min/` (la horaria no se tocó):
- Revisor: fuera los nodos `c_sobe`, `a_consolidado`, `a_pago`, `c_ent_co` y
  `a_retiros_parq`; fuera **V7** (era `Pago_Sobrecostos!M5 = 0`) y su valor
  `PAGO_M5`; el nodo `a_reporte_cra` pasa a `04 Planilla 9`. Sin botón ni
  clave de traspaso para lo quitado. Quedan 20 nodos y 8 verificaciones.
- `Actualiza_SC_CO.py`: busca el CSV en `04 Planilla 9`.
- Se borró `actualizadores/Carga_Retiros.py` (con la usuaria) y se sacó de
  `revisor/test_seccion_config.py`.

`scripts/verificar.sh` en `TODO OK`; referencias del Revisor coherentes.

---

## 2026-10-23 — Claude — "SC y CO" de la planilla 5 en 15 minutos

La usuaria pidió adaptar el botón de SC y CO a la metodología que usa el CRA en
`italocarreran/Balance_SSCC` (`Script/cra/hojas_entrada.py`, trazabilidad v5
§6.6). Se revisó ese repositorio y la usuaria confirmó:
- el CO sale de **`Reporte_CRA_15min_AAMM.csv`**, en la misma carpeta donde
  estaba el `Calculo_CO` (`00 Entregables/02 Costo de Oportunidad/`); el
  `Calculo_CO` ya no se usa;
- SC: las 18 prorratas `AW:BN` van en `I:Z` y en `AA:AC` se pega la suma;
- CO: en `AA:AC` se pega la suma CPF, CSF, CTF.
Y mandó una imagen de los encabezados de `SOBRECOSTOS AW:BN`: cada grupo de 6
(ID, Pmax, Real) viene en el orden CPF+, CPF−, CSF+, **CTF+**, CSF−, CTF−.

**Qué se hizo** (solo en `Revisor_Relq_15min/`, la horaria no se tocó):
- `Actualiza_SC_CO.py`: C:G con la Clave_Bloque en F (`DIA & "#" & bloque`;
  para SC con el `*96` del Excel), I:Z y AA:AC según lo de arriba; sumas con
  las mismas columnas que las fórmulas AA:AC del libro; fórmulas a estirar
  `AD`, `AF:AG`, `AI`, con un control que avisa si la fila 9 no calza. Avisos
  de mes mezclado, duplicados (control AI) y bloques fuera de 1..96.
- Nuevo `__comun__/csv_columnas.py` (+ prueba): lector de CSV por letra/fila.
- Revisor 15 min: nodo `a_calc_co` → `a_reporte_cra` (`.csv`), traspaso
  `reporte_cra`, V10 contra el CSV, `suma_fila` sobre `AA:AC`,
  `formulas_cubren` sobre `AD`, `AF:AG`, `AI`; V14 depende del CSV en vez del
  `Calculo_CO`. Como cambió la definición, V10 y V14 se descartan solas y hay
  que volver a verificarlas.

**Para Balance_SSCC (no se tocó, no tenemos escritura):** su
`SUMAS_SOBRECOSTOS` en `Script/cra/parametros.py` suma CSF(−) = AZ+BF+BL y
CTF(+) = BA+BG+BM, pero según los encabezados AZ/BF/BL son **CTF(+)** y
BA/BG/BM son **CSF(−)**: ahí CSF(−) y CTF(+) están cruzados. El CPF da igual;
en el CRA del Balance el CSF y el CTF por fila salen intercambiados en esa
parte. Avisarle a la usuaria para que lo corrija en ese repositorio.

**Verificación:** con el `Reporte_CRA_15min_2512.csv` real (copiado del
Balance): 5.686 filas de embalse y las mismas 13 centrales sin filas que
reporta el Balance; V10 (bloque CO y centrales del origen) en OK contra un
destino simulado. SC probado con una hoja simulada: sumas 45/60/66 con 1..18
en I:Z, Clave_Bloque `1#38` y `2#5`. `scripts/verificar.sh` en `TODO OK`.
**No probado con Excel real** (xlwings: escritura, AutoFill, control de fórmulas).

Pendiente: probarlo en Windows; el cambio de hora en la Clave_Bloque del SC.

---

## 2026-10-23 — Claude — prorrata 15 min: la hoja de origen es "Prorrata 15min"

La usuaria confirmó el formato del Prorrata_Retiros de 15 minutos: lo único
que cambia respecto del horario es el **nombre de la hoja de origen**
(`Prorrata 15min`, antes `PRORRATA_HORARIA_TABULAR`) y el largo. Las columnas
siguen siendo A bloque / B suministrador / C prorrata, desde la fila 2.

- `Actualiza_datos.py` (15 min): `PRORRATA_CONFIG["hoja_origen"] =
  "Prorrata 15min"`. `_hoja_prorrata_origen` busca el nombre exacto y, si no,
  comparando con `_texto.clave` (sin tildes, espacios ni guiones bajos, sin
  mayúsculas). Se sacó el respaldo especulativo "PRORRATA + TABULAR", que no
  habría encontrado esta hoja.
- Revisor 15 min: V9, V10 y V11 (`prorrata_al_dia`) leen el origen de
  `Prorrata 15min`. Al cambiar la definición, sus resultados guardados se
  descartan solos y hay que volver a verificarlas.
- Probado con libro simulado: `Prorrata 15min`, `PRORRATA_15MIN` y
  `prorrata 15 min` se encuentran; un archivo horario (`PRORRATA_HORARIA_TABULAR`)
  corta con un mensaje que lista las hojas. 2976 bloques pegados, borrado
  `B8:EC2984`. **No probado con Excel real.**

Con esto se cierra la duda de formato del pendiente de la prorrata; falta la
prueba real.

---

## 2026-10-22 — Claude — FD de las planillas 5 y 6 (15 min): sin cambios

La usuaria confirmó que el FD de las planillas 5 y 6 funciona bien con los
mapeos de siempre (`MAPEO_P5_FD`, `MAPEO_P6_FD`): no se corrieron como la 3.
No se tocó código. Queda por ver el Cálculo SSCC, cuando llegue a ese paso.

---

## 2026-10-22 — Claude — FD de la planilla 3 (15 min): el pegado empieza en la F

En la planilla 3 de 15 minutos las hojas de FD se corrieron una columna. La
usuaria dio la forma de cada una:

- `CPF_FD`: A:D fórmula · E "CPF" · **F:N se pega** (antes D:L) · P:R fórmula
- `CSF_FD`: A:B fórmula · C "CSF" · D:E fórmula · **F:L se pega** (antes E:K) · N:O y Q:Y fórmula
- `CTF_FD`: A:B fórmula · C "CTF" · D:E fórmula · **F:M se pega** (antes E:L) · O:Q y S:Z fórmula

Se cambió solo `MAPEO_P3_FD` de `Revisor_Relq_15min/actualizadores/Actualiza_datos.py`
(destino, columna de detección y columnas de fórmula). El origen
`SSCC_Desempeno` se lee igual (comprobado: los anchos de origen y destino
coinciden, 9/7/8). En estos mapeos las columnas de fórmula **solo se limpian
abajo, no se extienden** (no tienen `ajustar_formulas`); el rótulo fijo se
sumó a ese grupo. La horaria no se tocó.

Pendiente: no probado con Excel. La usuaria todavía no sabe si las planillas
5 y 6 (y el Cálculo SSCC) cambiaron igual.

---

## 2026-10-22 — Claude — la versión 15 minutos se muda a este repositorio

La reliquidación pasa a calcular algunas cosas en bloques de 15 minutos. El
trabajo empezó en un repositorio aparte, `italocarreran/Revisor_Reliq_15min`
(un clon de este en el commit `539bf7a`; se comprobó archivo por archivo que
no había divergencias). La usuaria prefirió **un solo repositorio**: así hay
un solo `__comun__/` y cualquier chat, sea de horario o de 15 minutos, ve todo.

- `Revisor_Relq/` del otro repositorio entró tal cual como
  **`Revisor_Relq_15min/`**. `Revisor_Relq/` (horario) no se tocó.
- `__comun__/` no cambió: en el otro repositorio había quedado idéntico al
  de acá a propósito.
- `generar_interfaces.py`: recorre también `Revisor_Relq_15min/`, y la tabla
  de constantes repetidas se arma **dentro de cada versión** (`VERSIONES`),
  para que cada par horario/15 min no la llene de ruido. Sin la carpeta nueva,
  la tabla sale idéntica a la de antes (comprobado con `diff`).
- MAPA, AGENTS y README con la sección de la versión 15 minutos.
- `scripts/verificar.sh` en `TODO OK`: corren las pruebas de las dos versiones.

Las tres entradas de abajo, del mismo día, se copiaron del otro repositorio
para no perder el historial. **Donde dicen `Revisor_Relq/`, acá es
`Revisor_Relq_15min/`**; y lo que cuentan de los comparadores y de
`__comun__/comparadores.py` quedó en ese repositorio (los de acá no se tocaron).
El otro repositorio queda con una nota que dice que se mudó.

---

## 2026-10-22 — Claude — la versión 15 minutos convive con la horaria

La usuaria quiere una sola raíz para los dos modos: el mismo `__comun__/`,
`__config__/` y `00_Salidas/`, con las dos carpetas de Revisor lado a lado.
Confirmó que **un mismo mes nunca se reliquida en los dos modos**, así que las
carpetas por mes (`__config__/AAAA/MM Mes`, `00_Salidas/AAAA/MM Mes`) no
chocan y no se separaron.

Lo que sí chocaba era lo global de `config.json`: `carpeta_base`,
`ultimo_mes`, `carpeta_reliq`, las rutas recordadas y `_valores` (las celdas
de «Configurar valores…»). Ahora los seis scripts de esta versión (Revisor,
`Actualiza_datos`, `Actualiza_Cuadro0`, `Actualiza_SC_CO`, `Carga_Retiros` y
`ActualizaRemplazos`, este último en su `reemplazos_reuc.json`) leen y
escriben **solo dentro de la clave `"modo_15min"`**, que tiene la misma forma
que el archivo entero. Los mutadores existentes (por ejemplo la tasa por mes
de `Actualiza_Cuadro0`) no cambiaron: reciben la sección como si fuera el
archivo. Si la sección existe y no es un dict, no se escribe.

No se tocó `__comun__/`: así sirve la copia que tenga la usuaria. Por lo mismo
se **revirtió** el cambio de `__comun__/comparadores.py` (`hallar_revisor`
buscando `_15min`), que además no lo llamaba nadie: `__comun__/` queda
idéntico al del commit inicial, o sea al del repositorio horario.

La primera vez que se abra cada script de esta versión arranca sin rutas
recordadas (la sección está vacía): no hereda las de la horaria, a propósito.

Pruebas: `revisor/test_seccion_config.py` (nueva, 5 casos) saca las funciones
de cada script con `ast` y las corre contra un config temporal con el
`__comun__/config.py` real: misma sección en los seis, ningún `_cfg.leer(` ni
`_cfg.guardar(` directo, lo de la horaria y de otros equipos queda intacto,
`_valores` del Revisor va dentro de la sección y una sección rota no se pisa.
`scripts/verificar.sh` en `TODO OK`.

---

## 2026-10-22 — Claude — prorrata de las planillas 3, 5 y 6 a 15 minutos

La usuaria va a migrar de a poco, actualizador por actualizador, a medida que
los necesite. Primero las planillas 3, 5 y 6: el FD se mantiene igual y la
prorrata pasa a ser de 15 minutos (antes 744 filas máximas, una por hora;
ahora 4 por hora, hasta 2976).

En `Actualiza_datos.py` (`aplicar_prorrata`):
- El pivote no cambió: agrupa por lo que traiga la columna A del origen, sea
  hora o bloque.
- El borrado ya no es el `B8:EC756` fijo: va hasta la fila más larga entre la
  matriz vieja (columna B corrida desde la 9) y la nueva. Columnas siguen
  `B:EC` para no tocar los bloques de montos de la derecha (planillas 5 y 6).
- Control del largo: ≤ 745 filas avisa que parece horario (pega igual); más de
  `MAX_FILAS_PRORRATA` (2980) corta.
- Origen leído hasta el `used_range` y no hasta la fila 1.048.576.
- Si no existe `PRORRATA_HORARIA_TABULAR`, usa la única hoja con PRORRATA y
  TABULAR en el nombre; con varias candidatas corta.

Probado con un libro simulado (2976 bloques sobre una planilla con la matriz
horaria vieja): borra `B8:EC2984`, pega 2977 filas y deja intacta una columna
más allá de EC. **No probado con Excel real.**

V9/V10/V11 (`prorrata_al_dia`) no se tocaron: comparan sumas por
suministrador y no dependen del largo. Siguen leyendo la hoja
`PRORRATA_HORARIA_TABULAR` del origen por nombre: si el archivo de 15
minutos la llama distinto, hay que cambiarla también en el Revisor.

Pendiente: confirmar con la usuaria el formato real del Prorrata_Retiros de
15 minutos (nombre de hoja, que la columna A sea un bloque único y no
fecha + hora + cuarto en varias columnas, y si el rótulo de `B8` debe seguir
siendo "Hora"). Las fórmulas de las planillas que leen `PRORRATA_RETIROS`
tienen que alcanzar las ~2976 filas: eso es del Excel, no del script.

---

## 2026-10-22 — Claude — modo 15 minutos: se quita lo que ya no existe

Este repositorio viene del de la reliquidación horaria. En el modo nuevo
algunas cosas pasan a calcularse en bloques de 15 minutos. La usuaria pidió,
como primer paso y dejando de lado los comparadores, sacar del Revisor y de los
actualizadores todo lo que ya no existe: **detalles diarios, CCA, consolidado
tabulado y los Access**, y renombrar el script principal.

**Revisor** (`Revisor_Relq/Revisor_Reliquidacion.py` →
`Revisor_Reliquidacion_15min.py`, con `git mv`):
- Árbol: de 36 a 25 nodos. Fuera los cinco `Detalles diarios/`, la carpeta
  `03 Costo de Combustible Adicional/` con su `Consolidado_CCA`, el `02
  Consolidado_Tabulado` y los tres `.mdb` (`03b ENTRADA_SOB_SSCC`, `03b
  ENTRADA_SOB`, `Ocupar_este_para_Reliquidacion`).
- Verificaciones: de 14 a 9. Fuera **V4, V5, V6, V12 y V17**. Recortadas:
  V7 (solo `M5 = 0`), V8 (sin `EE6 = SCAGC` del tabulado; ya no cuelga de V17),
  V13 (sin la suma del `Ocupar_este.mdb`; ahora depende de las planillas 3/5/6
  y de V9/V10/V11, que es de donde salía ese `.mdb`), V14 (sin la suma del
  `03b ENTRADA_SOB_SSCC.mdb`; ahora depende de Cálculo SSCC + Cálculo CO y de
  V8, que es lo que antes le llegaba vía V4). Como cambió su definición, la
  firma de V7/V8/V13/V14 cambia y los resultados guardados de esos cuatro se
  descartan solos la primera vez: hay que volver a verificarlos.
- VALORES: fuera los totales del tabulado, CCA, Consolidado_AAMM vs tabulado,
  `SSCC_EE6`, `PAGO_L5` y los tres `MDB_*`. Quedaron sin uso `TOTAL_SSCC` y
  `TOTAL_CO` (solo los usaba V4) y también se sacaron.
- Código: fuera el tipo de nodo `diarios` (`_actualizar_diarios`,
  `_ver_detalle`, el botón «detalle» de carpeta, la rama de diarios de
  `plan_traer_maestro`, que pierde dos argumentos, y el segundo intento de
  `detectar_aamm` por fechas AAAAMMDD), el tipo de valor `mdb` (wrappers,
  `huella_spec`, el diálogo «Configurar valores» con tablas/WHERE) y la
  constante `TOL_SOBRECOSTO_FILA`. `ACTUALIZADORES` y `CLAVES_TRASPASO` sin los
  nodos que ya no existen.
- `revisor/`: `lectores.py` sin la sección Access (`conexion_mdb`,
  `listar_tablas_mdb`, `obtener_tablas_columnas`, `desglose_por_tipo`,
  `leer_valor_mdb` y la rama `mdb` de `obtener_valor`); `verificaciones.py`
  sin `centrales_sin_dueno` ni `sobrecosto_por_fila`; `archivos.py` sin
  `listar_diarios` (y su prueba); `lanzamiento.py` ya no deja la clave `mdb`
  en `config.json` al lanzar (la que ya esté ahí queda, no se borran claves).

**Actualizadores:** se borraron `Actualiza_Data_Access.py`,
`Actualiza_Energia.py`, `Actualiza_Access_P9.py` y `Prorratear.py` (todos leían
o escribían Access, o salían del tabulado). `Actualiza_datos.py` perdió el
"Traer Consolidado" de sc: `MAPEO_SOBRECOSTOS_CONSOLIDADO`, `buscar_consolidado`,
la etiqueta de origen y el casillero (`hacer_fila_planilla` acepta ahora
`nombre_otro=None` para no dibujarlo). `Carga_Retiros.py` se dejó: escribe en
SQL Server, no en Access; ver pendiente sobre si sigue haciendo falta.

**Rename:** los que buscan el Revisor por su archivo (`__comun__/comparadores.py`
y los dos comparadores) buscan ahora `Revisor_Reliquidacion_15min.py`. Es lo
único que se tocó de los comparadores. El `ORIGEN` del traspaso sigue siendo
`"Revisor_Reliquidacion"`: es el contrato, no el nombre del archivo.

**Pruebas:** `scripts/verificar.sh` en `TODO OK`. `test_modulos_fase4.py`
apuntaba al nombre viejo y usaba `lectores.conexion_mdb` como muestra; ahora
usa `lectores.obtener_valor`, y el mínimo de wrappers bajó de 10 a 7 (se fueron
los 5 de Access). Además, una prueba de humo importando el Revisor con tkinter
simulado: carga, 25 nodos, 9 verificaciones, todas las referencias entre
VALORES/VERIFICADORES/NODOS/ACTUALIZADORES resuelven, `detectar_aamm` y
`plan_traer_maestro` responden. **No se probó la ventana** (sin tkinter en el
contenedor) ni contra un mes real.

**Pendiente:** ver "Migración a 15 minutos" y "Comparadores en modo horario"
en Pendientes abiertos. `docs/ESTRUCTURA_CASO_RELIQUIDACION.md` sigue
describiendo el modo horario (anotado en `MAPA.md`).

---

## 2026-10-01 — Claude — el comparador de etapas deja registro en archivo

Al consolidar un mes la usuaria vio los avisos de `read_sql` y **la ventana se
cerró sola**, sin que alcanzara a leer el log. Un aviso no cierra nada, y los
errores de Python en el hilo de consolidación ya se capturan y se muestran en
el log. Si la ventana se cerró, lo más probable es que el proceso se haya
caído en código nativo (driver ODBC de Access, pyarrow o duckdb), y eso no
deja ninguna traza. **La causa sigue sin conocerse.**

Para poder verla la próxima vez, `Comparador_Etapas.py` ahora escribe
`__config__/_comparador_etapas.log`, que se rota a `.1` al pasar los 2 MB:
- cada línea del log de la ventana (`App.log`), con la hora;
- `faulthandler` con la pila de todos los hilos si el proceso se cae en código
  nativo;
- `threading.excepthook`, `sys.excepthook` y `report_callback_exception` de Tk.

Pendiente: que la usuaria vuelva a consolidar el mes y mande el final de
ese archivo. Con eso se ve en qué paso murió (lectura del .mdb, escritura del
parquet o armado de la vista).

---

## 2026-10-01 — Claude — se silencia el aviso de pandas al consolidar en el comparador de etapas

La usuaria vio, al consolidar un mes en `Comparadores/Comparador_Etapas.py`,
cuatro `UserWarning: pandas only supports SQLAlchemy connectable ...` (líneas
de `pd.read_sql` en `leer_sobrecostos` y `leer_centrales`). **No era un error:**
pandas avisa cada vez que recibe una conexión pyodbc cruda, pero la lectura
contra Access funciona igual. Pasar a SQLAlchemy no conviene: no hay un
dialecto Access confiable.

Se agregó un `warnings.filterwarnings` que ignora **solo ese mensaje** (no los
`UserWarning` en general), junto a los cargadores perezosos. No cambia lo que
se lee ni cómo. `Prorratear.py` y `Carga_Retiros.py` también usan `read_sql`
con pyodbc y darían el mismo aviso; no se tocaron porque no lo reportó.

Pendiente: nada. Si el consolidado de ese mes sí falló por otra causa, el
aviso no lo explica — habría que ver el resto del log.

---

## 2026-09-08 — Claude — los comparadores dejan de tocar el disco al pintar

La usuaria: correr el actualizador del consolidado tabulado va bien, pero
**marcar un mes en su casilla tardaba lo mismo que la corrida entera**, y
examinar una ruta también. No era el motor: era la ventana.

**Qué pasaba.** `pintar()` se llama en cada click y le preguntaba al disco cada
vez. En el tabulado: un `is_file()` por mes y etapa contra el NAS (36 viajes),
más el esquema de cada parquet (`pq.read_schema`, 36 aperturas), más la vista.
En el de etapas eran más de cien, porque `estado_mes()` volvía a recorrer las
tres etapas que `estado_etapa()` acababa de mirar. Y `refrescar(solo=mes)` —lo
que corre al examinar una ruta— hacía `limpiar_cache()` y después repintaba los
doce meses, así que rehacía por red el trabajo de los once que no habían
cambiado.

**Qué se hizo.**

- `instantanea_mes(est, aamm, rutas)` en los dos comparadores: calcula de una
  vez lo que la ventana necesita saber del disco (estado por etapa, si el
  archivo está, si hay vista). Corre **siempre en el hilo de fondo**, junto a la
  búsqueda de archivos, y queda en `self.instant`. `pintar()` ahora solo mueve
  widgets: no toca el disco ni una vez. Marcar una casilla o expandir un mes es
  instantáneo, y examinar una ruta cuesta el mes que se examinó, no los doce.
- `refrescar_instantaneas(meses=None)` la rehace cuando el estado del mes cambia
  de verdad (consolidar, rearmar vista, exportar). Se llama desde `lanzar()` y
  desde el bucle de `consolidar()`, ambos en el hilo de fondo.
- `estado_mes()` del comparador de etapas ahora recibe los tres estados ya
  calculados en vez de recalcularlos: era el que duplicaba las consultas.
- `__comun__/comparadores.py` suma `CachePorArchivo`, que recuerda un cálculo
  caro por archivo mientras el archivo no cambie (firma = mtime + tamaño). El
  tabulado la usa para el esquema de los parquet. No hay que invalidarla a mano:
  reescribir el parquet al consolidar cambia la firma sola.

**Se sacó el tema claro/oscuro**, a pedido de la usuaria ("feo y fome pero
tiene que funcionar bien"). `_tema.pintar_tk()` recorría recursivamente el árbol
de widgets con dos `cget` por widget, y se llamaba al final de cada
`construir_filas()`, o sea en cada refresco completo. Se borró
`__comun__/tema.py` y su prueba, y los colores volvieron al dict fijo con los
valores históricos. La clave `tema` puede quedar en `config.json`: nadie la lee,
y borrar claves ajenas no se hace.

**Pruebas.** `Comparadores/test_ventana_sin_disco.py` (nueva) lee los dos
comparadores con `ast` —importarlos exige pandas y pyarrow, que no están en los
contenedores— y falla si `pintar()` vuelve a llamar a `is_file`, `exists`,
`estado_etapa`, `datos_completos` y compañía, si deja de leer `self.instant`, si
`refrescar()` o `lanzar()` dejan de rehacer la instantánea, o si reaparece algo
del tema. Tres pruebas nuevas de `CachePorArchivo` en
`__comun__/test_comparadores.py`. `scripts/verificar.sh` en `TODO OK`.

**Qué queda pendiente.** Nada de esto se pudo correr contra el NAS ni con
ventana: no hay tkinter, pandas ni pyarrow en este contenedor. La verificación
fue estática más una simulación de `instantanea_mes()` + `pintar()` con widgets
falsos, que da los mismos colores y textos que antes. **Falta probarlo en el PC
con un año real:** que los colores de los meses sean los de siempre, que después
de consolidar un mes el chip cambie solo, y confirmar que marcar la casilla y
examinar una ruta ahora son inmediatos.

---

## 2026-09-08 — Claude — el REUC recuerda el correo (la clave no, nunca)

Tercer pedido de la usuaria en la misma sesión: al apretar **"Actualizar data
REUC"** se abre un navegador limpio, sin perfil ni cookies, así que el correo
había que escribirlo entero cada vez y el autocompletar del navegador no existe.
Ahora el correo se recuerda y se escribe solo en el campo del login.

- Campo **"Correo REUC"** en la ventana, al lado del botón. Se guarda en
  `reemplazos_reuc.json` con la clave `correo_reuc`, indexado por PC+usuario
  como el resto (`__comun__/config.py`). Se guarda al salir del campo, con Enter
  y al apretar el botón; a medio escribir no se guarda ni molesta con un cartel,
  porque el foco se pierde muchas veces mientras se usa la ventana.
- `descargar_reuc()` recibe `correo=` y lo escribe apenas aparece el campo.
  Reintenta **en cada página** (el acceso unificado redirige un par de veces y
  el campo puede aparecer recién en la última) y **nunca pisa** lo que la
  persona empezó a escribir. Después de escribirlo manda un Tab, así queda el
  cursor en la clave.
- Si el correo lo escribe ella —la primera vez, o si lo cambió— se lee del
  propio campo mientras se espera el login y se avisa por
  `al_detectar_correo(...)`, que en la ventana viaja por la cola (leer o
  escribir una variable de tkinter desde el hilo del navegador no se hace) y se
  guarda. O sea: la primera vez se escribe a mano una sola vez y queda.
- El campo del login no es nuestro y puede cambiar, así que no se depende de un
  solo selector: `SELECTORES_CORREO` prueba nueve y usa el primero **visible**.
  Cualquier excepción de Playwright ahí adentro se ignora: si no se pudo
  escribir el correo, se sigue igual, que es lo que hacía antes.
- **La clave nunca se guarda ni pasa por el script**, y el navegador se sigue
  abriendo sin perfil ni cookies persistidas. Lo único que se recuerda es el
  correo. Está dicho en la ventana, en el log y en el docstring.

`test_auxiliares.py` pasó a llamarse **`test_actualiza_remplazos.py`**, porque
ya no prueba solo la carpeta: son 16 casos (los 7 de la carpeta + 9 del correo),
con un `<input>` y una página de mentira, así que corre sin Playwright ni
navegador.

**Probado:** `bash scripts/verificar.sh` en verde. Lo que **no** se pudo probar
acá es lo único que importa de verdad: que los selectores le peguen al campo
real del acceso unificado. Eso hay que verlo en Windows, con el navegador
abierto: si el correo no aparece escrito, hay que mirar el `name`/`id` real del
input y agregarlo a `SELECTORES_CORREO`.

---

## 2026-09-08 — Claude — los auxiliares del REUC se mudan a `__config__`

Segundo pedido de la usuaria en la misma sesión. `ActualizaRemplazos.py` tenía
su carpeta de insumos **al lado del `.py`** (`Reemplazos REUC/Auxiliares/`), que
era el último rincón donde quedaban datos intermedios fuera de `__config__`.
Ahora es **`__config__/Auxiliares REUC/`**, con el nombre completo para que se
entienda de quién es cuando esté al lado del resto.

- `CARPETA_AUXILIARES` cuelga de `DIR_CONFIG` (la misma raíz de la que ya salía
  `reemplazos_reuc.json`); el nombre está en `NOMBRE_AUXILIARES` y se usa
  también en el botón "Usar Auxiliares REUC (default)" y en los avisos del log,
  para no tener el texto suelto en cinco lugares.
- La carpeta vieja queda como `CARPETA_AUXILIARES_LEGADO`: **no se lee ni se
  escribe ahí nunca más**, solo se mira. `pendientes_en_legado()` lista lo que
  quedó (`datos_reuc*.xlsx`, `Reemplazos forzados*.xlsx`, ignorando los `~$`) y
  `avisar_legado()` lo dice en el log al abrir la ventana, al procesar y cuando
  un archivo no aparece en ninguna de las dos. Mismo criterio que el resto de
  `__config__` y que las carpetas planas de `__comun__/salidas.py`: se detecta
  para avisar, nunca se reutiliza ni se migra solo.
- Lo único que sí se corrige solo es un texto: `carpeta_datos_guardada()` cambia
  la ruta del config si apuntaba a la carpeta vieja, para que la persona no
  tenga que volver a elegirla a mano.

**Probado:** `bash scripts/verificar.sh` en verde, con un test nuevo
(`Revisor_Relq/Reemplazos REUC/test_auxiliares.py`, 7 casos) que cubre dónde
queda la carpeta de verdad, que se cree sola, el aviso del legado sin mover
nada, la corrección de la ruta del config y el respaldo de
`buscar_archivo_con_respaldo`. El test carga el `.py` a mano con
pandas/xlwings/tkinter simulados, así que corre igual en un contenedor sin esas
librerías (en el PC de la usuaria usa las reales, porque solo simula lo que
falta).

**Pendiente:** la usuaria tiene que **mover a mano** el contenido de
`Reemplazos REUC/Auxiliares/` a `__config__/Auxiliares REUC/`. Hasta que lo
haga, el script va a decir en el log exactamente qué archivos quedaron y dónde
los espera. Anotado también en "Pendientes abiertos".

---

## 2026-09-08 — Claude — fecha y hora del día en el comparador tabulado

La usuaria pidió que el Excel del **Comparador_Tabulado** no muestre solo la
hora mensual: cada fila ahora lleva **`Fecha`** y **`Hora Dia`** al lado de
**`Hora Mensual`** (columnas C, D y E, las tres inmovilizadas junto a Central y
Tipo). La hora mensual sigue siendo la que aparea las etapas entre sí; las otras
dos son para ubicar la diferencia en el calendario sin contar horas a mano.

Qué se tocó, todo en `Comparadores/Comparador_Tabulado.py`:

- `leer_consolidado_tabulado` ahora devuelve `fecha` (como `date`, sin hora)
  además de `dia` y `hora_dia`. Las filas con fecha inválida se siguen
  descartando igual, solo que el filtro se hace sobre la fecha convertida una
  sola vez en vez de dos.
- El parquet por etapa pasó a tener columnas fijas en `COLUMNAS_DATOS` e
  incluye `fecha` y `hora_dia`.
- `construir_vista` arrastra las dos columnas nuevas (`MIN(fecha)` y
  `MIN(hora_dia)` por `central/tipo/hora_mes`, que dentro de un mes es un solo
  valor) y `COLUMNAS_VISTA` / `CAB` las exponen.
- **Compatibilidad:** un parquet escrito por la versión anterior no tiene esas
  columnas y haría reventar la vista. `datos_completos()` lo detecta y
  `estado_etapa()` lo devuelve como **desactualizado**, así que la etapa se
  reconsolida sola con "Consolidar pendientes" — no hay que borrar nada a mano,
  pero la primera corrida después de este cambio va a reconsolidar los 12 meses.
- Los índices de columna que estaban escritos a mano en los dos escritores de
  Excel (xlsxwriter y openpyxl) ahora salen de `COLUMNAS_VISTA` (`I_FECHA`,
  `I_HORA_MES`, `I_DETALLE`, `I_DIFERENCIAS`, `I_BANDERAS`). De paso quedó
  arreglado un desfase viejo: el pintado del `Detalle` apuntaba a la columna
  22, que era `Formula no calza`, así que la celda del detalle nunca se
  pintaba naranja.
- La `Fecha` se escribe como fecha real con formato `dd-mm-yyyy` (no texto) y
  las dos columnas de hora quedan como enteros, sin los `,00` que traía el
  formato numérico general.

**Probado:** `bash scripts/verificar.sh` en verde, y una prueba de punta a punta
hecha aparte (fuera del repo, porque necesita pandas/pyarrow/duckdb, que este
entorno no trae de fábrica): tres consolidados tabulados falsos de 2 días → los
tres parquet → la vista → el Excel por los dos caminos (desde cero y
preservando una hoja ajena). Se verificó el encabezado, que la fila 2 traiga
`2025-01-01 / 1 / 1`, que la última fila traiga `2025-01-02 / 24 / 48`, y que un
parquet de la versión vieja quede como desactualizado.

**Pendiente:** verlo en Windows con un mes real — ancho de las columnas nuevas y
que Excel muestre la fecha con el formato local.

---

## 2026-09-07 — Claude — un ayudante que se mudó y su llamador que se quedó

Segundo hallazgo de la corrida en Windows. En el log del Revisor:

```
1_CUADROS_PAGO  suma C17:C25  <-  RESUMEN!C17:C25
    · openpyxl no pudo leer (name '_suma_rango_openpyxl' is not defined);
      reintentando con Excel...
      = 400.338.715,23
```

**No era un número mal calculado.** El total salía bien — por eso el error se
veía como una línea más del log y no como una falla. Lo que estaba roto era el
**camino rápido**: `_suma_rango_openpyxl` se mudó a `revisor/lectores.py` al
completar la Fase 4, pero `leer_valor_excel` se quedó en el punto de entrada y
lo sigue usando, y el import de `revisor.lectores` no lo trae por ser privado.
Como el uso está dentro de un `try/except`, el `NameError` se tragaba y caía al
reintento por COM.

**Por qué importa igual:** ese camino existe para no levantar Excel en la unidad
de red T:, donde cada archivo cuesta minutos (está en las convenciones de
`AGENTS.md`). Con esto, **cada rango que se lee abría Excel**. Resultado
correcto, proceso mucho más lento.

**Arreglo:** el punto de entrada importa `_suma_rango_openpyxl` junto a los
demás nombres de `lectores`, con un comentario de por qué un nombre privado
cruza el límite del módulo.

**Por qué no lo cacé.** En la revisión del cierre comprobé que los tres módulos
resolvieran los nombres que reciben inyectados — pero no la dirección inversa:
que el punto de entrada siguiera resolviendo los suyos después de la mudanza. Es
el mismo error de encuadre que con los wrappers: miré el código que se movía y
no el que quedaba. Van dos veces; queda como trampa en `AGENTS.md`.

**Prueba nueva** en `test_modulos_fase4.py`: recorre por AST todos los nombres
que usa `Revisor_Reliquidacion.py` y falla si alguno no está definido ni
importado. Comprobado que falla al quitar el import y que pasa con él. Se
verificó además que los tres módulos siguen sin nombres sin resolver.

**Pendiente:** quedan del checklist las V4…V17 contra los valores de antes, que
el actualizador lanzado reciba su JSON, y el reúso del caché entre corridas.

---

## 2026-09-07 — Claude — la corrida en Windows encontró dos wrappers rotos

La usuaria probó el Revisor ya partido y avisó: **el botón "Prorratear" abría la
ventana de Actualiza_Data_Access.** Es una regresión real de la Fase 4, y de las
que no avisan.

**Causa.** Al extraer los motores, los métodos que quedaron delegando repetían
el valor por omisión en vez de reenviar el argumento:

```
def _lanzar_actualizador(self, nid, indice=0):
    return _lanzamiento.lanzar_actualizador(self, nid, indice=0)   # <- indice
def _armar_traspaso(self, aamm, planilla, nid=None):
    return _lanzamiento.armar_traspaso(self, aamm, planilla, nid=None)  # <- nid
```

El botón sí manda bien su índice (`command=lambda i=nodo["id"], j=k: ...`); se
perdía una capa más abajo.

**Era más ancho de lo que se vio.** No es solo Prorratear: el **segundo botón de
las cinco filas que tienen dos** lanzaba el script de la primera.

| Fila | Segundo botón | Lanzaba en realidad |
|---|---|---|
| `a_ocupar` | Prorratear | Actualiza_Access_P9 |
| `a_5_p9` | Actualizar "SC y CO" | Actualiza_datos |
| `a_mdb_sscc` | Prorratear | Actualiza_Data_Access |
| `a_mdb_sob` | Prorratear | Actualiza_Energia |
| `a_0_cuadros` | Actualizar cuadro 0 | ActualizaRemplazos |

**El segundo, más silencioso.** `_armar_traspaso` perdiendo `nid` dejaba el JSON
sin `nodo`, `ruta_nodo` ni `clave_nodo`. Nada falla: el actualizador arranca y
tiene que adivinar desde qué fila lo llamaron — exactamente el caso que
`AGENTS.md` documenta para Prorratear, que cuelga de los tres `.mdb`.

**Por qué no lo cacé en la revisión anterior.** Comparé por AST las funciones
*movidas* y salieron idénticas, y probé `armar_traspaso` llamando al módulo
directo. Los wrappers de dos líneas que quedaron en el punto de entrada no
entraron en ninguna de las dos comprobaciones. La lección: al extraer, el
riesgo no está solo en el código que se mueve sino en el pegamento que queda.

**Arreglo:** los dos wrappers reenvían (`indice=indice`, `nid=nid`), con un
comentario que explica por qué. Verificado en caliente: los 10 botones de las
cinco filas dobles lanzan ahora el script que dice su texto, y el traspaso
vuelve a llevar `nodo`/`clave_nodo`/`ruta_nodo` cuando corresponde.

**Prueba que cubre toda la clase**, no solo estos dos: `test_modulos_fase4.py`
recorre por AST *todos* los wrappers que delegan en `revisor/*.py` y falla si
alguno no reenvía un argumento. Comprobado que falla con cada uno de los dos
bugs reintroducido por separado, y que pasa con los dos arreglados. (Al
agregarla quedó primero debajo de `unittest.main()` y no corría; se detectó
justamente por exigirle que fallara.)

**Pendiente:** repetir en Windows los otros puntos del checklist — que las
V4…V17 den lo mismo que antes, que el actualizador lanzado reciba su JSON y que
el caché de valores se reuse entre corridas.

---

## 2026-09-07 — Claude — revisa el cierre de la Fase 4: sin correcciones

Revisión de `codex/ejecutar-script-de-sincronizacion` (el commit que completa la
extracción: `verificaciones.py`, `lanzamiento.py` y la parte MDB de
`lectores.py`; 2.048 líneas menos en el punto de entrada). **Segunda vez
seguida sin nada que corregir.**

**Es un movimiento puro, comprobado por AST, no leyendo el diff:**

- `_comprobar` → `verificaciones.comprobar`: las **21 ramas** de tipo de
  verificación son idénticas árbol contra árbol. La única diferencia en todo el
  cuerpo es la sangría de un docstring dentro de `pertenencia`, por el
  desangrado de método a función. Sin efecto.
- Las 11 funciones movidas a `lanzamiento.py` y a la parte MDB de
  `lectores.py`: idénticas (salvo esa misma sangría de docstrings).
- Los **97 nombres de nivel superior** que el Revisor tenía siguen accesibles.
  `NODOS`=36, `VERIFICADORES`=14 (V4…V17), `CENTRALES_EMBALSE`=27, tolerancias
  y umbrales intactos.

**El mecanismo nuevo — `configurar(globals())` — está bien armado.** Es el punto
que más riesgo tenía, porque copia un *snapshot* del espacio del Revisor: todo
lo que se definiera DESPUÉS de esa llamada quedaría fuera y reventaría con un
`NameError` recién al correr esa verificación. Comprobado:

- los **49 nombres** que los tres módulos toman inyectados están todos definidos
  ANTES de la llamada a `configurar` (línea 2061); ninguno llega tarde y ninguno
  falta;
- **ninguno se reasigna después**, ni a nivel de módulo ni vía `global`, así que
  el snapshot no puede quedar viejo;
- en caliente, cada uno de esos nombres apunta **al mismo objeto** que en el
  Revisor, `CACHE` incluido.

**El contrato del traspaso, que es lo que van a leer los actualizadores:**
`armar_traspaso` da un JSON byte a byte igual al de antes en 6 escenarios (sin
rutas, con una, con las 16, con y sin `planilla`, con `nodo` inexistente), y los
6 pasan `__comun__/traspaso.validar()`. `ARCHIVO_TRASPASO` y
`TRASPASO_VERSION`=1 sin cambios.

**Lo demás:** guardas de import puestas y verificadas (sin `verificaciones.py`
el Revisor aborta con el mensaje correcto); ningún nombre definido y a la vez
importado; las 12 suites pasan; `INTERFACES.md` al día; y los comentarios
viajaron con el código — 178 comentarios en las 1.663 líneas de
`verificaciones.py`, incluido el de "parece un problema de signo".

**Estado real:** la *separación de código* de la Fase 4 está completa, y el plan
lo dice sin sobreafirmar: "pendiente validación integral en Windows". Eso es
correcto. Nada de lo verificado acá reemplaza abrir el Revisor con un mes real:
desde Linux no hay Excel, Access ni SQL Server, y lo que se comprobó es que el
código es **el mismo**, no que el proceso completo corra.

**Pendiente y bloqueante para cerrar:** la corrida real en Windows. Checklist
mínimo — que la ventana abra y arme el árbol del mes; que corran las V4…V17 y
den lo mismo que antes de partir el archivo; que un actualizador lanzado desde
una fila reciba su `_traspaso_actualizador.json`; y que el caché de valores se
reuse entre dos corridas seguidas.

---

## 2026-09-07 — ChatGPT — completa la extracción de la Fase 4

Se completaron los tres bloques que quedaban de la división interna del
Revisor. `revisor/lectores.py` absorbe ahora los lectores MDB y la resolución
cacheada de valores; `revisor/verificaciones.py` contiene sin simplificaciones
el motor de comprobaciones V4…V17; y `revisor/lanzamiento.py` contiene las
pruebas de bloqueo de Excel, el armado del traspaso y el lanzamiento de los
actualizadores. `Revisor_Reliquidacion.py` sigue siendo el único punto de
entrada y conserva wrappers con todos los nombres históricos.

Los módulos nuevos no importan el punto de entrada: reciben sus dependencias una
vez al cargarlo. La inyección evita expresamente pisar funciones propias si hay
un nombre homónimo en el espacio histórico, caso cubierto por una prueba de
regresión. También se prueban el sobre del traspaso, la comprobación directa de
escritura y la salida defensiva para un tipo de verificación desconocido.

**Pendiente:** la validación integral en Windows con un mes real sigue siendo
obligatoria y se agregó a "Pendientes abiertos". El contenedor Linux no dispone
de Excel/COM, Access ni los archivos de trabajo, por lo que no puede reemplazar
esa corrida.

## 2026-09-07 — Claude — el entorno de Codex queda configurado del todo

El usuario puso `bash scripts/sincronizar.sh || true` como script de
mantenimiento del entorno. Con eso la configuración de Codex queda completa:
base `main`, acceso a internet activado con "Todos los métodos",
`codex_setup.sh` como script de configuración y `sincronizar.sh` como
mantenimiento (corre al reanudar un contenedor desde la caché, que es cuando
el clon está viejo).

No quedan pendientes del flujo Claude/Codex. Los que siguen en la lista son
todos anteriores, del sistema de reliquidación.

## 2026-09-07 — Claude — probado el caso real: una tarea abierta levanta trabajo posterior

Queda cerrado lo que la entrada de abajo dejaba pendiente. Se subió `ef4d28e`
a `main` **después** de que una tarea de Codex ya estuviera abierta y
sincronizada, y a esa misma tarea —sin abrirla de nuevo— se le pidió correr
`scripts/sincronizar.sh`. Trajo el commit en fast-forward, actualizó
`BITACORA.md` y avisó sola de ir a leer "Pendientes abiertos".

Ese era el problema con el que empezó todo esto: Codex no veía lo que Claude
subía sin abrir un chat nuevo. Con el entorno configurado (internet activado,
"Todos los métodos", `codex_setup.sh` como script de configuración) y la regla
3b de `REGLAS.md`, el circuito funciona de punta a punta.

Único pendiente del flujo: el script de mantenimiento del entorno.

## 2026-09-07 — Claude — `sincronizar.sh` confirmado dentro de una tarea de Codex

Corrida real, en una tarea nueva de Codex, después del arreglo del remoto:
`bash scripts/sincronizar.sh` terminó limpio y reportó que la copia ya estaba
al día con `main`. El circuito completo —acceso a internet activado, "Todos
los métodos", remoto configurado por el propio script, fetch anónimo por
HTTPS— funciona.

Queda por probar el caso que de verdad importa, que es el otro: que una tarea
**ya abierta** levante un commit subido *después* de que esa tarea arrancó.
Esta corrida no lo demuestra, porque no había nada nuevo que traer. Se prueba
subiendo algo a `main` desde otro lado y pidiéndole a la misma tarea de Codex
—sin abrirla de nuevo— que corra el script.

Sigue pendiente cambiar el script de mantenimiento del entorno, que hoy tiene
`codex_setup.sh` repetido.

## 2026-09-07 — Claude — el contenedor de Codex clona sin remoto `origin`

Primera corrida real de `scripts/sincronizar.sh` dentro de una tarea de Codex:
falló con `fatal: 'origin' does not appear to be a git repository`. **El
contenedor de Codex clona el repositorio sin dejar configurado ningún
remoto.** El script daba por sentado que `origin` existía; era un supuesto mío,
mal puesto, no un problema del entorno del usuario ni de la red.

Arreglo: `sincronizar.sh` y `codex_setup.sh` ahora resuelven el remoto solos.
Si `origin` no existe, lo configuran apuntando a
`https://github.com/italocarreran/Abby.git`. **El repositorio es público**
(verificado contra la API), así que el fetch anónimo por HTTPS alcanza y no
hacen falta tokens ni secretos en el entorno. Si algún día pasa a privado esto
deja de funcionar, y el mensaje de error del script lo dice como cuarta causa
posible.

`sincronizar.sh` además dejó de usar `origin/<rama>` y ahora trabaja contra
`FETCH_HEAD`: en un clon sin remoto esa referencia no existe, así que era la
segunda mitad del mismo bug.

**Probado de punta a punta** reproduciendo el caso: clon sin remoto, dos
commits atrás de `main`. El script avisa que no había remoto, lo configura,
lista los dos commits con autor y fecha, fusiona y muestra el `diff --stat`.

También se descubrió que la pantalla del entorno tiene **dos** campos de
script. El de mantenimiento corre al reanudar un contenedor desde la caché,
"después de comprobar la rama" — que es exactamente cuando el clon está viejo.
Ahí va `bash scripts/sincronizar.sh || true` (con el `|| true` para que un
conflicto quede en el log pero no tumbe el arranque). Queda anotado como
pendiente porque hoy tiene `codex_setup.sh` repetido.

Y el desplegable de métodos HTTP solo ofrece "Todos los métodos" o
"GET, HEAD y OPTIONS": hay que dejar el primero, porque git negocia el fetch
con un POST. `docs/FLUJO_CLAUDE_CODEX.md` se corrigió con todo esto, incluida
una nota honesta sobre el cartel de RIESGO ELEVADO de esa pantalla.

## 2026-09-07 — Claude — `main` queda como rama base y recibe los scripts

El usuario creó `main` desde la rama por defecto anterior (`claude/eso-uozpi4`),
la dejó como rama por defecto del repositorio y borró las once ramas viejas.
Verificado contra el remoto: `HEAD -> refs/heads/main`, y de las `codex/*` no
queda ninguna.

Se fusionó `claude/codex-shared-repo-config-3kho6z` en `main` en fast-forward
(sin commit de merge): `main` pasó de `9871577` a `8b0d15c` y ahora sí tiene
`scripts/` y `docs/FLUJO_CLAUDE_CODEX.md`. Esto era condición para que el
setup script del entorno de Codex funcione — Codex clona `main`, y hasta este
commit el archivo que le pide correr no existía ahí.

`bash scripts/sincronizar.sh` sin argumentos ya resuelve contra `main` como
corresponde; queda anulada la aclaración de la entrada anterior sobre tener
que pasarle la rama a mano. Ese pendiente sale de la lista.

Sigue abierto el paso 3 del documento: el internet access del entorno de
Codex. *(8b0d15c en `main`)*

## 2026-09-07 — Claude — flujo Claude/Codex: sincronización dentro de la tarea

Nada de código del sistema: es configuración de cómo trabajan los dos
asistentes sobre el repositorio.

**El problema que se resolvió.** Una tarea de Codex en la web clona el
repositorio una sola vez, al crearse, y ese clon no se actualiza nunca solo.
Todo lo que Claude o el usuario suban después es invisible para esa tarea, y
por eso el usuario tenía que abrir un chat nuevo cada vez que algo cambiaba.
No hay ninguna opción que haga que una tarea ya empezada se sincronice sola —
lo que sí se puede es que haga `fetch` en cada turno, y eso es lo que se
montó.

**Lo que se agregó:**

- `docs/FLUJO_CLAUDE_CODEX.md` — la configuración paso a paso, para el
  usuario: rama `main` por defecto, entorno de Codex, acceso a internet con
  `POST` habilitado, y el atajo de `@codex` sobre un PR (que arranca desde el
  HEAD actual del PR y por eso nunca queda viejo).
- `scripts/sincronizar.sh` — `fetch` de `main`, resumen de qué llegó y de
  quién, merge, y aviso de que conviene releer los pendientes.
- `scripts/verificar.sh` — `generar_interfaces.py --check` más los 11 tests
  del repositorio de una sola vez. `test_tema.py` se omite solo si no hay
  `tkinter` (contenedores headless); eso es del entorno, no del cambio.
- `scripts/codex_setup.sh` — setup script del entorno de Codex: instala
  `python3-tk`, le pone identidad de git al agente y corre la verificación.

**Lo que se cambió:** `REGLAS.md` punto 3 ahora manda correr
`scripts/sincronizar.sh` y suma el 3b (repetirlo en cada turno, no solo al
abrir la sesión) y el 3c (`main` es la base). El punto 1 avisa que los commits
de Codex pueden salir con el nombre del usuario y por eso llevan prefijo
`codex:`. El punto 5 apunta a `scripts/verificar.sh`. `AGENTS.md` §3 lista los
scripts y explica en un párrafo qué tiene que hacer Codex al empezar.

**Estado del repositorio al hacer esto:** no existe rama `main`; la rama por
defecto es `claude/eso-uozpi4` y hay once ramas `codex/*` y `claude/*`
colgando, **todas fusionadas** (verificado con `git rev-list --count` contra
la rama por defecto: cero commits adelante en las once). Nada que rescatar
antes de borrarlas.

**Qué queda pendiente:** los dos ítems nuevos de "Pendientes abiertos" — son
acciones en la interfaz de GitHub y de ChatGPT que ningún asistente puede
hacer por el usuario. Mientras `main` no exista, `scripts/sincronizar.sh` hay
que llamarlo con la rama explícita.

## 2026-09-07 — Claude — revisa los lectores Excel: sin correcciones

Revisión de `codex/continua-con-fases-pendientes-de-la-aplicacion` (rama nueva
porque el chat de Codex no vuelve a la anterior; el contenido sí sale de la
principal al día, `014ccf1`, y conserva los arreglos previos).

**Primera vez que no hubo nada que corregir.** Codex aplicó las tres lecciones
de las revisiones anteriores, sin que hiciera falta pedírselo de nuevo:

- Los `from revisor.lectores import ...` van **dentro de `try/except
  ImportError`** con `_morir_import()` y título propio. Verificado: sin el
  archivo, el Revisor aborta con el mensaje correcto.
- **No quedó ningún nombre definido y a la vez importado** (la trampa que se
  comió a `TOL_MTIME`). Lo comprobé por AST sobre todo el punto de entrada.
- **Las pruebas corren** desde cualquier carpeta, y los comentarios que explican
  el porqué viajaron con el código: 16 comentarios y 21 docstrings en 604
  líneas, contra el único comentario que traían los módulos de la etapa pasada.

**Verificación del comportamiento**, comparando función vieja contra nueva:

- Con `openpyxl` instalado en este entorno se ejercitó el **camino real** de
  `leer_columna_excel` sobre un libro de verdad: 13 casos (sin filtro, con
  filtro por tipo, filtro vacío, `fila_inicio` corrido, hoja por nombre / por
  nombre normalizado / por `#N` / inexistente, columna de texto, archivo
  ausente) — 0 diferencias en resultado, en logs y en el contenido del caché.
  El reúso del caché entre dos filtros distintos (SCMT y luego SCPC) da los
  mismos totales con una sola entrada, igual que antes.
- `col_letra`, `col_letra_a_num`, `_es_num`, `es_significativo`,
  `resolver_hoja`, `leer_celdas_rapido`, `leer_formulas_rapido`,
  `diagnosticar_celda`, `buscar_marcas_rapido` y `armar_tabla` sobre libros
  OOXML sintéticos: 0 diferencias.
- `CACHE_COLUMNAS` sigue siendo **el mismo objeto** a ambos lados del import, así
  que los dos `.clear()` del Revisor siguen vaciando el caché real. Era el
  riesgo principal de mover un diccionario mutable de módulo.
- Los **117 nombres de nivel superior** que el Revisor tenía en la principal
  siguen todos accesibles. `CENTRALES_EMBALSE`=27, `NODOS`=36,
  `VERIFICADORES`=14, tolerancias intactas.

**Ojo con el estado real de la Fase 4: no está terminada.** El propio plan la
marca como "en curso: puntos 1 y 2 completos, 3 iniciado". Faltan los lectores
MDB y los adaptadores ligados al cuadro de pago (resto del punto 3), los motores
V4…V17 (punto 4) y el traspaso/lanzamiento (punto 5).

**Pendiente, y ya es el más importante:** el Revisor no se ha corrido de punta a
punta en Windows desde que empezó a partirse. Los actualizadores sí se probaron.
Antes de tocar los motores V4…V17 conviene abrir el Revisor con un mes real y
pasar las verificaciones una vez.

---

## 2026-09-07 — ChatGPT — continúa la Fase 4 con los lectores Excel

Se extrajo a `Revisor_Relq/revisor/lectores.py` el primer bloque cohesivo de
adaptadores Excel del Revisor: suma de columnas con fallback openpyxl/xlwings,
escaneo de marcas y fórmulas, lectura y diagnóstico OOXML, resolución de hojas y
armado de tablas. `Revisor_Reliquidacion.py` conserva los nombres históricos
mediante imports guardados con `_morir_import()`; el módulo nuevo no importa la
ventana ni las reglas V4…V17.

La extracción conserva el cuerpo de las funciones sin simplificarlo y mantiene
el mismo `CACHE_COLUMNAS`. Se agregaron pruebas stdlib para conversiones de
columnas, nombres de hojas, casos significativos y el contrato histórico de
`armar_tabla`. Se regeneró `INTERFACES.md` y se actualizaron el mapa y el plan.

**Pendiente de la Fase 4:** completar los lectores MDB y los adaptadores Excel
que siguen ligados al cuadro de pago; después extraer motores V4…V17 y finalmente
traspaso/lanzamiento. Sigue pendiente la validación integral del Revisor en
Windows con Excel, Access y archivos reales.

## 2026-09-07 — Claude — revisa la Fase 4 (parcial) sobre la rama de Codex

La usuaria probó los actualizadores contra archivos reales y **funcionan**, y le
dio luz verde a Codex para la Fase 4. Revisión de
`codex/dividir-revisor_reliquidacion.py`. Los arreglos se hicieron **sobre esa
misma rama**, a pedido de la usuaria, para que le siga sirviendo en su chat de
Codex; recién después se fusionó.

**Buena noticia de proceso:** esta vez la rama salió de la principal al día
(`03e66bd`), no de un commit viejo. Eso solo ya evitó revivir lo corregido antes.

**Alcance:** solo los puntos 1 y 2 de los cinco de la Fase 4 — `revisor/estado.py`
y `revisor/archivos.py`. Codex frenó a propósito antes de los lectores
Excel/MDB, los motores V4…V17 y el traspaso. Coincido: es el corte correcto.

**Las extracciones son fieles**, verificado comparando vieja contra nueva:

- `revisor/archivos.py`: sobre un árbol de prueba con copias de Windows,
  temporales, tildes y diarios — `buscar_carpeta`, `resolver_carpeta`,
  `buscar_archivo`, `listar_diarios`, `mtime`, `tamano`, `fmt_fecha`,
  `fmt_monto`, `iguales_mtime`: 0 diferencias. El caché encendido da además los
  **mismos contadores** de scans/hits que antes.
- `revisor/estado.py`: 32 comprobaciones sobre `Estado` y `CacheValores`,
  incluidos JSON roto, `aamm` vacío, firma cambiada y las tres invalidaciones
  del caché (mtime, tamaño, valor no numérico): 0 diferencias.
- El Revisor sigue exponiendo los 31 nombres que declara `MAPA.md`, con
  `CENTRALES_EMBALSE`=27, `NODOS`=36, `VERIFICADORES`=14 y las tolerancias
  intactas.

**Cuatro correcciones, ninguna de comportamiento:**

1. **`from revisor.archivos import ...` y `from revisor.estado import ...` sin
   guarda.** Tercera vez que aparece el mismo agujero, ahora con el paquete
   nuevo. Quedaron dentro de `try/except ImportError` con `_morir_import()`, que
   además acepta título propio para decir que lo que falta es `revisor/` y no
   `__comun__/`. Verificado: sin la carpeta, el Revisor aborta con `rc=1` y el
   mensaje correcto en vez de morir callado bajo `pythonw`.

2. **`TOL_MTIME` quedó definido dos veces y la buena se pisaba.** Estaba en el
   bloque de tolerancias del Revisor (línea 141, con su comentario) y otra vez
   en `revisor/archivos.py`, y el `import` de más abajo pisaba la primera. Mismo
   valor, así que hoy no cambiaba nada — pero editar la línea 141 no habría
   hecho **nada**, en silencio. Es la trampa de `CENTRALES_EMBALSE` otra vez. Se
   dejó una sola definición, en `revisor/archivos.py`, y un comentario en el
   bloque de tolerancias que dice dónde vive.

3. **Las pruebas nuevas no se podían correr.** Ni `python revisor/test_x.py`, ni
   `python -m revisor.test_x`, ni desde la raíz: las tres fallaban con
   `ModuleNotFoundError`. Ahora resuelven su propio `sys.path` como las de
   `__comun__` y corren desde cualquier carpeta. Quedó documentado en AGENTS.md.

4. **Se perdieron los comentarios que explican el porqué.** Los dos módulos
   nuevos absorbieron ~380 líneas y entre ambos tenían **un** comentario. Se
   restauraron los que importan: el porqué del caché de directorios (68
   recorridos, los viajes de red en la T:, por qué está apagado por omisión), el
   docstring de `vigente()` sobre por qué NO se mira la firma, y sobre todo el
   `OJO: aca la comparacion es EXACTA, sin la tolerancia de TOL_MTIME` de
   `CacheValores.obtener` — que es justamente lo que evita que alguien
   "unifique" las dos comparaciones de fecha y reviva un bug de valor viejo.

**Verificado** (Linux, con `tkinter` y las libs de Windows simuladas): el Revisor
importa y expone todo; aborta con el mensaje correcto sin `revisor/` y sin
`__comun__/`; las 10 suites pasan; `generar_interfaces.py --check` al día.

**Pendiente:** los tres bloques que faltan de la Fase 4 (lectores Excel/MDB,
motores V4…V17, traspaso y lanzamiento). Y aunque los actualizadores ya se
probaron de verdad, **el Revisor mismo no se corrió de punta a punta en Windows
después de esta división** — es lo próximo antes de seguir partiéndolo.

---

## 2026-09-07 — ChatGPT — Fase 4 parcial: estado y búsqueda del Revisor

Se trabajó desde `03e66bd`, punta de `claude/eso-uozpi4` y fuente de verdad
posterior a la revisión de las Fases 1–3. La rama local no tenía remoto
configurado: `git pull` no pudo determinar upstream y tampoco existe un destino
de push en este clon.

La Fase 4 se inició con dos extracciones completas y coherentes.
`Revisor_Relq/revisor/estado.py` contiene el estado mensual y el caché persistente
de valores; recibe explícitamente la resolución de rutas, escritura atómica,
firma y metadatos de archivos. `revisor/archivos.py` contiene búsqueda tolerante,
filtro de copias, metadatos y el caché de directorios acotado al context manager.
`Revisor_Reliquidacion.py` sigue siendo el único punto de entrada y conserva todos
los nombres históricos por imports o wrappers breves. No cambiaron `VALORES`,
`VERIFICADORES`, `NODOS`, `ACTUALIZADORES`, `CLAVES_TRASPASO`, los IDs V4…V17 ni
sus dependencias. El sobre del traspaso y el código que lanza procesos no se
tocaron.

Se agregaron pruebas stdlib para persistencia, JSON roto, firmas, invalidación del
caché por huella/fecha/tamaño, búsqueda normalizada, preferencia por originales y
encendido/apagado del caché de directorios. La comparación AST contra el commit
base confirmó que no falta ningún nombre público y que las siete constantes
estructurales permanecen idénticas. Los módulos importan aislados sin tkinter y
no importan el punto de entrada, por lo que la dirección de dependencias no forma
ciclos.

**Fase 4 todavía incompleta:** quedan lectores Excel/MDB, motores V4…V17 y
traspaso/lanzamiento. Claude debe revisar en Windows: arranque real de la ventana;
árbol completo de un mes; V4…V17 con caso real; persistencia y recuperación de
estado/caché; OOXML y fallback Excel; Access; lanzamiento de un actualizador;
igualdad de `_traspaso_actualizador.json`; y conservación de configuración al
cerrar y reabrir. La usuaria confirmó en esta solicitud que ya probó los
actualizadores reales de las fases anteriores, por lo que se retiró ese pendiente
abierto antiguo.

## 2026-09-07 — Claude — revisa las Fases 2 y 3 y corrige tres regresiones

Revisión de `codex/reorganizar-codigo-para-modularidad-hljpmw` y fusión a
`claude/eso-uozpi4`. **Ojo con cómo venía la rama:** un único commit cortado de
`5a5ba6d`, o sea de ANTES del arreglo de la Fase 1. Rehace la Fase 1 desde cero
y le agrega las Fases 2 y 3. No es una rama encima de la principal.

**El trabajo está bien hecho y las extracciones son fieles**, verificado
comparando función vieja contra nueva, entrada por entrada:

- `texto.py`: 425 comparaciones contra las 8 variantes originales de
  `normalizar`, 0 diferencias. Conserva a propósito las tres variantes que
  diferían en `None` (`suave`, `suave_textual`, `suave_requerido`) en vez de
  unificarlas, que era lo correcto.
- `excel_xml.py`: 18 libros OOXML sintéticos (cadenas compartidas, `inlineStr`,
  booleanos, errores, entidades dec/hex, celdas vacías, hoja por nombre y por
  `#N`, target con `/` y con `xl/`, un libro de 9.000 filas que cruza el corte
  de 1 MiB, no-zip). 0 diferencias contra las dos copias originales.
- `archivos.py`: 23 nombres contra los dos `es_copia` originales, 0 diferencias.
- `comparadores.py`: `ColaTk`, `respaldar`, `subcarpeta`, `buscar_mdb`,
  `es_hoja_propia` y el caché son traducciones fieles.

**Tres regresiones corregidas.**

1. **Los imports sin guarda, otra vez** (el mismo agujero de la Fase 1, que
   volvió porque la rama se cortó antes del arreglo). Ahora eran **39 imports
   sueltos en 12 archivos**, más que antes, porque las Fases 2 y 3 agregaron
   cuatro módulos compartidos. Se consolidaron: cada ejecutable tiene un único
   `try/except ImportError` detrás de su `_morir()`.

2. **`color_de` perdió dos de sus cinco casos.** El original mapeaba
   `desactualizado` → amarillo y cualquier estado desconocido → gris. La versión
   extraída dejaba solo `ok`/`pendiente` y mandaba **todo lo demás a rojo**.
   `estado_etapa()` sigue devolviendo `desactualizado`, así que un mes que solo
   había que rehacer se veía igual que uno al que le falta el archivo. En
   `Comparador_Tabulado` es color de fondo del chip: bien visible.

3. **`mes_incluido`/`fijar_incluido` cambiaron el formato en disco.** El
   original guarda la marca dentro del registro del mes
   (`estado[aamm]["incluir"]`); la versión extraída la movió a un diccionario
   aparte (`estado["_incluidos"][aamm]`). Nada falla: simplemente **deja de
   encontrar las exclusiones ya escritas** en los `estado.json` del equipo de la
   usuaria, y todos los meses que ella había sacado a mano vuelven a entrar al
   consolidado anual sin ningún aviso. Se volvió al formato de siempre, que
   además no necesita migrar nada.

Las 2 y 3 pasaban las pruebas de la rama porque las pruebas se escribieron
contra el código nuevo, no contra el comportamiento viejo. Se agregaron casos
que fijan los cinco estados de color y el formato en disco de la inclusión.

**También:** `excel_xml.py` no anotaba cuál de las dos variantes de
`col_letra_a_num` se quedó (la defensiva del Revisor, no la de Data Access).
AGENTS.md lo pide explícitamente al juntar copias; queda en su docstring.

**Verificado** (Linux, sin Windows ni Excel, con `tkinter` y las libs simuladas):
los 10 ejecutables abortan con `rc=1` y el mensaje de `__comun__` si falta la
carpeta, y con ella pasan el import; los envoltorios de config y traspaso de los
10 siguen cumpliendo las tres reglas del archivo compartido; las 8 suites de
`__comun__` pasan; `generar_interfaces.py --check` al día.

**Pendiente:** la Fase 4 no se empezó, y coincido con ChatGPT en que es la
frontera de riesgo alto. Sigue sin probarse ningún actualizador real de punta a
punta en Windows — y ahora hay bastante más código compartido en juego.

---

## 2026-09-07 — ChatGPT — Fases 2 y 3; se detiene antes del riesgo alto

Después de que Claude revisó y fusionó la Fase 1, la usuaria pidió continuar
hasta llegar a las fases de riesgo alto. Se completaron la Fase 2 (lectura y
utilidades comunes) y la Fase 3 (infraestructura de comparadores), y se dejó sin
iniciar la Fase 4 porque divide internamente las 6.000+ líneas del Revisor y es
la frontera de riesgo alto.

Fase 2: `__comun__/excel_xml.py` reúne el lector OOXML que era idéntico en el
Revisor y Data Access; ambos conservan aliases y el mismo fallback. Se crearon
`texto.py` y `archivos.py` para las normalizaciones y los filtros de temporales
y copias. Antes de migrar se inventariaron las variantes: no todas trataban
igual `None` y `0`, por lo que el módulo conserva contratos explícitos
(`suave`, `suave_textual`, `suave_requerido`, `clave*`) y se comprobó su paridad
contra las funciones de `HEAD`.

Fase 3: `__comun__/comparadores.py` comparte por composición `ColaTk`,
caché de una consulta `scandir`, estado e inclusión
mensual, firmas, respaldos, hojas ajenas y utilidades de rutas/Access. Los dos
comparadores mantienen wrappers históricos y siguen separados en todo lo de
dominio (Access vs. Tabulado, SQL, vistas, columnas y Excel). La prueba de la
cola usa un hilo real y confirma que los widgets no cambian hasta bombear desde
el hilo de UI.

Se añadieron suites stdlib para los cuatro módulos nuevos, se regeneraron mapa
e interfaces y se compiló todo el árbol. También se comparó por AST/paridad el
comportamiento histórico. No se ejecutaron Excel, Access, SQL Server ni ventanas
reales por no ser Windows. Claude debe revisar especialmente el OOXML sintético,
el puente de cola y que los respaldos sigan en su ruta actual antes de fusionar.

**Pendiente:** la Fase 4 está descrita en
`docs/PLAN_MODULARIZACION_TOKENS.md`, marcada expresamente como riesgo alto y no
se tocó.

---

## 2026-09-07 — Claude — revisa la Fase 1 de ChatGPT y le tapa un agujero real

Revisión de `codex/reorganizar-codigo-para-modularidad` (1 commit sobre la rama
principal) y fusión a `claude/eso-uozpi4`.

**El trabajo de ChatGPT está bien hecho.** `__comun__/traspaso.py` es una
traducción fiel de las nueve copias de `leer_traspaso()`, los envoltorios
conservan los nombres históricos y ningún punto de llamada cambió. La mejora de
`config.leer()` (bloque propio que no es dict → `{}`) reemplaza correctamente
al `or {}` que tenían los comparadores.

**Lo que había que corregir — una regresión real, no cosmética.** El commit
agregó 20 `from __comun__ import ...` **sin `try/except ImportError`**, en 8
scripts que hasta ese commit **no dependían de `__comun__` para nada** (tenían
su propia copia del config). En `Actualiza_Energia.py` y `Actualiza_Access_P9.py`
el import quedó además *arriba* de la definición de `_morir()`, así que ni
siquiera se podía guardar sin reordenar.

Por qué importa: el Revisor lanza estos scripts con `pythonw`, sin consola. Un
`ImportError` suelto los mata en silencio — la usuaria solo ve que la ventana
nunca aparece. Es exactamente el caso que ya defendían con `_morir()` el
Revisor, los dos comparadores y `Actualiza_SC_CO.py`, y el que AGENTS.md nombra
como "baja el repositorio completo, no los .py sueltos".

Arreglo, con el idioma que ya usaba el repo:

- 4 archivos que ya tenían guarda (Revisor, los 2 comparadores,
  `Actualiza_SC_CO.py`): los imports nuevos se movieron adentro del `try`.
- 2 que tenían `_morir()` pero definido después (`Actualiza_Energia.py`,
  `Actualiza_Access_P9.py`): el bloque se bajó detrás de `_morir()`, ya con guarda.
- 6 que no tenían `_morir()` (`Actualiza_datos`, `Actualiza_Cuadro0`,
  `Actualiza_Data_Access`, `Carga_Retiros`, `Prorratear`, `ActualizaRemplazos`):
  se les agregó. **`_morir()` no puede vivir en `__comun__/`**: es justamente lo
  que avisa cuando `__comun__/` es lo que falta. Queda anotado en MAPA.md y como
  trampa en AGENTS.md.

**Verificado en este entorno** (Linux, sin Windows ni Excel), con `tkinter` y las
libs de Windows simuladas:

- Los 10 ejecutables abortan con `rc=1` y el mensaje de `__comun__` cuando se
  corren desde una copia sin la carpeta. Los 2 comparadores no llegan a ese punto
  acá porque antes cortan por librerías faltantes (`pyarrow`, `duckdb`…); en
  esos dos el arreglo fue mover una línea adentro de un `try` que ya existía.
- Con `__comun__` presente, los 10 pasan el import y llegan a construir la
  ventana.
- Los envoltorios de los 10, contra un `config.json` temporal: round-trip
  guardar/leer, un config roto **no se pisa**, y las claves de otro equipo
  **no se borran**. Más `leer_traspaso()`: sin argumento → modo manual; con un
  JSON válido → lo lee.
- `CONFIG_PATH` idéntico a la rama principal en los 12. `ORIGEN` y
  `VERSION_ACTUAL` = 1, y el Revisor sigue escribiendo versión 1.
- `test_config.py` (14), `test_salidas.py` (13) y `test_traspaso.py` (8): OK.
  `test_tema.py` no corre acá porque este contenedor no tiene `tkinter` — ya
  pasaba antes de este cambio.
- `generar_interfaces.py --check`: al día.

**Pendiente:** nada de este cambio. Sigue en pie que nadie probó un actualizador
real de punta a punta en Windows. La Fase 2 (`excel_xml.py`, `texto.py`,
`archivos.py`) está planificada en `docs/PLAN_MODULARIZACION_TOKENS.md` y **no**
se empezó.

---

## 2026-09-07 — ChatGPT — Fase 1 de modularización: config y traspaso

La usuaria pidió ejecutar la primera fase del plan orientado a reducir tokens y
dejarle a Claude el plan completo para revisar y fusionar. Los doce programas
que manejan configuración delegan ahora en `__comun__/config.py`: Revisor, nueve
actualizadores y dos comparadores. Se conservaron los nombres históricos como
aliases o wrappers para no cambiar puntos de llamada, y
`ActualizaRemplazos.py` sigue apuntando a su JSON propio. La migración corrigió
además el riesgo pendiente de ese script: ya no puede pisar un config roto con
`{}` y ahora escribe mediante `.tmp` + `os.replace`, igual que los demás.

Se agregó `__comun__/traspaso.py` como contrato único del argumento opcional.
Centraliza origen, versión, lectura tolerante y normalización de `rutas`; los
nueve actualizadores mantienen `leer_traspaso()` como wrapper y el Revisor usa
las mismas constantes al producir el JSON. Sin argumento o ante un JSON
inválido se conserva exactamente la vía manual. También se corrigieron los tres
comentarios viejos que todavía ubicaban ese JSON bajo `Salidas/AAMM`.

El plan y los límites de las fases 2 a 4 quedaron en
`docs/PLAN_MODULARIZACION_TOKENS.md`: OOXML/texto/archivos por piezas;
infraestructura compartida de comparadores mediante composición; y, al final,
división interna del Revisor sin mover su entry point. Se agregaron 8 pruebas
del traspaso y una prueba defensiva nueva a config (14 en total). Verificado con
los tests de los cuatro módulos comunes, compilación de todos los Python,
chequeo del generador, comparación de los doce `CONFIG_PATH` contra `HEAD` y
auditoría AST de wrappers/consumidores. No se pudo ejecutar Excel, Access, SQL
Server ni las ventanas reales porque este entorno no es Windows.

**Pendiente para Claude:** revisar esta rama contra la lista específica del
plan, ejecutar al menos un actualizador real en Windows cuando haya archivos de
trabajo y fusionar si coincide. Las fases 2, 3 y 4 no se empezaron.

## 2026-09-03 — Claude — plan para sacar `comun/` y todos los `.json` de `Revisor_Relq/`

La usuaria vio el warning del editor sobre `sys.path.insert` + `from comun
import ...` en los comparadores y pidió una reorganización más de fondo, no
un parche: que `comun/` y absolutamente todos los `.json` del repo queden
afuera de `Revisor_Relq/`, en dos carpetas hermanas nuevas —
`__comun__/` (código, se sube al repo) y `__config__/` (datos, NO se sube —
la usuaria la arma y ordena a mano, con la misma estructura `AAAA/MM Mes`
que ya usa `00_Salidas`). Además: `00_Salidas/` debe terminar conteniendo
solo resultados (`.xlsx`), nada de estado ni caché.

Antes de escribir el plan, hubo una pregunta pendiente: los comparadores
guardan, junto a `estado.json`/`rutas.json`, unas carpetas `parquet/` y
`vistas/` (datos de los `.mdb` ya leídos, para no releer Access cada vez) —
ni son `.json` ni son el resultado final. Se le preguntó a la usuaria dónde
debían ir; eligió la opción recomendada: junto con el estado, en
`__config__/AAAA/_comparador/` (y `_comparador_tabulado/`). Con esa
respuesta, `00_Salidas/AAAA/` queda con el Excel anual directo (sin la
subcarpeta `_comparador*`) y `00_Salidas/AAAA/MM Mes/` con los dos Excel
mensuales — nada más.

Se auditó el repo entero para inventariar cada `.json` real que existe hoy
(no de memoria): el `config.json` compartido de `Revisor_Relq/` (Revisor + 8
actualizadores + 2 comparadores), el `config.json` propio de
`Reemplazos REUC/Auxiliares/` (de `ActualizaRemplazos.py`, que además guarda
ahí archivos `.xlsx` descargados que NO se mudan — solo su `.json`), y por
mes/año: `_revisor_verificaciones.json`, `_revisor_cache_valores.json`,
`_traspaso_actualizador.json` (que además leen los dos comparadores, no solo
el Revisor — hay que mover las dos puntas juntas o uno lee donde el otro ya
no escribe) y, por comparador, `estado.json`/`rutas.json` (Tabulado además
lee el `rutas.json` de Etapas, para reusar sus rutas de `.mdb`). De paso
apareció una carpeta huérfana en la raíz del repo, `comun/README.md` —un
placeholder de una etapa anterior del proyecto, nunca usado por ningún
script real (el `comun/` que sí se usa siempre vivió dentro de
`Revisor_Relq/`) — el plan la borra en la Tarea 1 para no terminar con dos
`comun` en el árbol.

El plan completo, en 3 tareas (mover `comun/` → `__comun__/` y generalizar
`_hallar_revisor()` a `_hallar_workroot()` — busca la carpeta que tiene
`__comun__` al lado, en vez de buscar un archivo puntual del Revisor, porque
después de este cambio los comparadores ya no necesitan encontrar
`Revisor_Relq/` para nada; mover todos los `.json` a `__config__/` y
reordenar `00_Salidas/`; actualizar toda la documentación), quedó en
`docs/PLAN_reorganizacion_config.md`, con instrucciones línea por línea para
cada uno de los 12 scripts que tocan config y con su propia verificación por
tarea. Se lo confirma como listo para que lo aplique Codex.

Nada de código se tocó en esta sesión — es 100% planificación, como pidió la
usuaria ("planifica y piensa, el ejecuta"). El plan mismo dice que se borra
una vez aplicado y verificado (mismo ciclo que tuvo
`docs/PLAN_comparadores.md`).

**Pendiente**: aplicar el plan (Codex), verificar cada tarea con pruebas de
comportamiento reales (no solo lectura de código — ya fue el estándar en
`PLAN_comparadores.md` y encontró bugs reales que una lectura no habría
visto), y avisarle a la usuaria que después de aplicado tiene que armar
`__config__/` a mano con sus archivos existentes.

---

## 2026-09-03 — Claude — el warning del editor: causa real y arreglo verificado

La usuaria avisó que el subrayado amarillo seguía apareciendo **después** de
toda la reorganización. Tenía razón, y la suposición con la que se cerró la
sesión anterior (que mover `comun/` a `__comun__/` como carpeta de primer
nivel iba a hacerlo desaparecer solo) era incorrecta.

Se reprodujo de verdad, no por lectura: se instaló `pyright` (el mismo motor
que usa Pylance dentro de VS Code) y se corrió sobre una copia del árbol real.
El diagnóstico exacto es
`error | reportMissingImports | Import "__comun__" could not be resolved`, y
aparece **según qué carpeta esté abierta en el editor**:

- raíz = la carpeta de trabajo (la que contiene `__comun__/`) → 0 errores.
- raíz = `Comparadores/` → 2 errores (las dos líneas del import).
- raíz = `Revisor_Relq/` → 1 error.
- raíz = `Revisor_Relq/actualizadores/` → 1 error.

O sea: el analizador resuelve los imports mirando la carpeta abierta, no
ejecutando el `sys.path.insert` — que es justamente lo que le dice a Python
dónde está `__comun__/` en tiempo de ejecución. Por eso el programa corre
perfecto y el editor igual protesta. Y por eso mover la carpeta **no podía**
arreglarlo: al quedar `__comun__/` un nivel ARRIBA de los programas, abrir la
carpeta de un programa nunca la va a ver.

El arreglo es de editor, no de código: un `.vscode/settings.json` con
`python.analysis.extraPaths` (y su gemelo `python.autoComplete.extraPaths`)
en `[".", "..", "../.."]`, repetido en las tres carpetas —raíz,
`Revisor_Relq/` y `Comparadores/`— porque VS Code solo lee el de la carpeta
que abriste. Las tres rutas cubren los cuatro casos de arriba, incluido abrir
`actualizadores/` suelta. Verificado con el mismo pyright: los cuatro casos
pasan a **0 errores**. Lo que no se pudo probar acá es VS Code en sí (no hay
entorno gráfico): se verificó el motor y los valores de ruta, que es donde
estaba el problema; `python.analysis.extraPaths` es exactamente cómo Pylance
consume esa misma opción.

Se agregó la fila correspondiente en `AGENTS.md` → "Trampas conocidas",
porque el reflejo equivocado acá es caro: alguien "arregla" el subrayado
copiando `__comun__/` adentro de cada programa o volviendo a duplicar el
código, y se pierde la única regla que sostiene toda la reorganización (lo
compartido vive en un solo lugar). En `README.md` quedó la explicación en
criollo, con las tres causas por las que podría seguir apareciendo: que
`__comun__/` no esté todavía bajada al lado de los programas, que la carpeta
abierta no traiga su `.vscode/`, o que VS Code tenga el análisis viejo en
memoria (*Developer: Reload Window*).

---

## 2026-09-03 — ChatGPT — separa configuración, código común y resultados

A pedido del usuario se establece una separación estricta en la raíz: `__comun__/`
contiene el paquete Python compartido; `__config__/` concentra absolutamente todos
los JSON y datos intermedios; `00_Salidas/` queda solo para resultados Excel. El
config compartido pasa a `__config__/config.json` y el propio de REUC a
`__config__/reemplazos_reuc.json`. Estado, caché y traspaso mensual del Revisor
replican `AAAA/MM Mes` bajo `__config__/`; estado, rutas, parquet y vistas de los
comparadores pasan a `__config__/AAAA/_comparador*`. Los Excel mensuales, anuales y
sus respaldos permanecen en `00_Salidas/`.

`Revisor_Relq/comun/` se movió a `__comun__/`, como hermana de los programas. Los
imports ahora nombran directamente `__comun__`, eliminando la referencia amarilla
a un paquete `comun` que el analizador no encontraba en esa ubicación. Las rutas
crean `__config__/` automáticamente al primer guardado; la carpeta completa está
ignorada por Git. Se actualizaron mapa, interfaces, instrucciones y documentación.
No se migran archivos locales viejos automáticamente: el usuario indicó que va a
ordenarlos. Verificado con compilación de todos los Python, 13+13+3 pruebas de los
módulos comunes, chequeo del generador y una prueba estructural de las doce rutas
de configuración. No queda pendiente de esta reorganización.

---

## 2026-09-03 — Claude — verifica la reorganización de ChatGPT y corrige dos regresiones reales

ChatGPT aplicó la reorganización sin ver `docs/PLAN_reorganizacion_config.md`
(bifurcó de un commit anterior a que ese plan se subiera) — hizo su propia
lectura del pedido de la usuaria, en una rama aparte
(`codex/reorganizar-estructura-de-carpetas-y-archivos`). Se revisó línea por
línea contra los dos, el plan y el pedido original, y se corrió cada prueba
de comportamiento real posible en este entorno (no solo lectura de código),
antes de mergear a esta rama.

**Lo que estaba bien, verificado de verdad:** los 10 `CONFIG_PATH` del
repo apuntan sin excepción dentro de `__config__/`; el traspaso
(`_traspaso_actualizador.json`) lo escribe el Revisor y lo leen los dos
comparadores en la MISMA ruta — se armó un árbol de prueba real (con
`__comun__`, `Revisor_Relq` y `Comparadores` de verdad, tkinter simulado) y
se confirmó que las tres puntas coinciden; las 26 pruebas de
`__comun__/test_salidas.py` + `test_config.py` pasan igual que antes de
mover el módulo; `.gitignore` ignora `__config__/` entera sin tocar
`__comun__/`; `__pycache__/` sigue cubierto (no hacía falta agregar nada,
la usuaria solo avisó "por si"); se borró la carpeta huérfana `comun/` de
la raíz; `Reemplazos REUC/Auxiliares/` conserva sus `.xlsx` descargados,
solo se le fue el `.json`; `generar_interfaces.py --check` queda limpio.

**Dos regresiones reales, corregidas en esta rama antes de avisar:**

1. Los dos comparadores seguían guardando el Excel **anual** dentro de una
   subcarpeta `_comparador`/`_comparador_tabulado` bajo `00_Salidas/AAAA/`
   (`00_Salidas/2024/_comparador/Comparacion_Etapas_2024.xlsx`), en vez de
   directo bajo el año
   (`00_Salidas/2024/Comparacion_Etapas_2024.xlsx`) — que es exactamente lo
   que la usuaria confirmó en la pregunta que se le hizo antes de escribir
   el plan (`00_Salidas` "solo resultados, nada más", con el Excel anual
   como único archivo del año). Confirmado con una prueba real (se importó
   el módulo con tkinter simulado y se comparó la ruta devuelta contra la
   esperada) antes y después de la corrección. `dir_resultados_anuales()`
   ahora arma `00_Salidas/AAAA` directo, sin la subcarpeta — en los dos
   comparadores.
2. `Actualiza_SC_CO.py` tenía, antes de esta reorganización, un
   `try/except ImportError` alrededor de `from comun import config` que
   mostraba un diálogo de error y salía limpio si faltaba la carpeta —
   ChatGPT lo sacó al cambiar a `from __comun__ import config`, dejando un
   `ModuleNotFoundError` sin capturar (invisible si el script corre con
   `pythonw`, sin consola). Se repuso el mismo patrón `_morir()` que ya usa
   el resto del archivo. Se agregó el mismo resguardo, que antes no hacía
   falta porque `comun/` viajaba SIEMPRE adentro de `Revisor_Relq/`, en dos
   lugares nuevos donde ahora aplica el mismo riesgo (bajar el repo a medias
   ahora puede dejar afuera `__comun__/`, que es una carpeta hermana
   aparte): `Revisor_Reliquidacion.py` (nunca tuvo un `_morir`, se le agregó
   uno chico) y el `from __comun__ import salidas/tema` de los dos
   comparadores (que ya tenían `_morir` para el caso de no encontrar
   `Revisor_Relq/`, pero no para este import).

Quedó una decisión sin confirmar con la usuaria, anotada en "Pendientes
abiertos": los respaldos de los últimos 5 Excel anuales de los comparadores
quedaron en `00_Salidas/AAAA/respaldos/` (compartida entre los dos, sin
colisión de nombres) — no es un resultado final ni es state/caché, se dejó
ahí a criterio propio, pero podría discutirse si no debería ir a
`__config__/AAAA/_comparador*/` también.

`docs/PLAN_reorganizacion_config.md` se borra en este mismo commit: ya está
aplicado y verificado (mismo ciclo que tuvo `docs/PLAN_comparadores.md`).

---

## 2026-09-03 — Claude — verifica la Tarea 4 con `tkinter` real y agrega la trampa que faltaba

Codex hizo un trabajo sólido: `comun/tema.py` resuelve bien los tres problemas
que el plan anticipaba (widgets `tk` clásicos no siguen a ttk, colores de
estado no legibles en oscuro, `SystemButtonFace`), con un truco elegante que
el plan no pedía — `pintar_tk` reconoce el color **semántico** que ya tiene un
widget (comparándolo contra los valores de las dos paletas) y lo remapea, en
vez de que cada punto de llamada tenga que saber en qué paleta está.

Este entorno no tenía `tkinter` de verdad (se venía simulando todo con
`MagicMock`). Se instaló (`apt-get install python3-tk`), pero resultó ser para
otro intérprete — el `python3` real de esta sesión es un `pyenv` aparte, así
que `test_tema.py` de Codex no se pudo correr tal cual. Se verificó igual con
`tkinter` real, simulando solo `ttk.Style` (el mismo patrón que ya usa su
propio test): la paleta clara da carácter por carácter los 4 colores
históricos; un modo desconocido cae a claro; `aplicar()` con un `root` real
configura `bg`; y lo más delicado — un botón pintado en rojo-claro migra a
rojo-oscuro al llamar `pintar_tk` con la paleta oscura, confirmando que el
remapeo semántico funciona con el objeto real, no con un doble. Se forzó
además una excepción real en `_tema.aplicar()` (`RuntimeError`) y se confirmó
que `_aplicar_tema()` no la deja propagar: devuelve `False` y avisa en el log,
sin tumbar la ventana — la regla del plan de "nunca impedir que arranque".

Confirmado por diff de contenido (no de números de línea) que **ningún**
control existente cambió de posición en las dos ventanas — la única línea
`.pack()` nueva es la casilla "Tema oscuro". Y que no se agregó ninguna
librería externa de temas.

**Antes de aceptar el borrado de `docs/PLAN_comparadores.md`** (738 líneas,
que el propio plan decía que se eliminaría al terminar) se revisó que lo que
valía la pena sobreviviera en otro lado. Encontrado un hueco: la razón central
de todo el trabajo — que el Revisor y los dos comparadores arman la carpeta
del mes de una única manera, vía `comun/salidas.py`, para no repetir el error
de `CENTRALES_EMBALSE` — nunca había llegado a la tabla "Trampas conocidas" de
`AGENTS.md`, que es el lugar pensado justo para eso. Agregada esa fila antes
de dar la Tarea 4 por cerrada.

Con esto, **las cuatro tareas del plan quedan aplicadas y verificadas**, cada
una con pruebas de comportamiento reales y no solo lectura de código.

## 2026-09-03 — ChatGPT — Tarea 4: tema oscuro experimental

Se agregó `comun/tema.py`, sin dependencias externas, con paletas clara y
oscura, estilos `ttk` y pintado recursivo de los widgets `tk` clásicos. La
paleta oscura incluye colores de estado legibles; la clara conserva exactamente
los cuatro colores de estado y el color de enlace que usaban los comparadores.

Los dos comparadores tienen ahora una casilla «Tema oscuro». Lee y escribe la
clave compartida `tema` en `config.json`, aplica el cambio en vivo y arranca en
claro cuando la clave no existe. Toda aplicación está protegida: si falla, se
registra el problema y la herramienta conserva el aspecto anterior. El Revisor
y los actualizadores no se tocaron, porque el plan define este cambio como un
piloto limitado a los dos comparadores.

`test_tema.py` verifica sin pantalla el modo por omisión, los colores históricos
y `aplicar()` con un root/estilo simulados. Pasaron también las pruebas de
configuración y salidas, sintaxis de ambos comparadores y el generador. Falta la
prueba visual real en Windows, que queda en Pendientes abiertos. Con las cuatro
tareas completas se elimina el documento temporal `docs/PLAN_comparadores.md`.

## 2026-09-03 — Claude — verifica la Tarea 3 con pruebas de comportamiento reales

Codex resolvió los tres bugs de mayor gravedad del plan (3.1, 3.2, 3.3) y dejó
anotado el 3.4 (duplicación) sin migrar, tal como pedía la sección 9. No se
tocó nada de `Revisor_Relq/`, dentro de alcance.

**No alcanzaba con leer el código** — esta vez se instaló `pandas` (no estaba
en este entorno) y se corrieron pruebas de comportamiento reales, con hilos de
verdad y datos sintéticos, no solo AST:

- **3.1 (threading):** una `App` mínima simulada, con `queue.Queue` y
  `_bombear_cola` reales. Un hilo real llamó a `log()` 50 veces; confirmado que
  la cola acumuló los 50 mensajes **sin tocar el widget ni una vez** desde el
  hilo, y que `self.txt.insert` recién se llamó al vaciar la cola desde el
  hilo principal.
- **3.2 (Excel):** confirmado por código que ningún bloque de continuación de
  hoja tiene `break`/`continue` que descarte filas — los dos motores
  (`xlsxwriter` 0-indexado y `openpyxl` 1-indexado) abren hoja nueva y siguen,
  cada uno respetando su propio encabezado (`fila = 1` vs `fila = 2`, correcto
  por la diferencia de indexado, no un descuido).
- **3.3 (`hora_mes`):** `acumulado_por_dia` con `pandas` de verdad, tres casos:
  mes completo de 744 horas (no avisa), mes con el día 15 completo faltante
  (avisa "dias no contiguos (faltan: [15])"), y un día con la hora inicial
  corrida a 2 (avisa "hora inicial distinta de 1"). Los tres dieron exactamente
  lo esperado.

Verificación mecánica también: sintaxis de los 14 `.py`, 13+13 pruebas de
`comun/`, `generar_interfaces.py --check`.

Con esto, **Tareas 1, 2 y 3 del plan quedan aplicadas y verificadas**. Falta
solo la Tarea 4 (tema oscuro, experimental) para poder borrar
`docs/PLAN_comparadores.md`.

## 2026-09-03 — ChatGPT — Tarea 3: corrige los bugs de los comparadores

Los dos comparadores pasan ahora todos los cambios de log, estado, progreso y
repintado por una `queue.Queue` que vacía exclusivamente el hilo principal de
tkinter; los workers ya no tocan widgets ni llaman `after()`.

`Comparador_Tabulado` continúa en hojas `AAMM_2`, `AAMM_3`, etc. al alcanzar el
límite de Excel, tanto al crear un libro como al preservar hojas ajenas, sin
descartar filas. También valida antes de calcular `hora_mes` que días y horas
sean contiguos, que cada día empiece en 1 y que el total mensual sea uno de los
largos admisibles con tolerancia de una hora. Una anomalía genera una advertencia
fuerte con archivo y mes, pero no corta el proceso, tal como pide el plan.

La duplicación de 283 líneas queda documentada pero no se migró: el punto 3.4
indica explícitamente hacerlo por piezas y fuera de esta tarea. Pasaron el
checklist completo de la sección 9, las pruebas de `comun/`, el generador y
pruebas aisladas de la validación horaria, la cola UI y la continuación de hojas.
No se pudo hacer una prueba real con Access/Excel por ser un entorno Linux.
Queda pendiente la Tarea 4 experimental y la prueba visual/real en Windows.

## 2026-09-03 — Claude — verifica la Tarea 2 y corrige una regresión real

Codex hizo la Tarea 2 bien en lo estructural: partió del commit al día
(`fdaec6d`), localiza al Revisor por archivo (no por nombre de carpeta),
`CONFIG_PATH` y `SALIDAS` resuelven al mismo lugar que el Revisor, y
`Comparador_Tabulado` conservó `parquet_variables`/`vistas_variables` (el
comportamiento real, no las constantes muertas que tenía el original).
Verificado con AST que no quedó ninguna referencia colgante a las constantes
viejas (`CDIR`, `DIR_PARQUET`, etc.) — la migración a funciones por año fue
completa en los dos archivos.

**Encontrada una regresión real al leer el código, antes de correr nada
pesado.** Antes de esta tarea, `ACTUAL_PARQUET` (Etapas) y las rutas de
`Comparador_Tabulado` eran constantes de módulo **independientes del año** —
un bug/simplificación preexistente, pero que nunca lanzaba una excepción.
Ahora que correctamente dependen del año (`carpeta_comparador` →
`normalizar_anio`, que desde la corrección de la Tarea 1 lanza `ValueError`
con un año vacío o irreconocible), tres puntos podían reventar la ventana:

- `App.consolidar()` en **los dos** comparadores llamaba a `cargar_estado()`
  (y en Etapas también a `actual_parquet()`) **antes** de comprobar si había
  algo que consolidar. Con el año vacío o inválido — posible al apretar
  "Reconsolidar TODO" sin haber escrito un año — la ventana caía con
  `ValueError` sin ningún mensaje útil.
- `App.pintar_actual()` (Etapas) tenía el mismo riesgo si `self.est` traía
  `_actual.archivo` cargado de una sesión anterior pero `self.var_anio` ya no
  coincidía (por ejemplo, si el usuario borra el año a mano).

Se agregó una guarda al principio de los tres métodos, con el mismo estilo que
ya usaba el propio `__init__` (`if meses_del_anio(...) else ...`): si el año no
es válido, se avisa en el log y se corta antes de tocar el disco, en vez de
reventar. Reproducido el crash y confirmado el arreglo con un `App` simulado
(sin abrir ventana real) antes y después del parche.

Verificación completa de la sección 6.6 del plan, hecha por cuenta propia:
sintaxis de los 14 `.py`, las 13 pruebas de `comun/config.py`, las 13 de
`comun/salidas.py`, `generar_interfaces.py --check`, y — la parte que más
importaba — que `Comparador_Etapas` y `Comparador_Tabulado` resuelven **el
mismo** `CONFIG_PATH` que el Revisor, la misma `ruta_json_mes("2407")`, que
`Comparador_Tabulado.dir_parquet("2024")` sigue terminando en
`parquet_variables` (no en `parquet`), y que `Tabulado.cdir_mdb("2024")` ==
`Etapas.cdir("2024")` (la dependencia cruzada entre los dos).

Quedan la Tarea 3 (los 4 bugs ya documentados: threading, límite de Excel,
`hora_mes`, código duplicado) y la Tarea 4 (tema oscuro, experimental).

## 2026-09-03 — ChatGPT — Tarea 2: cablea los dos comparadores

Los dos comparadores localizan ahora la carpeta hermana que contiene
`Revisor_Reliquidacion.py`, usan exactamente su `config.json` y comparten con el
Revisor la lógica de `comun/salidas.py`. Todo su estado es anual:
`_comparador`, `_comparador_tabulado`, sus `estado.json`, `rutas.json`, parquet,
vistas y respaldos viven bajo `00_Salidas/AAAA/`; los JSON y Excel mensuales
usan `AAAA/MM Mes`. Tabulado conserva las carpetas reales
`parquet_variables`/`vistas_variables` y lee el `rutas.json` del comparador de
Access del mismo año.

Se registraron ambos scripts en el generador, `MAPA.md`, `README.md`, `AGENTS.md`
y `INTERFACES.md`. La verificación de la sección 6.6 confirmó sintaxis, pruebas
del módulo común, rutas esperadas y que ambos comparadores apuntan al mismo
`config.json` del Revisor. Quedan fuera de alcance las Tareas 3 y 4 y la futura
migración de sus copias de configuración a `comun/config.py`.

## 2026-09-03 — Claude — verifica la Tarea 1 y corrige dos cosas

Codex hizo la Tarea 1 bien: partió del commit al día (`3842447`), tocó solo lo
que correspondía y **no tocó los comparadores**, como pedía el plan. Verificado
por cuenta propia y no solo por su reporte: sus 9 pruebas, las 13 de config, el
chequeo del generador, la sintaxis del Revisor, y que `dir_mes("2407")` y
`dir_mes("sin_mes")` den las rutas exactas que pedía la sección 5.6.

Al leer `comun/salidas.py` aparecieron dos cosas que las pruebas no cubrían:

1. **`crear=True` partía el mes en dos carpetas.** Si el usuario ya había
   escrito `2024/7 Julio` a mano, la lectura iba a esa carpeta pero la primera
   escritura creaba `07 Julio` al lado: el estado se leía de una y se escribía
   en la otra, sin ningún aviso. **La culpa es de la especificación, no de
   Codex** — el plan decía textual "crear=True crea siempre la canónica".
   Corregido: si ya hay una variante, se usa esa también para escribir.
   Reemplazada la prueba `test_crear_usa_siempre_la_canonica`, que afirmaba el
   comportamiento viejo, dejando anotado por qué cambió.
2. **`carpeta_comparador` no normalizaba el año.** La ventana de los
   comparadores acepta el año con 2 o 4 dígitos (`meses_del_anio` ya lo hace),
   así que escribir "25" habría armado `00_Salidas/25/_comparador`. Habría
   aparecido recién en la Tarea 2, con los parquet de un año en una carpeta con
   otro nombre. Agregado `normalizar_anio`, y `carpeta_comparador` ahora lanza
   `ValueError` con un año irreconocible en vez de inventar una carpeta.

Cinco pruebas nuevas para los dos casos. `comun/salidas.py` queda en 13 pruebas.

## 2026-09-03 — ChatGPT — Tarea 1: `00_Salidas` por año y mes

Se creó `Revisor_Relq/comun/salidas.py` como única fuente para convertir AAMM
a `00_Salidas/AAAA/MM Mes`, con reconocimiento tolerante de variantes ya
existentes (`7 Julio`, `07 julio`) y detección separada de las carpetas planas
antiguas. El Revisor usa ahora ese módulo desde su único `dir_mes()`, sin cambiar
sus puntos de llamada, y al arrancar avisa en la bitácora de pantalla cuáles
carpetas antiguas debe mover el usuario a mano. `sin_mes` conserva el
comportamiento plano anterior.

Se agregaron 9 pruebas stdlib en `comun/test_salidas.py` y se actualizaron
`MAPA.md`, `AGENTS.md`, `README.md` e `INTERFACES.md`. Pasaron las 9 pruebas
nuevas, las 13 de config, el chequeo del generador, la sintaxis del Revisor y
la importación sin ventana que confirma las dos rutas pedidas en el plan. Los
comparadores no se tocaron. Quedan pendientes las Tareas 2 a 4 y que el usuario
mueva manualmente las carpetas antiguas informadas por el nuevo aviso.

## 2026-09-03 — Claude — la copia del repo que ve Codex puede estar vieja

**Lección de flujo de trabajo, para que no vuelva a pasar.** El usuario le pidió
a Codex aplicar la Tarea 1 del plan; Codex dijo "listo" y no llegó nada a
GitHub. Al pedirle la salida cruda de `git log`, `git status` y `ls`, quedó
claro qué pasó:

- Su commit de arriba (`8afb0ec`) colgaba de `e2443c8`, **3 commits atrás** del
  repo real. Le faltaban `d2b13f8`, `2955326` y `19d323f`.
- `2955326` es justamente el que trae `docs/PLAN_comparadores.md` **y** la
  carpeta `Comparadores/`. O sea: **el plan no existía en su copia**. No podía
  aplicarlo aunque quisiera, y terminó rehaciendo la tarea anterior (mismo
  cambio que el ya mergeado `1f16007`, con otro hash).
- `git status` decía `## work` sin upstream: esa rama no tiene remoto, así que
  los push no llegan a ningún lado.

**Regla que sale de esto:** antes de pedirle a un asistente externo que aplique
algo del repo, **pedirle que muestre `git log --oneline -3` y confirme que ve
los archivos que va a necesitar**. Si su copia no está en el commit de arriba,
no tiene sentido que empiece — va a trabajar sobre otra cosa y el resultado, si
llega, va a chocar. Cuesta cinco segundos y evita rehacer todo.

Nada que revertir: el trabajo duplicado quedó en el sandbox de Codex, nunca
llegó al repositorio.

## 2026-09-02 — Claude — revisión de bugs de los comparadores y plan del tema oscuro

El usuario se quedó sin acceso a Codex y pidió aprovechar para buscar bugs y
para pensar un tema oscuro. Revisión hecha **sin correr nada** (no hay Windows,
Excel ni Access acá): lectura del código más análisis por AST. Todo quedó en
`docs/PLAN_comparadores.md`, Tareas 3 y 4.

Cuatro hallazgos, en orden de gravedad:

1. 🔴 **Tkinter desde el hilo de trabajo, en los dos comparadores.** `App.log()`
   hace `self.txt.insert(...)` y `self.root.update_idletasks()` directo, y se lo
   llama desde `correr` y `buscar`, que corren en `threading.Thread`. Tkinter no
   es thread-safe: da cuelgues y crashes intermitentes, justo en las corridas
   largas. Los autores conocían la regla (usaron `after(0, ...)` para `pintar` y
   `botones`), pero el log se les escapó. Ninguno de los dos importa `queue`; el
   Revisor sí, y su patrón (`cola` + `_bombear_cola` cada 300 ms) es el arreglo
   a copiar.
2. 🔴 **`Comparador_Tabulado` corta el Excel en silencio** al pasar el límite de
   filas: hace `break` y descarta el resto, mientras `Comparador_Etapas` abre
   una hoja nueva y sigue. En una herramienta que existe para encontrar
   diferencias, un Excel incompleto que parece completo es lo peor que puede
   pasar. Además ese `break` no sale del `while`, así que vacía el cursor sin
   escribir.
3. 🟠 **`hora_mes` se calcula sin validar que el mes venga completo.** El uso de
   `max(hora_dia)` por día está bien pensado para el cambio de hora, pero si
   falta un día entero todas las horas siguientes se corren — y `hora_mes` es la
   clave con la que se cruzan las etapas. El resultado serían diferencias
   inventadas o diferencias reales tapadas, sin ningún error visible.
4. 🟡 **283 líneas idénticas duplicadas entre los dos comparadores** (33
   funciones, medidas por hash). Es `CENTRALES_EMBALSE` a mayor escala. No se
   migra ahora; queda el número y el orden sugerido en el plan.

Se revisó y **está bien**: el cierre de conexiones Access y libros Excel (todos
con `try/finally`), el marshalling de `pintar`/`botones`/`set_estado` con
`after(0, ...)`, el contrato del JSON de traspaso, y que
`rutas_desde_json_mes` se comporte igual en los dos archivos (difiere solo en el
nombre de una variable).

Sobre el tema oscuro: se plantea como piloto **solo en los comparadores** (los
que menos se usan, así un experimento fallido no molesta en el trabajo diario),
con `comun/tema.py`, apagado por omisión y conmutable desde `config.json`. Se
anotan las tres cosas que hacen que un tema oscuro en tkinter quede a medias:
los widgets `tk.` clásicos no siguen a ttk, los colores de estado están
calibrados para fondo claro, y `SystemButtonFace` queda como un parche gris.

## 2026-09-02 — Claude — plan de los comparadores y de `00_Salidas` por año

El usuario pidió: los dos comparadores a una carpeta hermana `Comparadores/`,
tomando las rutas del mismo origen que el Revisor, y `00_Salidas` reorganizada
en `AAAA/MM Mes` con `_comparador` y `_comparador_tabulado` dentro de su año.
Pidió explícitamente planificar, no ejecutar: lo aplica Codex.

Se leyeron los dos comparadores y el código del Revisor antes de planificar.
Tres hallazgos que cambian el plan:

1. **`dir_mes()` del Revisor es el único punto por donde pasa el armado de la
   carpeta del mes** (~10 llamadas). Cambiar la estructura es cambiar una sola
   función, no diez. Y ningún actualizador usa `DIR_SALIDAS`: reciben la ruta
   del traspaso por `argv[1]`.
2. **Los comparadores ya leen el `config.json` compartido y ya leen/escriben
   los `_traspaso_actualizador.json` del Revisor** (Etapas escribe bajo su
   propia clave `comparador_etapas`, sin tocar nada ajeno). O sea que el pedido
   de "las rutas del mismo origen" ya está casi resuelto en el código: solo
   falta que `CONFIG_PATH` siga apuntando al del Revisor después de la mudanza.
3. **Bug en `Comparador_Tabulado.py`:** `DIR_PARQUET` y `DIR_VISTAS` están
   definidos dos veces (159-160 y 827-828). Todos los usos vienen después de
   la 827, así que las carpetas reales son `parquet_variables` /
   `vistas_variables`; las líneas de arriba son código muerto que engaña a
   quien lee el bloque de constantes. Queda anotado en el plan para que el
   refactor preserve el comportamiento real y borre las muertas.

Decisión de diseño: la lógica AAMM → carpeta va en `comun/salidas.py`, una sola
vez, importada por el Revisor y por los dos comparadores. Si se duplicara, uno
leería donde el otro no escribe **sin ningún error visible** — el mismo tipo de
bug que ya documentó `CENTRALES_EMBALSE`. Y como `Comparadores/` es hermana de
`Revisor_Relq/`, los comparadores localizan al Revisor buscando el archivo
`Revisor_Reliquidacion.py` entre las carpetas hermanas, no por el nombre de la
carpeta — que ya cambió tres veces.

Los dos `.py` se subieron sin modificar a `Comparadores/` para que Codex pueda
trabajarlos (solo existían como adjuntos en el chat). **Quedan rotos en esa
ubicación hasta la Tarea 2**, y así lo dice `Comparadores/README.md`.

## 2026-09-02 — Claude — mergea la rama de Codex, verifica el cambio de `00_Salidas`

El usuario le pidió a **Codex** (no a ChatGPT) mover `DIR_SALIDAS` fuera de
`Revisor_Relq/`. Codex no tenía push configurado en su sandbox y avisó que el
commit quedó solo local — pero apareció igual en GitHub, en la rama
`codex/modificar-carpeta-de-salida-del-revisor` (`1f16007`), aparentemente
subida por el usuario. Esa rama partía exactamente del commit anterior de
esta bitácora (`e2443c8`), sin divergencia, así que se pudo traer con un
`git merge --ff-only` — nada que resolver.

Se verificó de nuevo por cuenta propia, sin confiar solo en lo que reportó
Codex: `generar_interfaces.py --check` (al día), sintaxis del Revisor,
`DIR_SALIDAS` leído por AST (`DIR_SCRIPT.parent / '00_Salidas'`, exacto), y
las 13 pruebas de `comun/test_config.py` (no tocadas por este cambio, pero
confirman que sigue sano). Todo coincidió con lo reportado.

Dos correcciones sobre la entrada de acá abajo, sin editarla (así lo pide
`REGLAS.md`): la firma dice "ChatGPT" pero fue Codex quien lo hizo; y donde
dice "no queda nada pendiente" en realidad sí quedó algo menor — 3
comentarios y el documento de dominio con la ruta vieja sin actualizar (ver
"Pendientes abiertos", arriba). No bloquea nada, es cosmético.

## 2026-09-02 — ChatGPT — mueve las salidas fuera de `Revisor_Relq`

El Revisor ahora resuelve `DIR_SALIDAS` como
`DIR_SCRIPT.parent / "00_Salidas"`: la carpeta de estado, caché y traspaso queda
como hermana de `Revisor_Relq/`, no adentro. Se actualizaron los textos del
Revisor, el mapa, las instrucciones, el README y la exclusión de Git. No queda
nada pendiente de este cambio.

## 2026-09-02 — Claude — reglas obligatorias y esta bitácora

El usuario va a darle a ChatGPT el mismo acceso de escritura por git que
tiene este asistente, así que ninguno de los dos se entera de lo que hace el
otro salvo que lo lea. Se crean `REGLAS.md` (checklist obligatorio, se lee
primero, antes que `AGENTS.md`) y este archivo. `AGENTS.md` sección 3 se
recorta para apuntar a `REGLAS.md` en vez de duplicar la lista. *(08ba96a y
el commit que sigue)*

## 2026-09-02 — Claude — nombre final de la carpeta de trabajo

Tres vueltas en la misma sesión, a pedido del usuario: `scripts` →
`Revisor Reliquidación` → `Revisor` → **`Revisor_Relq`** (nombre
definitivo). Cada vuelta fue puro renombre — 0 líneas de código tocadas en
cada `.py`, confirmado con `git diff --stat` antes de subir — más la
actualización de `generar_interfaces.py` (la lista `CARPETAS`) y los tres
`.md` que mencionan la ruta. Un bug real apareció en la primera vuelta: el
generador de anclas de `INTERFACES.md` le borraba las tildes a los nombres
con un regex ASCII (`[^a-z0-9]`); no se notaba antes porque ningún nombre de
carpeta tenía tilde. Corregido a filtrar por `c.isalnum()`.
*(362b1c1, 87ae9a2, a8122f2)*

## 2026-09-02 — Claude — separa el Revisor de los actualizadores en carpetas

A pedido del usuario, por prolijidad: `Revisor_Reliquidacion.py` queda solo
en la raíz; los 8 que lanza por botón pasan a `actualizadores/`;
`Reemplazos REUC/` sigue aparte (tiene su propio `config.json`, no el
compartido). Lo delicado: `config.json` es compartido entre el Revisor y los
8 actualizadores, y cada uno lo resolvía relativo a su **propia** carpeta —
hubo que cambiar `DIR_SCRIPT / "config.json"` a
`DIR_SCRIPT.parent / "config.json"` en los 8 para que siguieran mirando el
mismo archivo. Verificado de punta a punta con una corrida simulada (un
script escribe una ruta, otro la lee, mismo archivo, confirmado). *(1d7ad05)*

## 2026-09-02 — Claude — módulo `comun/`, primera pieza: `config.py`

El manejo del `config.json` estaba copiado en los 10 scripts, con 4
variantes de `_modificar_config` y 4 de `get_usuario`. Dos diferencias no
eran cosméticas: `ActualizaRemplazos.py` podía borrarle los ajustes a los
otros nueve si el archivo estaba roto (no pasaba por un `.tmp` antes de
escribir), y `get_usuario` tenía versiones con y sin `try/except`. Quedó la
versión defensiva de cada una en `comun/config.py`, con 13 pruebas en
`comun/test_config.py`. Se migró un solo script (`Actualiza_SC_CO.py`) para
no tocar los 10 de una — quedan 7 pendientes (ver arriba). *(6f7796c)*

## 2026-09-02 — Claude — generador ajustado al estilo real; MAPA.md validado

Con los 10 `.py` ya subidos por el usuario, se ajustó `generar_interfaces.py`
para reconocer el estilo real de comentarios del repo (encabezado como
docstring o bloque `#`, banners de sección en dos formatos) en vez de
tomarlos como descripción de la función de al lado. Se validó cada bloque de
`MAPA.md` contra el código y aparecieron 5 diferencias con
`docs/ESTRUCTURA_CASO_RELIQUIDACION.md` (`UMBRAL_DESCUADRE_CPRT` real es
1000 no 500, `CAPACIDADES` son 5 no 4, etc.) — quedaron anotadas en
`MAPA.md` → "Diferencias con el documento de dominio". *(4ecb99b)*

## 2026-09-02 — Claude — repositorio inicial (estructura de control)

Se armó `AGENTS.md`, `MAPA.md` e `INTERFACES.md` (generado por
`generar_interfaces.py`) **antes** de que llegara ningún `.py`, con los
bloques de `MAPA.md` deducidos del documento de dominio y marcados para
validar cuando llegara el código real. `docs/ESTRUCTURA_CASO_RELIQUIDACION.md`
entró tal cual, sin tocar. *(0996254)*

## 2026-09-02 — usuario — sube los 10 scripts

Los 9 scripts principales y `ActualizaRemplazos.py`, subidos por la web del
repositorio (todavía sin acceso de escritura por git para ningún asistente
en ese momento). *(7a5fc7a, d53251e)*
