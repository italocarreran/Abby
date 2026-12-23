# `Revisor_Relq/` — la carpeta del Revisor

```
Revisor_Reliquidacion.py         ← se abre para un mes horario
Revisor_Reliquidacion_15min.py   ← se abre para un mes de 15 minutos
__Horario__/                     ← lo que ocupa el horario
__15min__/                       ← lo que ocupa el de 15 minutos
Herramientas/                    ← actualizador, comparadores y otras utilidades
__comun__/                       ← código común, también de los comparadores
__config__/                      ← ajustes y datos intermedios (no va a GitHub)
00_Salidas/                      ← resultados, por AAAA/MM Mes (no va a GitHub)
```

`__Horario__/` y `__15min__/` tienen la misma forma: `actualizadores/` (los que el
Revisor lanza por botón), `Reemplazos REUC/` y `revisor/` (componentes internos,
no se ejecutan).

Toda configuración vive
en `__config__/`: `config.json` es compartido por los dos Revisores,
sus actualizadores y los comparadores; `reemplazos_reuc.json` es de los
Reemplazos REUC.

`Actualiza_Energia.py` y `Actualiza_Access_P9.py`, en `__Horario__/actualizadores/`,
importan el motor de `Actualiza_Data_Access.py` — los tres tienen que quedar en la
misma carpeta.

Después de subir o modificar cualquier `.py`, correr `generar_interfaces.py` (en la
raíz del repositorio) y subir también el `INTERFACES.md` resultante.
