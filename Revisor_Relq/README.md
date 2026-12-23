# `Revisor_Relq/` — la carpeta del Revisor

```
Revisor_Reliquidacion.py         ← se abre para un mes horario
Revisor_Reliquidacion_15min.py   ← se abre para un mes de 15 minutos
Horario/                         ← lo que ocupa el horario
15min/                           ← lo que ocupa el de 15 minutos
```

`Horario/` y `15min/` tienen la misma forma: `actualizadores/` (los que el
Revisor lanza por botón), `Reemplazos REUC/` y `revisor/` (componentes internos,
no se ejecutan).

El código común vive afuera, en `../__comun__/`. Toda configuración vive también
afuera, en `../__config__/`: `config.json` es compartido por los dos Revisores,
sus actualizadores y los comparadores; `reemplazos_reuc.json` es de los
Reemplazos REUC.

`Actualiza_Energia.py` y `Actualiza_Access_P9.py`, en `Horario/actualizadores/`,
importan el motor de `Actualiza_Data_Access.py` — los tres tienen que quedar en la
misma carpeta.

Después de subir o modificar cualquier `.py`, correr `generar_interfaces.py` (en la
raíz del repositorio) y subir también el `INTERFACES.md` resultante.
