# `Revisor_Relq/Herramientas/`

`Actualizar_desde_GitHub.py` trae los cambios del repositorio (ver el `README.md`
de la raíz).

De un mes, cada una con su ventana: `Consolidado_tabulado.py` (compara dos
versiones del Consolidado Tabulado), `Paga-Recibe_planilla01.py` (compara dos
cuadros de pago) y `Exporta_Retiros.py` (filtra `Retiros_h.parquet` y lo pasa a
Excel).

Dos herramientas anuales, parte de la reliquidación pero fuera del circuito
mensual del Revisor:

- `Comparador_Etapas.py` compara los `.mdb` de Definitivo, Rpre y Rdef.
- `Comparador_Tabulado.py` compara los Consolidados Tabulados y reutiliza el
  `rutas.json` del primer comparador.

Los dos usan `../__config__/config.json` e importan el paquete `../__comun__/`.
Estado, rutas, parquet y vistas quedan en `__config__/AAAA/_comparador*`; los JSON
mensuales, en `__config__/AAAA/MM Mes/`. Solo los Excel mensuales y anuales se
guardan en `00_Salidas/`.
