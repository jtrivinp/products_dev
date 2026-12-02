# Changelog

## Pendiente de versión - 2026-12-02

- Retención: se restablece el matching de partidas abiertas sin exigir base ni indicativo; ambos campos siguen determinando el ajuste y la etiqueta.
- Consolidación: se conserva una propuesta completa únicamente si ninguna de sus partidas se asignó antes a otra regla.
- Entrada: se reconocen archivos `.XLSX` y `.XLSM` con extensiones en mayúsculas.

## 0.1.0 - 2026-11-05

- Motor determinista de Retención, Domiciliadas y Más/Menos refactorizado.
- GUI Windows con configuración externa, trazabilidad y logs por ejecución.
- Excel de resultados y visor HTML local.
- Baseline de regresión VIP/GPC documentada y tests con datos externos.
