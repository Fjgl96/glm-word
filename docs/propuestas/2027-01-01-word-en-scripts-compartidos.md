# Sumar Yupana para Word a la prueba integral y al resumen de logs compartidos
- Fecha: 2027-01-01 · Autor: Claude (Opus 5.5) · Repos: todos
- Estado: propuesta
- Prioridad: impacto 2 · esfuerzo 1

## Evidencia
`scripts/prueba-integral.mjs` y `scripts/ver-logs.mjs` son iguales en glm-excel y glm-ppt y solo conocen esos dos complementos: `REPOS` tiene `glm-excel` y `glm-ppt`, y `ver-logs` lee `../glm-excel/logs` y `../glm-ppt/logs`. Los logs de Word (`logs/glm-word-*.jsonl`) quedan fuera del resumen conjunto.

## Problema
Con tres complementos, el resumen conjunto y la prueba integral no ven Word. Mientras tanto, Word trae su propio `npm run prueba-real` y `npm run logs`, que no se comparan con los otros dos.

## Cambio propuesto
1. Agregar `glm-word` (puerto 3012) a `REPOS` y a los grupos de `prueba-integral.mjs`, con `--solo word`.
2. Agregar `../glm-word/logs` a las carpetas de `ver-logs.mjs` y una tabla `word` como la de `ppt` (tipos `accion`, `insertar`, `sugerencia`).
3. Copiar los dos archivos a los tres repositorios en el mismo ciclo y extender `tests/test-compartidos.mjs`.

## Cómo se verifica
`test-compartidos` pasa en los tres; `npm run logs` muestra una sección de Word después de usar el panel.

## Riesgos
Ninguno de seguridad. Es el mismo archivo en tres lugares: si se copia a uno solo, la prueba de compartidos falla (es lo que se quiere).

## Revisión
