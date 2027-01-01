# Propuestas de mejora

Una propuesta por archivo: `AAAA-MM-DD-<tema-corto>.md`. Agrega además una línea en `INDICE.md`. Las escriben los agentes (Zcode, OpenCode, Claude) o personas, siguiendo el ciclo de `AGENTS.md`.

## Plantilla
```markdown
# <Título en una línea>
- Fecha: AAAA-MM-DD · Autor: <agente y modelo, o persona> · Repos: glm-word | todos
- Estado: propuesta | en curso (rama agente/...) | hecha (commit ...) | descartada (motivo)
- Prioridad: impacto 1-3 · esfuerzo 1-3

## Evidencia
Qué se midió y con qué comando: cifras del resumen de logs, pruebas que fallan, errores textuales y cuántas veces aparecen.

## Problema
Qué pasa, a quién afecta y por qué importa. Una sola causa por propuesta.

## Cambio propuesto
Archivos y funciones que cambian, y cómo. Si hay una alternativa mínima, también.

## Cómo se verifica
La prueba nueva o existente que lo demuestra, y la señal del log que debería bajar (p. ej. «dar_formato baja de 30 % a menos de 5 % de fallas»).

## Riesgos
Qué podría romperse. ¿Toca alguna regla de seguridad? Si es así, la propuesta no se implementa sin revisión humana.

## Revisión
(El otro agente o una persona: de acuerdo / en desacuerdo, y por qué.)
```
