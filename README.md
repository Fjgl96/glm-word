# Yupana para Word

**Un asistente de IA dentro de Word, gratis y open source, que trabaja con el modelo que tú elijas.** Redacta secciones, resume, reescribe con otro tono, revisa ortografía y estilo, y responde preguntas sobre tu documento. Tu API key y tus documentos se quedan en tu PC: solo el texto que eliges se manda a tu proveedor.

Es el tercer complemento de la familia Yupana, junto a [Yupana para Excel](https://github.com/Fjgl96/glm-excel) y [Yupana para PowerPoint](https://github.com/Fjgl96/glm-ppt). La yupana era el tablero de cuentas de los incas; el ícono es su dibujo de casillas y semillas.

## Qué hace

| Acción | Sobre qué | Qué te devuelve |
|---|---|---|
| **Redactar una sección** | Tu pedido, con la selección o el documento como contexto si quieres | Título, subtítulos, párrafos y viñetas con los estilos de Word (Título 1, Título 2, Normal, Lista con viñetas) |
| **Resumir** | La selección o todo el documento | Viñetas, un párrafo o un resumen ejecutivo, para insertar en el cursor o al inicio |
| **Reescribir con otro tono** | La selección (o el documento) | La versión nueva en tono formal, ejecutivo, cercano, simple o persuasivo, para reemplazar la selección |
| **Revisar ortografía y estilo** | La selección o todo el documento | Una tarjeta por sugerencia: la aplicas, la dejas como comentario de Word, la ves en el documento o la descartas. También «Aplicar todas» |
| **Preguntar al documento** | La selección o todo el documento | La respuesta con citas literales del documento; «Ir a la cita» la selecciona |

Reglas que cumple siempre:

- **Nada se escribe en el documento sin tu clic.** Todo llega primero como borrador editable o como tarjeta.
- **Tipo de documento.** En Redactar, elige memo de crédito, informe mensual de gestión o acta de comité. También puedes dejar la redacción general. Aporta los datos del caso y revisa los pendientes antes de insertar.
- **Sentido y respaldo.** Al reescribir, Yupana busca cambios de moneda, unidad, signo, concepto, negación y repeticiones. En los resúmenes permite omitir partidas, pero avisa si desaparece parte de una serie de pagos iguales. Al preguntar, contrasta los importes con las cinco citas que puede mostrar. Son señales para revisar el original y pueden equivocarse con frases ambiguas.
- **Conserva tus cifras.** Si al reescribir se pierde o cambia una cifra, o un resumen trae una cifra que el documento no tiene, el servidor le pide al modelo que lo corrija. Si sigue mal, el panel te lo avisa con las cifras exactas.
- **Control de cambios opcional.** Marca la casilla y cada cambio que haga Yupana queda como revisión de Word, para aceptarlo o rechazarlo. Tu modo de control de cambios vuelve a como estaba.
- **No reemplaza otro texto por error.** Si moviste la selección después de generar, «Reemplazar la selección» se niega y te avisa.
- **Las citas y las correcciones existen de verdad.** Las sugerencias cuyo texto original no está en el documento se descartan, igual que las citas que no aparecen tal cual.
- **Tu documento no da órdenes.** El texto se manda al modelo como contenido delimitado; si trae una instrucción escondida, no se sigue.

## Con qué modelo funciona

Con cualquier proveedor compatible con la API de OpenAI (`/chat/completions`). No necesita tool calling.

| Proveedor | `LLM_BASE_URL` | Ejemplo de `LLM_MODEL` |
|---|---|---|
| Z.ai (GLM), por defecto | `https://api.z.ai/api/paas/v4` | `glm-5.4` |
| DeepSeek | `https://api.deepseek.com/v1` | `deepseek-chat` |
| OpenRouter | `https://openrouter.ai/api/v1` | `z-ai/glm-4.6` |
| Ollama en tu PC | `http://localhost:11434/v1` | `qwen2.5:14b` |

## Instalación en Windows

Necesitas Word de Microsoft 365 (WordApi 1.3; los comentarios y el control de cambios piden WordApi 1.4) y [Node.js](https://nodejs.org) 20.6 o posterior.

1. **Configuración:** si ya usas Yupana para Excel, no hace falta nada: el servidor usa el `.env` de `glm-excel` si clonas este repositorio en la carpeta de al lado:
   ```powershell
   git clone https://github.com/Fjgl96/glm-word.git
   ```
   Las dos carpetas, `glm-excel` y `glm-word`, tienen que quedar juntas. Si no, o si quieres otro modelo para Word:
   ```powershell
   Copy-Item .env.example .env
   notepad .env
   ```
2. **Certificados:** la primera vez, en esta carpeta, `npm run certs`.
3. **Abrir:** doble clic en `Abrir-Yupana-Word.cmd`. Arranca el servidor (HTTPS local, puerto 3012) si no está corriendo y carga el complemento en Word. Si la carpeta está junto a `glm-excel`, arranca Yupana completo: Excel, Word y PowerPoint en un solo proceso y una sola ventana. El botón queda en **Inicio > Yupana > Abrir Yupana**.

A mano: `npm start` en una terminal y `npm run sideload` en otra.

## Pruebas, banco y logs

- `npm test`: pruebas del servidor, de las acciones y del panel con un Word simulado. No necesitan Word ni modelo.
- `npm run prueba-real`: con el servidor abierto, revisa salud, seguridad y hace una llamada real al modelo. Con `-- --sin-modelo` no gasta tokens.
- `npm run banco`: corre los casos de `banco/` con el modelo real y revisa sus expectativas (cifras, extensión, citas, correcciones esperadas, instrucciones escondidas). `-- --repeticiones 3` es la medición normal, `-- --caso <id>` o `-- --accion <acción>` filtran y `-- --guardar` escribe el informe en `docs/pruebas/`.
- `npm run logs`: resumen de los logs (`logs/`, no se suben a git). Por defecto no guardan el texto de tus documentos; `LOG_NIVEL=debug` agrega los pedidos, solo para pruebas.

Para agentes de código (Zcode, OpenCode, Claude Code): ver `AGENTS.md`.

## Licencia

MIT.
