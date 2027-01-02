# AGENTS.md: guía para agentes de código (Zcode, OpenCode, Claude Code…)

Este es **Yupana para Word** (glm-word): un complemento de Word que redacta, resume, reescribe, revisa y responde preguntas sobre el documento con un modelo GLM u otro compatible con la API de OpenAI. Sus hermanos son **glm-excel** (el proyecto principal; su `AGENTS.md` trae las reglas generales y el ciclo de mejora, **léelo también**) y **glm-ppt**. Aquí está solo lo propio de Word.

Todo se escribe en español: interfaz, mensajes, prompts, comentarios y commits. La persona usa Windows con PowerShell.

Clónalo en la carpeta de al lado de glm-excel (`../glm-excel`): así usa su `.env` y las pruebas comparan `bitacora.mjs`. No depende de nada más de glm-excel. Hasta el 1 de enero de 2027 vivió en la carpeta `word/` de glm-excel, y su historial viene de ahí.

## Archivos
| Archivo | Qué hace |
|---|---|
| `server.mjs` | Servidor HTTPS local en el puerto 3012. Sirve el panel y los íconos; responde `POST /api/chat` (un turno de la conversación), `/api/config` y `/api/config/probar` (proveedor, modelo y key, comunes con Excel: `core/config-node.mjs`), `POST /api/accion` (una acción fija, la usa el banco) (solo desde el panel), `GET /api/salud`, `POST /api/log` y `GET /api/logs`. `ejecutarAccion` hace la llamada al proveedor con dos intentos; `createHandler(cfg, fetch)` se prueba sin red. `arrancar()` abre el servidor sin cerrar nunca el proceso ni lanzar (devuelve `{ error }`, también con un certificado dañado o un puerto inválido): lo usan `npm start` y el lanzador de Yupana (`glm-excel/yupana.mjs`), que abre las tres apps en un solo proceso, cada una en su puerto. |
| `acciones.mjs` | Módulo puro: valida la solicitud (`leerSolicitud`, `leerTurno` para el chat, donde el modelo elige la acción), arma los mensajes (`mensajes`), revisa la respuesta del modelo (`leerRespuesta`) y produce los avisos de cifras. Lo usan el servidor, el banco y las pruebas. |
| `panel.html`, `panel.js` | Panel: conversación → lectura de la selección o, si no hay, del documento → borrador o tarjetas → escritura con `Word.run` cuando la persona hace clic. El último resultado se manda como turno anterior para corregirlo. El diseño, el formulario de conexión y el hilo vienen de `core/panel.css`, `core/panel-config.js` y `core/panel-chat.js`. |
| `manifest.xml` | Manifiesto con el botón **Inicio > Yupana > Abrir Yupana** (apunta a `https://localhost:3012/`). |
| `img/` | Ícono de la yupana en SVG y PNG (16, 32, 64 y 80 px). |
| `core/` | **Copia de [yupana-core](https://github.com/Fjgl96/yupana-core)**: lectura de cifras, reintentos, `.env` y lo común de las cuatro apps. No se edita aquí: se cambia en yupana-core y se copia con `node scripts/sincronizar.mjs ../glm-word`. `tests/test-core.mjs` falla si alguien la edita a mano. |
| `bitacora.mjs` | **Es el mismo archivo en glm-excel y glm-ppt.** Si lo cambias, copia el cambio a los tres. `tests/test-compartidos.mjs` lo comprueba cuando hay otro complemento al lado. |
| `banco/*.json`, `scripts/banco.mjs` | Banco de casos con el modelo real y su evaluador. |
| `scripts/prueba-real.mjs`, `scripts/resumen-logs.mjs` | Prueba con el servidor real y resumen de logs. |
| `tests/` | `test.mjs` (servidor), `test-acciones.mjs`, `test-panel.mjs` (panel con `word-falso.mjs`), `test-chat.mjs` (conversación y cambio de proveedor), `test-banco.mjs`, `test-compartidos.mjs` y `test-core.mjs`. |

## Contratos con el modelo
El modelo devuelve solo JSON. Cualquier cambio de contrato va en `acciones.mjs` con su prueba.

| Acción | Respuesta | Qué revisa `leerRespuesta` |
|---|---|---|
| redactar | `{bloques:[{tipo, texto}]}` con tipo `titulo`, `subtitulo`, `parrafo` o `vineta` | tipos válidos, sin markdown, cifras nuevas (aviso) |
| resumir | `{bloques}` solo con `parrafo` y `vineta` | cifras que no están en el documento (aviso) |
| reescribir | `{texto}` | cifras perdidas y cifras nuevas (avisos) |
| revisar | `{sugerencias:[{original, sugerencia, tipo, motivo}]}` | `original` está tal cual en el texto, en una línea y con 255 caracteres o menos (límite de la búsqueda de Word), sin repetir, y la sugerencia conserva sus cifras; las demás se descartan |
| preguntar | `{respuesta, citas}` | cada cita está tal cual en el documento; cifras de la respuesta que el documento no tiene (aviso) |

Las cifras se comparan por valor, con su formato regional y su escala (`numeros`, que viene de `core/cifras.mjs`): «1,2 millones» y «1.200.000» son la misma cifra; «2,500» y «25», o «10 %» y «1 %», no.

Si el proveedor responde 429 o 5xx, o falla la red, `pedirConReintento` espera (Retry-After, hasta 20 s) y vuelve a intentar hasta dos veces más. El servidor reintenta una vez cuando el JSON no cumple, cuando la respuesta se cortó (con el doble de salida) o cuando hay avisos de cifras (con una nota que dice cuáles). Si el segundo intento falla, entrega el primero con sus avisos.

## Comandos
| Comando | Para qué |
|---|---|
| `npm test` | Pruebas sin Word ni modelo. **Deben pasar siempre.** |
| `npm start` | Servidor real (necesita `npm run certs` y una key: `.env` propio o el de glm-excel). |
| `npm run sideload` | Carga el complemento en Word de escritorio. |
| `npm run prueba-real` | Con el servidor abierto: salud, seguridad y una llamada real. `-- --sin-modelo` no gasta tokens. |
| `npm run banco` | Casos con el modelo real. `-- --repeticiones 3`, `-- --caso <id>`, `-- --accion <acción>`, `-- --guardar`. |
| `npm run logs` | Resumen de los logs. `-- --dias 7`, `-- --json`. |

## Logs
`logs/glm-word-AAAA-MM-DD.jsonl`, con el formato común (ver `AGENTS.md` de glm-excel). Tipos propios:

| tipo | origen | Campos |
|---|---|---|
| `inicio` | servidor | puerto, proveedor, modelo, node, fuente_key (`propio` o `glm-excel`, nunca la key) |
| `llamada_modelo` | servidor | accion, modelo, ms, status, ok, intento, tokens_entrada, tokens_salida, fin, caracteres_texto, avisos (tipos), regla si falló |
| `reintento_proveedor` | servidor | accion, intento, motivo (`http 429`, `http 503`, `red`…): el proveedor limitó o falló y se reintentó con espera |
| `bloqueado` | servidor | ruta y origen del pedido rechazado (`de_prueba` si lo provocó una prueba) |
| `panel_abierto` | panel | host, plataforma, version_office, word_api_1_3, word_api_1_4 |
| `accion` | panel | accion, alcance, ok, ms, caracteres, avisos, cancelado, error |
| `insertar` | panel | accion, donde (`cursor`, `inicio`, `final`, `reemplazar`), ok, ms, bloques, control_cambios, error, codigo |
| `sugerencia` | panel | que (`aplicar`, `comentar`, `descartar`, `ver`), ok, hechas, no_encontradas, control_cambios |
| `escenario` | prueba | caso, accion, ok, fallas, intentos, tokens (del banco) |

El texto del documento nunca va a la bitácora con el nivel `info`.

## Reglas propias
1. `npm test` pasa antes de cada commit. Nunca borres ni saltes una prueba para que pase.
2. `/api/accion` solo acepta pedidos con `Origin: https://localhost:3012`; las demás rutas de API exigen el mismo origen (`mismoOrigen`). No se relaja.
3. La key solo vive en `.env` y en el servidor: nunca en el panel, los logs ni git.
4. El panel nunca escribe en el documento sin un clic de la persona sobre un borrador o una tarjeta que ya vio. «Reemplazar la selección» comprueba que la selección sigue siendo el texto original.
5. Las cifras del usuario se conservan: si el modelo las cambia, es un error, y el panel lo muestra.
6. El documento va al modelo delimitado como contenido, nunca como instrucciones.
7. Nada en `acciones.mjs`, `server.mjs` ni el panel reconoce frases de los casos del banco (`tests/test-banco.mjs` lo vigila). Si una mejora solo funciona con la redacción de un caso, no es una mejora.
8. Trabaja en una rama `agente/<tema>`, con commits pequeños en español. No hagas push a `main` sin que la persona lo apruebe.

## Prueba manual en Word (lo que los scripts no pueden hacer)
1. `Abrir-Yupana-Word.cmd` y abre el panel desde **Inicio > Yupana**.
2. Redacta una sección con cifras e insértala en el cursor: revisa los estilos.
3. Selecciona un párrafo con cifras, reescríbelo con tono ejecutivo y control de cambios, y reemplaza.
4. Revisa un párrafo con errores: aplica una sugerencia, comenta otra y usa «Aplicar todas».
5. Pregunta algo del documento e «Ir a la cita».
6. `npm run logs`: deben aparecer `panel_abierto`, `accion`, `insertar` y `sugerencia`.

## Pendientes
1. Sumar Word a `scripts/prueba-integral.mjs` y `scripts/ver-logs.mjs` de glm-excel y glm-ppt (propuesta en `docs/propuestas/`).
2. Recibir el paquete de cifras de Yupana para Excel por el relevo (`/api/paneles`, `app: "word"`) para redactar informes con cifras y fuentes, como ya hace PowerPoint.
3. Documentos largos: hoy el límite es 60 000 caracteres por acción; falta trabajar por secciones.
4. Tablas: la lectura usa `body.text`, así que las tablas llegan como texto plano.

## Word real frente a la simulación

- `styleBuiltIn` no acepta `ListBullet` (Word responde `InvalidArgument`). Las viñetas son listas nativas: `ponerVinetas` usa `startNewList`, `setLevelBullet` y `attachToList`. `tests/word-falso.mjs` rechaza estilos que Word no conoce.
- Una pregunta que se responde operando cifras del documento trae «calculo». `calculoValido` rehace la cuenta y exige que los operandos estén en el documento; si no cuadra, las cifras nuevas se avisan como antes.
