# Scout Studio · mapa para Claude

Leer esto antes de tocar nada. Gasti (Argentina, español rioplatense, «vos») quiere **archivos completos listos para pegar**, nunca solo la línea a cambiar. No usa GitHub: los cambios los sube Claude (si GitHub no está conectado a Claude, por el Chrome de Gasti, en la página «Upload files» del repo).

Scout Studio es un proyecto propio de Gasti, **separado de Independiente**: no usar colores ni marca del CAI.

## Qué es
Web de scouting de fútbol. Datos de Sofascore guardados en un Google Sheet («Scout Studio · Datos Sofascore») por un Apps Script; la página está publicada en Vercel (**scout-studio-arg.vercel.app**), que sirve este repo tal cual (sin compilación). Cada cambio que llega a `main` se publica solo en 1 o 2 minutos.

## Archivos
| Archivo | Qué es |
|---|---|
| `index.html` | Estructura de la página, barra superior y la conexión con Apps Script (`window.SCOUT_API` = URL /exec; `google.script.run` simulado con `fetch` POST `{fn,args}`). Carga los 3 scripts de abajo en orden. |
| `estilos.css` | Todos los estilos (claro/oscuro, ficha tipo FotMob, informes en slides 1280×720). |
| `seed.js` | Jugadores de ejemplo con fotos (`window.__SEED_DB`). Casi nunca se toca. |
| `conexion.js` | Capa de datos: `window.GAS(fn,...args)` (promesa), base de jugadores/notas (`players`, `notes` en la hoja `_docs`), carga de ligas Sofascore con caché en IndexedDB, subida de imágenes y PDFs a Drive. Simula la API `window.claude.use('db'|'assets'|'downloads')`. |
| `app.js` | Toda la app. Secciones marcadas con `/* ---------- nombre ---------- */` (buscar por ese texto, no por número de línea). |
| `apps-script/` | Copia del backend que corre en Apps Script (ver abajo). **Si se cambia acá, Gasti tiene que pegarlo en Apps Script y publicar una versión nueva.** |

## Secciones de app.js
- Al principio: métricas (`SM`, `SDEF`, `MD`), `mval` (valor x90), `peers`/`pct` (percentiles por liga o todas, mismo puesto, ≥450'), `buildSofa` (filas compactas → jugadores), estado global `S`.
- `almacenamiento` · `navegación` (`setView`, pestañas, portada) · `listado` (filtros, tabla) · `filtro por métricas`
- `ficha` (`renderFichaS` jugador Sofascore, `renderFichaM` jugador cargado a mano) · `jugadores parecidos` · `canchita de posiciones`
- `Comparar` = `renderComparar` (radar, tabla, `dispersión`)
- `informes` (`renderInforme`, `slideHTML`, `buildPdf` con html2canvas + jsPDF)
- `Análisis Wyscout` (Excel individual → informe) · `Comparar Wyscout`
- `Chat con la base` · `sincronizar con el Sheet` (pantalla Datos: `datosHTML`)
- `temporadas`: selector de temporada compartido por Comparar, Informes y la ficha. `S.temp` = '' (actual) | `y|2025` | `n|2025|Torneo Apertura`. `tv(p)` devuelve el jugador en esa temporada (o null). Los jugadores de otra temporada llevan `__t` y `__ds` y `peers`/`pct` los comparan contra su propia temporada. También agrega el panel «Temporadas anteriores» en Datos.
- `inicio`: arranque.

## Datos (Apps Script + Sheet)
- Hoja `Jugadores`: una fila por jugador·liga·temporada (`id` = `sofaId|ut|season`), stats de Sofascore en JSON. La llena la actualización automática (lunes y jueves 4–5 h) y el botón «Actualizar». Solo trae la temporada actual de cada liga.
- Hoja `Temporadas`: temporadas anteriores, las llena `Temporadas.gs` («Traer» en Datos).
- Otras hojas: `_cola`, `_colaTemp`, `Meta`, `_docs` (jugadores a mano y notas), `Fotos365`.
- La página llama funciones `api*` por POST (doPost). `Code.gs` no tiene doPost: el original (con lista fija de funciones permitidas) está en otro archivo del proyecto de Apps Script que no está copiado acá. `Temporadas.gs` (último archivo) trae su propio doPost que permite cualquier `api*`, y es el que vale.
- En `Jugadores` hay filas con `season` = `base` (carga inicial del 28/10/2026, sin temporada conocida). `apiLiga` las mezcla con las actuales; el selector de temporadas las ignora.
- Funciones que usa la página: `apiMeta`, `apiLiga(nombre)`, `apiDocs`, `apiSet`, `apiDelete`, `apiSubirImg`, `apiGuardarPdf`, `apiProxyImgs`, `apiFotos`, `apiFotos365`, `apiLigas`, `apiAgregarLiga`, `apiActualizar`, `apiEstado`, `apiAuto`, `apiTemporadas`, `apiLigaTemp(nombre, seasonId)`, `apiTraerTemporada(ut, seasonId)`, `apiEstadoTemp`.
- Sofascore: temporadas en `/api/v1/unique-tournament/{ut}/seasons`; jugadores de una temporada en `/unique-tournament/{ut}/season/{id}/statistics?limit=100&offset=…&accumulation=total&group=summary`; stats de jugador en `/player/{id}/unique-tournament/{ut}/season/{id}/statistics/overall`.

## Cómo trabajar
1. Clonar el repo (es público): `git clone --depth 1 https://github.com/Gaston-Independiente/scout-studio`.
2. Buscar la sección con `grep -n` y leer solo eso.
3. Probar en local con Playwright (Chrome está en `/usr/bin/google-chrome`): servir los archivos con `page.route` y simular `script.google.com` devolviendo `{ok:true,result:...}`.
4. Subir los archivos cambiados a `main` y verificar en scout-studio-arg.vercel.app.
5. Si cambia algo de `apps-script/`, darle a Gasti el archivo completo y los pasos (Extensiones → Apps Script → pegar → Implementar → Administrar implementaciones → editar → Nueva versión).
6. Al terminar, actualizar este archivo si cambió la estructura.
