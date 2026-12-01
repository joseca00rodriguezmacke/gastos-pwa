# Guía para agentes (Codex, Claude, etc.)

App personal de gastos en guaraníes (Gs, sin decimales). Este repo es **público**: nunca subas tokens, URLs privadas del backend, claves ni datos personales reales.

## Estructura
- `web/` — PWA en JavaScript puro (sin build). `app.js`, `index.html`, `styles.css`, `sw.js` (service worker), publicada en GitHub Pages por `.github/workflows/pages.yml` al hacer push a `main`.
- `apps-script/Code.gs` — backend en Google Apps Script (planilla de Google). **No se despliega solo** (ver abajo).
- `tests/` — pruebas QA del backend: `node --test tests/escenarios.test.js` (ejecutan `Code.gs` real con imitaciones de Google y datos inventados).

## Reglas para no romper nada
1. **Antes de empezar:** `git pull origin main`. Otro agente puede haber cambiado algo.
2. Trabajá en una rama `codex/<tema>` y abrí un PR a `main`; no hagas push directo a `main` ni reescribas historia (`--force`).
3. Cambios chicos y enfocados; no reformatees ni renombres archivos sin necesidad.
4. Si tocás `apps-script/Code.gs`: corré `node --test tests/escenarios.test.js`; todo debe pasar. Si agregás comportamiento, agregá su escenario en `tests/escenarios.test.js`.
5. Si tocás algo de `web/`: subí `VERSION` en `web/sw.js` (ej. `gastos-v17` → `gastos-v18`) para que los celulares tomen la versión nueva. Verificá sintaxis con `node --check web/app.js`.
6. Todo en español (textos de la app, comentarios, commits).
7. Mantener compatibilidad: las hojas de la planilla y sus columnas (`HOJAS` en `Code.gs`) solo se amplían agregando columnas al final, nunca se reordenan.

## Reglas de negocio importantes
- Gastos = lo pagado con tarjeta (Apple Pay del iPhone, SMS de GNB/Continental), transferencias por mail (Familiar/GNB) y lo cargado a mano. Las fuentes se **unen** (no duplicar la misma compra).
- Facturas de Retail S.A. (Superseis/Stock) **no son gastos**: solo sirven para el tope mensual de Gs 4.000.000 del descuento de funcionario.
- Transferencias entre cuentas propias del titular no cuentan (ni gasto ni ingreso).
- "Por revisar" y lo "pagado por otro" (`tercero`) no suman a los totales.
- La IA (Gemini) nunca debe bloquear el registro de avisos: corre en segundo plano y tiene freno si está saturada.

## Desplegar el backend (lo hace el dueño)
Apps Script no se actualiza con git. Después de mergear cambios en `Code.gs`: abrir el proyecto de Apps Script → pegar el `Code.gs` nuevo → Guardar → Implementar → Gestionar implementaciones → Editar → Versión nueva → Implementar (misma URL).
