// Ejecutar con Playwright instalado y Chrome local: node tests/fusion.e2e.cjs
// Todo el tráfico se intercepta en el navegador. No se conecta a Google.
const { chromium } = require('playwright');
const assert = require('node:assert/strict');
const path = require('node:path');
const { crearBackend } = require('./arnes');

async function probar(browser, ancho) {
  const b = crearBackend();
  const mes = b.ctx.normalizarFecha('').slice(0, 7);
  const filas = b.hojas.Gastos;
  const demoras = [37, 38, 42, 53, 57, 61, 62];
  for (const [i, demora] of demoras.entries()) {
    const hora = String(10 + Math.floor(demora / 60)).padStart(2, '0') + ':' + String(demora % 60).padStart(2, '0');
    const base = mes + '-10 ';
    filas.appendRow([base + '10:00', 10000 + i, 'Local ' + i, 'GNB APPLE', 'Otros', 'applepay', 'a' + i, 'Viaje', '']);
    filas.appendRow([base + hora, 10000 + i, 'Local ' + i, 'GNB TC *1111', 'Otros', 'sms', 's' + i, '', '']);
  }
  const ctx = await browser.newContext({ viewport: { width: ancho, height: 820 }, serviceWorkers: 'block', timezoneId: 'America/Asuncion' });
  const page = await ctx.newPage();
  page.setDefaultTimeout(4500);
  const errores = [];
  page.on('pageerror', e => errores.push(e.message));
  let cancelar = true, rechazar = true, avisos = 0;
  page.on('dialog', async d => {
    if (d.type() === 'alert') { avisos++; await d.accept(); }
    else if (cancelar) { cancelar = false; await d.dismiss(); }
    else await d.accept();
  });
  await page.route('**/*', async route => {
    const req = route.request();
    const url = new URL(req.url());
    if (url.origin !== 'http://localhost:8765') return route.abort();
    if (url.pathname === '/api') {
      const datos = req.method() === 'POST' ? req.postDataJSON() : null;
      if (datos?.accion === 'fusionarDuplicado' && rechazar) {
        rechazar = false;
        return route.fulfill({ json: { ok: false, error: 'Acción desconocida' } });
      }
      const json = datos ? b.post(datos) : b.get(Object.fromEntries(url.searchParams));
      if (json.estado) delete json.estado.fusionarDuplicados;
      return route.fulfill({ json });
    }
    const archivo = url.pathname === '/' ? 'index.html' : url.pathname.slice(1);
    return route.fulfill({ path: path.join(__dirname, '../web', archivo) });
  });
  await page.goto('http://localhost:8765/');
  const click = s => page.locator(s).first().click();
  const esperar = n => page.waitForFunction(n => document.querySelector('#estado span').textContent === 'Al día' &&
    (n === 0 ? document.querySelector('#alertaDup').hidden : document.querySelector('#alertaDupTit').textContent.startsWith(n + ' ')), n);
  await click('[data-vista=ajustes]');
  await page.fill('#cfgUrl', 'http://localhost:8765/api');
  await page.fill('#cfgToken', b.token);
  await click('#btnConectar');
  await click('[data-vista=inicio]');
  await esperar(7);
  await click('#alertaDup');
  const fusionar = '#listaDup .primario';
  assert.equal(await page.locator(fusionar).count(), 7);
  await click(fusionar);
  assert.equal(b.gastos().length, 14);
  await click(fusionar);
  await esperar(7);
  assert.equal(avisos, 1);
  assert.equal(b.gastos().length, 14);
  await page.locator('#hojaDup [data-cerrar]').last().click();
  await page.waitForSelector('#hojaDup', { state: 'hidden' });
  await click('#alertaDup');
  await click('#listaDup .link');
  await click(fusionar);
  await esperar(6);
  assert.ok(b.gastos().some(g => g.id === 'a0' && g.tarjeta && g.etiqueta === 'Viaje' && g.origen.includes('sms')));
  for (let n = 5; n >= 1; n--) {
    await click(fusionar);
    await esperar(n);
  }
  await ctx.setOffline(true);
  await page.waitForFunction(() => !navigator.onLine);
  await click(fusionar);
  await page.waitForSelector('#alertaDup', { state: 'hidden' });
  assert.equal(b.gastos().length, 8);
  await ctx.setOffline(false);
  await esperar(0);
  assert.equal(b.gastos().length, 7);
  await page.reload();
  await esperar(0);
  await click('[data-vista=movimientos]');
  assert.equal(await page.locator('#listaMov li').count(), 7);
  assert.equal((await page.innerText('#movTotal')).replace(/\D/g, ''), '70021');
  // Dos compras del mismo importe que el detector no propuso.
  for (const [id, hora] of [['x', '08:00'], ['y', '19:00']]) {
    b.post({ id, fecha: mes + '-11 ' + hora, comercio: 'Prueba ' + id, monto: 25000, origen: 'manual' });
  }
  await click('#estado');
  await page.waitForFunction(() => document.querySelectorAll('#listaMov li').length === 9);
  await click('#listaMov li');
  await click('#btnFusionar');
  await click(fusionar);
  await page.waitForFunction(() => document.querySelectorAll('#listaMov li').length === 8 &&
    document.querySelector('#estado span').textContent === 'Al día');
  assert.equal(b.gastos().length, 8);
  assert.equal((await page.innerText('#movTotal')).replace(/\D/g, ''), '95021');
  assert.deepEqual(errores, []);
  await ctx.close();
  console.log('Fusión verificada en Chrome a ' + ancho + ' px');
}
(async () => {
  const browser = await chromium.launch({ channel: 'chrome', headless: true });
  try {
    for (const ancho of [390, 1280]) await probar(browser, ancho);
  } finally { await browser.close(); }
})().catch(e => { console.error(e); process.exitCode = 1; });
