'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const { crearBackend } = require('./arnes');

function aviso(id, origen, minutos, cambios = {}) {
  const fecha = new Date(Date.UTC(2025, 0, 31, 23, 30 + minutos)).toISOString().slice(0, 16).replace('T', ' ');
  return { id, origen, fecha, monto: 36000, comercio: 'Café Central', tarjeta: 'GNB', ...cambios };
}

test('2.424 combinaciones de demora, orden, banco, comercio, monto y reenvíos', () => {
  const variantes = [
    [{}, 90], [{ comercio: 'CAFE CENTRAL' }, 90],
    [{ tarjeta: 'Continental' }, -1], [{ monto: 36001 }, -1],
    [{ comercio: 'Café Norte' }, 30], [{ tarjeta: '' }, 30],
  ];
  for (let demora = 0; demora <= 100; demora++) {
    for (const primero of ['applepay', 'sms']) {
      for (const [cambios, limite] of variantes) {
        for (const reenviar of [true, false]) {
          const b = crearBackend();
          const par = [aviso('a', 'applepay', 0), aviso('s', 'sms', demora, cambios)];
          if (primero === 'sms') par.reverse();
          for (const gasto of par) assert.equal(b.post({ accion: 'guardar', gasto }).ok, true);
          if (reenviar) assert.equal(b.post({ accion: 'lote', lineas: par.map(g => JSON.stringify(g)).join('\n') }).ok, true);
          const gastos = b.gastos();
          const contexto = JSON.stringify({ demora, primero, cambios, reenviar });
          assert.equal(gastos.length, demora <= limite ? 1 : 2, contexto);
          if (gastos.length === 1) assert.equal(gastos[0].origen, par.map(g => g.origen).join('+'), contexto);
          assert.equal(gastos.reduce((s, g) => s + g.monto, 0), demora <= limite ? 36000 : 36000 + (cambios.monto || 36000), contexto);
        }
      }
    }
  }
});

test('Dos candidatos tardíos se dejan para revisión', () => {
  const b = crearBackend();
  for (const g of [aviso('a', 'applepay', 0), aviso('b', 'applepay', 10), aviso('s', 'sms', 62)]) b.post(g);
  assert.equal(b.gastos().length, 3);
});

test('Reenvíos de dos fusiones encadenadas no recrean filas', () => {
  const b = crearBackend();
  const gastos = [aviso('a', 'manual', 0), aviso('b', 'manual', 10), aviso('c', 'manual', 20)];
  gastos.forEach(g => b.post(g));
  for (const [id, duplicado] of [['b', 'a'], ['c', 'b']]) {
    assert.equal(b.post({ accion: 'fusionarDuplicado', id, duplicado }).ok, true);
  }
  gastos.slice(0, 2).forEach(g => b.post(g));
  assert.deepEqual(b.gastos().map(g => g.id), ['c']);
});

test('Reenviar el Atajo conserva categoría y fuentes tras editar', () => {
  const b = crearBackend();
  const ap = { ...aviso('', 'applepay', 0), momento: '2025-01-31 23:30:25' };
  const inicial = b.post(ap).gasto;
  b.post(aviso('b', 'sms', 62));
  b.post({ accion: 'guardar', gasto: { ...b.gastos()[0], categoria: 'Salud' } });
  b.post(ap);
  assert.equal(b.gastos()[0].id, inicial.id);
  assert.equal(b.gastos()[0].origen, 'applepay+sms');
  assert.equal(b.gastos()[0].categoria, 'Salud');
});

test('No se fusionan montos modificados, identificadores iguales ni filas ajenas', () => {
  const b = crearBackend();
  b.post(aviso('a', 'manual', 0));
  b.post(aviso('b', 'manual', 2, { monto: 40000 }));
  for (const duplicado of ['a', 'b', 'ya-borrado']) {
    assert.equal(b.post({ accion: 'fusionarDuplicado', id: 'a', duplicado }).ok, false);
  }
  assert.equal(b.gastos().length, 2);
});

test('Dos tarjetas distintas del mismo banco no se fusionan automáticamente', () => {
  const b = crearBackend();
  b.post(aviso('a', 'applepay', 0, { tarjeta: 'GNB *1234' }));
  b.post(aviso('b', 'sms', 45, { tarjeta: 'GNB *4321' }));
  assert.equal(b.gastos().length, 2);
  const r = b.post({ accion: 'fusionarDuplicado', id: 'a', duplicado: 'b', monto: 10000, montoDuplicado: 10000 });
  assert.equal(r.ok, false);
  assert.equal(b.gastos().length, 2);
});
