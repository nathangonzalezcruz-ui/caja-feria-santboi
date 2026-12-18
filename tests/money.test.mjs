// Pruebas de js/money.js. Ejecutar: node --test tests/*.test.mjs
import test from 'node:test';
import assert from 'node:assert/strict';
import { parseEuros, formatEuros, centsToInput, priceOrder, computeCash, paymentsOf, splitEqual } from '../js/money.js';

test('parseEuros acepta los formatos habituales', () => {
  assert.equal(parseEuros('10'), 1000);
  assert.equal(parseEuros('10,5'), 1050);
  assert.equal(parseEuros('10.50 €'), 1050);
  assert.equal(parseEuros(' 0,05 '), 5);
  assert.equal(parseEuros('100000'), 10_000_000);
});

test('parseEuros rechaza lo que no es un importe', () => {
  for (const t of ['', '   ', null, undefined, 'abc', '-5', '1,234', '10,555', '100000,01']) assert.equal(parseEuros(t), null, String(t));
});

test('formato en euros y para campos de texto', () => {
  assert.equal(formatEuros(850).replace(/\s/g, ' '), '8,50 €');
  assert.equal(formatEuros(null), '—');
  assert.equal(centsToInput(850), '8,50');
  assert.equal(centsToInput(undefined), '');
});

test('priceOrder suma líneas, precios especiales y descuentos', () => {
  const products = [{ id: 'a', name: 'Bocata', priceCents: 500, costCents: 200 }, { id: 'b', name: 'Agua', priceCents: 150 }];
  const r = priceOrder([{ productId: 'a', qty: 2 }, { productId: 'b', qty: 1, priceOverride: 100 }], products);
  assert.equal(r.totalCents, 1100);
  assert.equal(r.units, 3);
  assert.equal(r.discountCents, 50);
  assert.equal(r.canCharge, true);
});

test('priceOrder no deja cobrar con productos sin precio o eliminados', () => {
  const r1 = priceOrder([{ productId: 'x', qty: 1 }], []);
  assert.equal(r1.canCharge, false);
  const r2 = priceOrder([{ productId: 'a', qty: 1 }], [{ id: 'a', name: 'Nuevo' }]);
  assert.equal(r2.canCharge, false);
  assert.equal(priceOrder([], []).canCharge, false);
});

test('priceOrder: combo con elección y producto personalizado', () => {
  const products = [{ id: 'm', name: 'Menú', priceCents: 900 }];
  const r = priceOrder([
    { productId: 'm|cola', qty: 1, choice: { names: ['Cola'] } },
    { productId: 'c1', qty: 1, custom: { name: 'Extra', priceCents: 250 } },
  ], products);
  assert.equal(r.lines[0].name, 'Menú (Cola)');
  assert.equal(r.totalCents, 1150);
});

test('computeCash: cambio y propinas', () => {
  assert.equal(computeCash({ totalCents: 850, givenCents: 1000, tipMode: 'none' }).changeCents, 150);
  const all = computeCash({ totalCents: 850, givenCents: 1000, tipMode: 'all' });
  assert.deepEqual([all.tipCents, all.changeCents, all.valid], [150, 0, true]);
  const part = computeCash({ totalCents: 850, givenCents: 1000, tipMode: 'partial', tipPartialCents: 50 });
  assert.deepEqual([part.tipCents, part.changeCents], [50, 100]);
  assert.equal(computeCash({ totalCents: 850, givenCents: 1000, tipMode: 'partial', tipPartialCents: 200 }).valid, false);
  assert.equal(computeCash({ totalCents: 850, givenCents: 500, tipMode: 'none' }).valid, false);
  assert.equal(computeCash({ totalCents: 850, givenCents: null, tipMode: 'none' }).valid, false);
});

test('paymentsOf: venta normal y cuenta dividida', () => {
  assert.equal(paymentsOf({ method: 'cash', totalCents: 500 })[0].amountCents, 500);
  assert.equal(paymentsOf({ payments: [{ method: 'card', amountCents: 300 }, { method: 'cash', amountCents: 200 }] }).length, 2);
});

test('splitEqual reparte exacto, los céntimos sobrantes a los primeros', () => {
  assert.deepEqual(splitEqual(1000, 3), [334, 333, 333]);
  assert.equal(splitEqual(1001, 7).reduce((a, b) => a + b), 1001);
});
