// Pruebas de js/time.js y js/stats.js. Ejecutar: node --test tests/*.test.mjs
import test from 'node:test';
import assert from 'node:assert/strict';
import { dayKey, hourOf, dayLabel } from '../js/time.js';
import { computeStats } from '../js/stats.js';

test('las fechas van en hora de España, también pasada la medianoche', () => {
  assert.equal(dayKey('2026-12-06T23:30:00Z'), '2026-12-07');   // 00:30 en España
  assert.equal(hourOf('2026-12-06T23:30:00Z'), 0);
  assert.equal(dayKey('2026-07-01T22:30:00Z'), '2026-07-02');   // horario de verano
  assert.equal(dayLabel('2026-12-06'), 'Domingo, 6 de diciembre');
});

test('estadísticas: ingresos, propinas, unidades y anuladas', () => {
  const sales = [
    { id: '1', dayId: 'd1', createdAt: '2026-12-06T19:10:00Z', method: 'cash', totalCents: 1000, tipCents: 100, items: [{ name: 'Bocata', qty: 2, lineTotalCents: 1000, unitCostCents: 200 }] },
    { id: '2', dayId: 'd1', createdAt: '2026-12-06T20:05:00Z', method: 'card', totalCents: 500, items: [{ name: 'Agua', qty: 1, lineTotalCents: 500, unitCostCents: null }] },
    { id: '3', dayId: 'd1', createdAt: '2026-12-06T20:30:00Z', method: 'cash', totalCents: 700, status: 'void', items: [{ name: 'Bocata', qty: 1, lineTotalCents: 700 }] },
  ];
  const days = [{ id: 'd1', openedAt: '2026-12-06T17:00:00Z', closedAt: '2026-12-07T00:00:00Z', diffCents: 0 }];
  const st = computeStats(sales, [], [{ name: 'Bocata', visible: true }, { name: 'Cerveza', visible: true }], days);
  assert.equal(st.count, 2);
  assert.equal(st.income, 1500);
  assert.equal(st.tips, 100);
  assert.equal(st.units, 3);
  assert.equal(st.voidCount, 1);
  assert.equal(st.voidAmount, 700);
  assert.equal(st.cash.income, 1000);
  assert.equal(st.card.income, 500);
  assert.equal(st.peak.h, 20);                                 // 20:10 en España
  assert.deepEqual(st.notSold, ['Cerveza']);
  assert.equal(st.cost.complete, false);                       // al Agua le falta el coste
  assert.equal(st.byDay[0].income, 1500);
});
