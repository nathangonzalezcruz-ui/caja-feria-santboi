// Pruebas de js/settle.js (reparto final). Ejecutar: node --test tests/*.test.mjs
import test from 'node:test';
import assert from 'node:assert/strict';
import { allocate, settle, CAJA, PEND } from '../js/settle.js';

const partners = [['susana', 1250], ['loli', 1250], ['nathan', 2500], ['oscar', 2500], ['david', 2500]]
  .map(([id, pctBp]) => ({ id, name: id, pctBp }));
const total = rows => rows.reduce((a, r) => a + r.receivesCents, 0);

test('allocate suma siempre exactamente el total', () => {
  const pcts = partners.map(p => p.pctBp);
  for (const t of [0, 1, 7, 9999, 123457, -1, -20000, -12345]) assert.equal(allocate(t, pcts).reduce((a, b) => a + b, 0), t, String(t));
  assert.deepEqual(allocate(100, [3334, 3333, 3333]), [34, 33, 33]);
});

test('beneficio: cada socio recupera lo que pagó y se lleva su porcentaje', () => {
  const r = settle(partners, [{ totalCents: 100000, tipCents: 2000 }], [{ partnerId: 'nathan', amountCents: 20000 }]);
  assert.equal(r.profitCents, 82000);
  const n = r.rows.find(x => x.id === 'nathan');
  assert.equal(n.paidCents, 20000);
  assert.equal(n.profitShareCents, 20000);          // 25 % de 80.000
  assert.equal(n.tipShareCents, 500);               // 25 % de 2.000
  assert.equal(r.rows.find(x => x.id === 'susana').gainCents, 10250);
  assert.equal(total(r.rows), r.totalToShare);
  assert.equal(r.check, true);
});

test('pérdidas: se reparten según los porcentajes', () => {
  const r = settle(partners, [{ totalCents: 10000 }], [{ partnerId: 'nathan', amountCents: 30000 }]);
  assert.equal(r.productProfitCents, -20000);
  assert.deepEqual(r.rows.map(x => x.profitShareCents), [-2500, -2500, -5000, -5000, -5000]);
  assert.equal(r.check, true);
});

test('gastos de la caja y pendientes de pago no se devuelven a ningún socio', () => {
  const r = settle(partners, [{ totalCents: 50000 }], [
    { partnerId: CAJA, amountCents: 3000 },
    { partnerId: PEND, amountCents: 7000 },
    { partnerId: 'david', amountCents: 5000 },
  ]);
  assert.equal(r.cashBoxCents, 3000);
  assert.equal(r.pendingCents, 7000);
  assert.equal(r.pendingCount, 1);
  assert.equal(r.partnerExpensesCents, 5000);
  assert.equal(r.totalToShare, 40000);
  assert.equal(total(r.rows), 40000);
  assert.equal(r.check, true);
});

test('ventas y gastos anulados no cuentan', () => {
  const r = settle(partners, [{ totalCents: 1000 }, { totalCents: 9999, status: 'void' }], [{ partnerId: 'oscar', amountCents: 500, status: 'void' }]);
  assert.equal(r.productsCents, 1000);
  assert.equal(r.expensesCents, 0);
  assert.equal(r.salesCount, 1);
});

test('gastos de un socio que ya no existe se avisan aparte', () => {
  const r = settle(partners, [{ totalCents: 10000 }], [{ partnerId: 'borrado', amountCents: 1000 }]);
  assert.equal(r.orphanExpenses.length, 1);
  assert.equal(r.orphanCents, 1000);
  assert.equal(r.check, true);
});
