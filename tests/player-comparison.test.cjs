const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const source = fs.readFileSync(require('node:path').join(__dirname, '../app-export.js'), 'utf8');
const context = vm.createContext({
  document: { createElement: () => ({ setAttribute(key, value) { this[key] = value; } }) },
  formatNumber: value => String(value)
});
vm.runInContext(source.slice(source.indexOf('  function playerComparisonDelta('), source.indexOf('  function comparePlayerPanels(')), context);

test('player deltas show direction and account for negative indicators', () => {
  const target = { children: [], appendChild(child) { this.children.push(child); } };
  context.playerComparisonDelta(target, 2, false);
  context.playerComparisonDelta(target, -1, true);
  context.playerComparisonDelta(target, 3, true);
  context.playerComparisonDelta(target, 0, false);
  assert.deepEqual(target.children.map(child => child.className), ['player-delta player-delta-good', 'player-delta player-delta-good', 'player-delta player-delta-bad']);
  assert.deepEqual(target.children.map(child => child.textContent), ['▲ +2', '▼ -1', '▲ +3']);
});

vm.runInContext(source.slice(source.indexOf('  function comparisonValue('), source.indexOf('  function compareTables(')), context);

test('influence levels and polarity are interpreted consistently', () => {
  const cell = textContent => ({ textContent });
  assert.equal(context.comparisonValue(cell('Bassa')), 1);
  assert.equal(context.comparisonValue(cell('Alta')), 3);
  assert.equal(context.comparisonValue(cell('Media')), 2);
  assert.equal(context.comparisonValue(cell('55,5%')), 55.5);
  assert.equal(context.comparisonValue(cell('Figura di riferimento')), null);
  assert.equal(context.lowerComparisonIsBetter('Influenza negativa (Totale)'), true);
  assert.equal(context.lowerComparisonIsBetter('Scelte ricevute - (Tecniche)'), true);
  assert.equal(context.lowerComparisonIsBetter('Influenza positiva (Totale)'), false);
});
