const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const source = fs.readFileSync(require('node:path').join(__dirname, '../app-export.js'), 'utf8');
const context = vm.createContext({
  visible: [],
  getVisibleDatasets() { return context.visible; },
  compareSelectA: { value: '' }, compareSelectB: { value: '' },
  updateDatasetManager() {}
});
vm.runInContext(source.slice(source.indexOf('  function selectNewDatasetForComparison('), source.indexOf('  function updateDatasetControls(')), context);

test('new dataset becomes B while retaining A; single dataset remains unchanged', () => {
  context.visible = [{ id: 'a' }, { id: 'b' }, { id: 'c' }];
  context.compareSelectA.value = 'a'; context.compareSelectB.value = 'b';
  context.selectNewDatasetForComparison('c');
  assert.equal(context.compareSelectA.value, 'a');
  assert.equal(context.compareSelectB.value, 'c');
  context.compareSelectA.value = 'c';
  context.selectNewDatasetForComparison('c');
  assert.equal(context.compareSelectA.value, 'a');
  context.visible = [{ id: 'c' }]; context.compareSelectB.value = 'c';
  context.selectNewDatasetForComparison('c');
  assert.equal(context.compareSelectB.value, 'c');
});
