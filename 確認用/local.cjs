const fs = require('node:fs');
const vm = require('node:vm');
const assert = require('node:assert/strict');
const data = structuredClone(require('./data.json'));
const book = {getSheetByName(name) {
  const rows = data[name];
  return {
    getDataRange: () => ({getValues: () => structuredClone(rows)}),
    getRange: (r,c) => ({setValue: value => rows[r-1][c-1] = value}),
    appendRow: row => rows.push(Array.from(row))
  };
}};
const ctx = vm.createContext({Date, console,
  SpreadsheetApp: {getActiveSpreadsheet: () => book, flush() {}},
  LockService: {getScriptLock: () => ({waitLock() {}, releaseLock() {}})}
});
for (const file of ['../src/Code.gs','test.js']) vm.runInContext(fs.readFileSync(__dirname+'/'+file,'utf8'),ctx);
ctx.runTests();
const cancel = ctx.cancelByAdmin;
assert.equal(cancel('',1,'').message,'対象の予約が見つかりません。');
assert.equal(cancel(5,99,'').message,'代理キャンセルの権限がありません。');
assert.equal(cancel(5,3,'　').message,'代理キャンセルの理由を入力してください。');
assert.equal(cancel(5,3,'あ'.repeat(201)).message,'理由は200文字以内で入力してください。');
for (const status of ['USED','AUTO_CANCELED']) {
  data.reservations[5][5] = status;
  assert.equal(cancel(5,3,'確認').message,'この予約はキャンセルできる状態ではありません。');
}
data.reservations[5][5] = 'BOOKED';
data.cancellations[2][0] = 8;
assert.equal(cancel('5','3','　'+'あ'.repeat(200)+' ').ok,true);
assert.equal(data.cancellations[3][0],9);
assert.equal(data.cancellations[3][5],'あ'.repeat(200));
console.log('追加確認 PASS');
