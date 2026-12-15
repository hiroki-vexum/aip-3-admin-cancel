// 検証専用。配布データの初期状態で1回だけ実行する。
function runTests() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  const history = book.getSheetByName('cancellations');
  const reservations = book.getSheetByName('reservations');
  const read = sheet => sheet.getDataRange().getValues();
  const snapshot = () => JSON.stringify([read(reservations), read(history)]);
  if (read(history).length !== 1 || read(reservations).slice(1, 3).some(r => r[5] !== 'BOOKED')) {
    throw Error('初期データのコピーで実行してください。');
  }
  const success = 'キャンセルしました。';
  const empty = '代理キャンセルの理由を入力してください。';
  const state = 'この予約はキャンセルできる状態ではありません。';
  const cases = [
    [1,3,'来客のため',success],
    [99,3,'来客のため','対象の予約が見つかりません。'],
    [2,1,'来客のため','代理キャンセルの権限がありません。'],
    [2,3,'',empty],
    [2,3,'   ',empty],
    [2,3,'あ'.repeat(201),'理由は200文字以内で入力してください。'],
    [2,3,'あ'.repeat(200),success],
    [3,3,'来客のため',state],
    [4,3,'来客のため',state]
  ];
  cases.forEach(([id, user, reason, expected], i) => {
    const before = snapshot();
    const {ok, message} = cancelByAdmin(id, user, reason);
    const rows = read(history);
    const record = rows[rows.length - 1];
    const changed = read(reservations).find(r => r[0] === id);
    const valid = ok === (expected === success) && message === expected &&
      (ok ? changed[5] === 'CANCELED' && rows.length === id + 1 &&
        record[0] === id && record[1] === id && record[2] === user &&
        record[3] instanceof Date && record[4] === true && record[5] === reason
        : before === snapshot());
    const label = reason.length > 10 ? reason.length + '文字' : JSON.stringify(reason);
    console.log('#' + (i+1) + (valid ? ' PASS ' : ' FAIL ') + '予約' + id + ' 実行者' + user + ' ' + label + '  ok=' + ok + '  ' + message);
    if (i === 0) console.log('#10 ' + (valid ? 'PASS ' : 'FAIL ') + 'cancellations ' + (rows.length-1) + '件 ' + JSON.stringify(record));
    if (!valid) throw Error('不一致 #' + (i+1));
  });
}
