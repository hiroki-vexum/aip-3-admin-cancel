/** @OnlyCurrentDoc */
/** 総務部管理者による代理キャンセル（F-4） */
function cancelByAdmin(reservationId, executorId, reason) {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    // 空欄が数値の0と一致しないようにする。
    const toId = value => String(value ?? '').trim() === '' ? NaN : Number(value);
    const id = toId(reservationId);
    const reservations = book.getSheetByName('reservations');
    const rows = reservations.getDataRange().getValues();
    const index = rows.findIndex((row, i) => i > 0 && toId(row[0]) === id);
    if (index === -1) {
      return { ok: false, message: '対象の予約が見つかりません。' };
    }

    const adminId = toId(executorId);
    const users = book.getSheetByName('users').getDataRange().getValues();
    const executor = users.find((row, i) => i > 0 && toId(row[0]) === adminId);
    if (!executor || executor[3] !== 'ADMIN') {
      return { ok: false, message: '代理キャンセルの権限がありません。' };
    }

    const text = String(reason ?? '').trim();
    if (!text) {
      return { ok: false, message: '代理キャンセルの理由を入力してください。' };
    }
    if (Array.from(text).length > 200) {
      return { ok: false, message: '理由は200文字以内で入力してください。' };
    }
    if (rows[index][5] !== 'BOOKED') {
      return { ok: false, message: 'この予約はキャンセルできる状態ではありません。' };
    }

    const history = book.getSheetByName('cancellations');
    const records = history.getDataRange().getValues().slice(1);
    const nextId = records.reduce((max, row) => Math.max(max, Number(row[0])), 0) + 1;

    // 理由を数式として解釈させず、文字列のまま記録する。
    const literal = /^[=']/.test(text) ? "'" + text : text;
    reservations.getRange(index + 1, 6).setValue('CANCELED');
    history.appendRow([nextId, id, adminId, new Date(), true, literal]);
    SpreadsheetApp.flush();
    return { ok: true, message: 'キャンセルしました。' };
  } finally {
    lock.releaseLock();
  }
}
