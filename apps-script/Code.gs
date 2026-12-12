/** @OnlyCurrentDoc */
// 단어 게임 기록용 웹 앱. "단어 게임 기록" 시트에 묶인 스크립트로 배포한다.
// @OnlyCurrentDoc: 권한을 이 시트 하나로 좁힌다.
// 배포: 웹 앱, 실행 사용자 = 나, 액세스 = 모든 사용자.
// 게임(index.html)이 text/plain 본문의 JSON을 no-cors POST로 보낸다.
//   {type:"day", nick, xp, rank, earned, paid, phoneTime, rows:[{date, min, att, xp}]}
//   {type:"pay", nick, gold, paid, phoneTime}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var d = JSON.parse(e.postData.contents);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var now = new Date();
    var phone = new Date(d.phoneTime);
    var drift = Math.round((now - phone) / 60000);
    if (d.type === 'day') {
      var sh = ss.getSheetByName('일별');
      var last = sh.getLastRow();
      // 한 줄 = (날짜, 닉네임). 날짜만으로 찾으면 다른 폰의 같은 날 기록이 덮어쓴다(2026-12-12 사고).
      var keys = last > 1 ? sh.getRange(2, 1, last - 1, 2).getDisplayValues().map(function (r) { return r[0] + '|' + r[1]; }) : [];
      (d.rows || []).forEach(function (r) {
        var row = ["'" + r.date, d.nick, r.min, r.att ? 'O' : '', r.xp, d.xp, d.rank, d.earned, d.paid, d.earned - d.paid, phone, now, drift];
        var key = r.date + '|' + d.nick;
        var i = keys.indexOf(key);
        if (i >= 0) {
          sh.getRange(i + 2, 1, 1, row.length).setValues([row]);
        } else {
          sh.appendRow(row);
          keys.push(key);
        }
      });
    } else if (d.type === 'pay') {
      ss.getSheetByName('정산').appendRow([now, phone, d.nick, d.gold, d.gold * 500, d.paid]);
    }
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}
