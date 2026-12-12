/** @OnlyCurrentDoc */
// 단어 게임 기록용 웹 앱. "단어 게임 기록" 시트에 묶인 스크립트로 배포한다.
// @OnlyCurrentDoc: 권한을 이 시트 하나로 좁힌다.
// 배포: 웹 앱, 실행 사용자 = 나, 액세스 = 모든 사용자.
// 게임(index.html)이 text/plain 본문의 JSON을 no-cors POST로 보낸다.
//   {type:"day", dev, nick, xp, rank, earned, paid, phoneTime, rows:[{date, min, att, xp}]}
//   {type:"pay", dev, nick, gold, paid, phoneTime}
// dev는 폰마다 붙는 기기 ID다(옛 페이지는 보내지 않는다).
//
// 조카 폰(본 플레이어) 기록만 '일별'·'정산'에 쓰고, 다른 폰 기록은 '기타 기기'·'기타 정산'으로 보낸다.
// 2026-12-12 매형이 다른 폰으로 시험하자 같은 날짜 줄이 덮인 사고 뒤에 나눴다.
// 본 플레이어 판단: 스크립트 속성 MAIN_DEV(기기 ID)가 있으면 그 기기만, 없으면 닉네임에 MAIN_HINT가 든 기기 모두.
// MAIN_DEV는 자동으로 정하지 않는다. 조카가 카톡 안 브라우저 등으로 열면 같은 폰에서도 기기 ID가 둘이 되기 때문이다.
// 줄은 어느 탭이든 (날짜, 기기 ID 또는 닉네임)으로 찾는다. 다른 기기 줄을 덮어쓰지 않게 하려는 것이다.

var MAIN_HINT = ['수아', 'Zoey'];
var HEAD = ['날짜(폰)', '닉네임', '공부 시간(분)', '출석', '그날 경험치', '총 경험치', '계급', '받은 골드 누적', '지급한 골드 누적', '남은 골드', '폰 시각', '서버 수신 시각', '시각 차이(분)'];
var PAY_HEAD = ['서버 수신 시각', '폰 시각', '닉네임', '지급 골드', '금액(원)', '지급한 골드 누적'];

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var d = JSON.parse(e.postData.contents);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var now = new Date();
    var phone = new Date(d.phoneTime);
    var drift = Math.round((now - phone) / 60000);
    var main = isMain(d);
    if (d.type === 'day') {
      var sh = main ? ss.getSheetByName('일별') : tab(ss, '기타 기기', HEAD.concat(['기기 ID']));
      var who = d.dev || ('nick:' + d.nick);
      var last = sh.getLastRow();
      var keys = last > 1 ? sh.getRange(2, 1, last - 1, 14).getDisplayValues().map(function (r) { return r[0] + '|' + (r[13] || 'nick:' + r[1]); }) : [];
      (d.rows || []).forEach(function (r) {
        var row = ["'" + r.date, d.nick, r.min, r.att ? 'O' : '', r.xp, d.xp, d.rank, d.earned, d.paid, d.earned - d.paid, phone, now, drift];
        row.push(d.dev || '');
        var key = r.date + '|' + who;
        var i = keys.indexOf(key);
        if (i < 0 && d.dev) {
          // 기기 ID가 생기기 전에 같은 닉네임으로 쓴 줄(기기 ID 칸이 빈 줄)은 이 기기 줄로 이어 쓴다.
          i = keys.indexOf(r.date + '|nick:' + d.nick);
          if (i >= 0) keys[i] = key;
        }
        if (i >= 0) {
          sh.getRange(i + 2, 1, 1, row.length).setValues([row]);
        } else {
          sh.appendRow(row);
          keys.push(key);
        }
      });
    } else if (d.type === 'pay') {
      var ps = main ? ss.getSheetByName('정산') : tab(ss, '기타 정산', PAY_HEAD.concat(['기기 ID']));
      var prow = [now, phone, d.nick, d.gold, d.gold * 500, d.paid];
      prow.push(d.dev || '');
      ps.appendRow(prow);
    }
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

function isMain(d) {
  var mainDev = PropertiesService.getScriptProperties().getProperty('MAIN_DEV');
  if (mainDev && d.dev) return d.dev === mainDev;
  return MAIN_HINT.some(function (h) { return String(d.nick || '').indexOf(h) >= 0; });
}

function tab(ss, name, head) {
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(head);
    sh.getRange(1, 1, 1, head.length).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}
