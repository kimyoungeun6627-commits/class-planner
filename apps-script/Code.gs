// 구글 시트에 붙여넣는 Apps Script 코드입니다.
// 설정: 프로젝트 설정 > 스크립트 속성에 TEACHER_CODE(선생님 코드)와 CLASS_CODE(학급 코드)를 추가하세요.

const Q_H = ['id', 'text', 'updated'];
const SQ_H = ['id', 'key', 'name', 'text', 'at'];
const A_H = ['id', 'sessionKey', 'name', 'text', 'at'];

function sheet_(name, headers) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
  }
  return sh;
}

function table_(name, headers) {
  const sh = sheet_(name, headers);
  const v = sh.getDataRange().getValues();
  const h = v.shift();
  return v
    .filter(r => r[0] !== '')
    .map(r => {
      const o = {};
      h.forEach((k, i) => {
        let val = r[i];
        if (val instanceof Date) {
          val = k === 'key'
            ? Utilities.formatDate(val, 'Asia/Seoul', 'yyyy-MM-dd')
            : val.toISOString();
        }
        o[k] = val;
      });
      return o;
    });
}

function upsert_(name, headers, id, row) {
  const sh = sheet_(name, headers);
  const v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][0]) === String(id)) {
      sh.getRange(i + 1, 1, 1, row.length).setValues([row]);
      return;
    }
  }
  sh.appendRow(row);
}

function role_(code) {
  const props = PropertiesService.getScriptProperties();
  if (code && code === props.getProperty('TEACHER_CODE')) return 'teacher';
  if (code && code === props.getProperty('CLASS_CODE')) return 'class';
  return null;
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// 읽기: 학급 코드 또는 선생님 코드 필요
function doGet(e) {
  if (!role_(e.parameter.code)) return out_({ error: 'code' });
  return out_({
    questions: table_('Questions', Q_H).map(r => ({ id: r.id, text: r.text })),
    studentQuestions: table_('StudentQuestions', SQ_H),
    answers: table_('Answers', A_H).map(r => ({ sessionKey: r.sessionKey, name: r.name, text: r.text, at: r.at }))
  });
}

// 쓰기
function doPost(e) {
  const b = JSON.parse(e.postData.contents);
  const who = role_(b.code);
  if (!who) return out_({ error: 'code' });
  const now = new Date().toISOString();
  switch (b.action) {
    case 'setQuestion':
      if (who !== 'teacher') return out_({ error: 'teacher only' });
      upsert_('Questions', Q_H, b.id, [b.id, String(b.text || ''), now]);
      break;
    case 'addStudentQuestion':
      upsert_('StudentQuestions', SQ_H, b.id, [b.id, String(b.key || ''), String(b.name || ''), String(b.text || ''), now]);
      break;
    case 'addAnswer': {
      const id = b.sessionKey + '|' + b.name;
      upsert_('Answers', A_H, id, [id, String(b.sessionKey), String(b.name), String(b.text || ''), now]);
      break;
    }
    default:
      return out_({ error: 'unknown action' });
  }
  return out_({ ok: true });
}
