// [orange] 구글 시트 연동 Apps Script (Code.gs)
// 지원 시트 탭: '단어장', '문장목록', '학생명단', '학생비밀번호', '학급할당', '학습결과', '교사설정'

const TABS = {
  VOCAB: '단어장',
  SENTENCES: '문장목록',
  STUDENTS: '학생명단',
  PASSWORDS: '학생비밀번호',
  ASSIGNMENTS: '학급할당',
  RESULTS: '학습결과',
  SETTINGS: '교사설정'
};

// 학습결과 탭 열: A~L 기존 기록, M=기록ID(중복 저장 방지), N=통과여부(Y/N)
const MAX_RESULT_ROWS = 2000;

function doGet(e) {
  try {
    ensureSheets_();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const students = [];
    const wordSetMap = {};
    const sentenceSetMap = {};
    const classAssignments = {};
    const passwords = {};
    let teacherSettings = null;

    const stSheet = ss.getSheetByName(TABS.STUDENTS);
    if (stSheet && stSheet.getLastRow() >= 2) {
      const rows = stSheet.getRange(2, 1, stSheet.getLastRow() - 1, 4).getValues();
      let lastGrade = '1학년';
      let lastClass = '1';
      rows.forEach(r => {
        if (!r[3]) return;
        if (r[0]) lastGrade = String(r[0]).trim();
        if (r[1] !== '' && r[1] !== null) lastClass = String(r[1]).replace(/[^0-9]/g, '').trim() || '1';
        students.push({
          grade: lastGrade,
          classNum: lastClass,
          number: String(r[2] || '').replace(/[^0-9]/g, '').trim(),
          name: String(r[3]).trim()
        });
      });
    }

    const pwSheet = ss.getSheetByName(TABS.PASSWORDS);
    if (pwSheet && pwSheet.getLastRow() >= 2) {
      const rows = pwSheet.getRange(2, 1, pwSheet.getLastRow() - 1, 2).getValues();
      rows.forEach(r => {
        const k = String(r[0] || '').trim();
        const p = String(r[1] || '').trim();
        if (k && p) passwords[k] = p;
      });
    }

    const wsSheet = ss.getSheetByName(TABS.VOCAB);
    if (wsSheet && wsSheet.getLastRow() >= 2) {
      const lastCol = Math.min(Math.max(wsSheet.getLastColumn(), 5), 9);
      const rows = wsSheet.getRange(2, 1, wsSheet.getLastRow() - 1, lastCol).getValues();
      let curSetId = '';
      let curLevel = '1학년';
      let curTitle = '';
      let curPass = 100;

      rows.forEach(r => {
        const [setId, level, title, word, meaning, pos, example, exampleKo, passScore] = r;
        if (setId) curSetId = String(setId).trim();
        if (level) curLevel = String(level).trim();
        if (title) {
          curTitle = String(title).trim();
          if (!setId) curSetId = curTitle;
        }
        if (Number(passScore) > 0) curPass = Number(passScore);

        if (!word || !meaning) return;
        const cleanId = curSetId || curTitle || 'default_vocab';
        if (!wordSetMap[cleanId]) {
          wordSetMap[cleanId] = {
            id: cleanId,
            level: curLevel || '1학년',
            title: curTitle || cleanId,
            subtitle: '구글 시트 연동 단어장',
            passScore: curPass || 100,
            words: []
          };
        }
        wordSetMap[cleanId].words.push({
          word: String(word).trim(),
          meaning: String(meaning).trim(),
          pos: String(pos || '').trim(),
          example: String(example || '').trim(),
          exampleKo: String(exampleKo || '').trim()
        });
      });
    }

    const senSheet = ss.getSheetByName(TABS.SENTENCES) || ss.getSheetByName('문장');
    if (senSheet && senSheet.getLastRow() >= 2) {
      const rows = senSheet.getRange(2, 1, senSheet.getLastRow() - 1, 5).getValues();
      let curId = '';
      let curLevel = '1학년';
      let curTitle = '';

      rows.forEach(r => {
        const [setId, level, title, sentence, translation] = r;
        if (setId) curId = String(setId).trim();
        if (level) curLevel = String(level).trim();
        if (title) {
          curTitle = String(title).trim();
          if (!setId) curId = curTitle;
        }
        if (!sentence || !translation) return;
        const cleanId = curId || curTitle || 'default_unit';
        if (!sentenceSetMap[cleanId]) {
          sentenceSetMap[cleanId] = {
            id: cleanId,
            level: curLevel || '1학년',
            title: curTitle || cleanId,
            subtitle: '',
            sentences: []
          };
        }
        sentenceSetMap[cleanId].sentences.push({
          sentence: String(sentence).trim(),
          translation: String(translation).trim()
        });
      });
    }

    const asSheet = ss.getSheetByName(TABS.ASSIGNMENTS);
    if (asSheet && asSheet.getLastRow() >= 2) {
      const rows = asSheet.getRange(2, 1, asSheet.getLastRow() - 1, 3).getValues();
      rows.forEach(r => {
        const [grade, classNum, setIdsRaw] = r;
        if (!grade || !setIdsRaw) return;
        const cleanClass = String(classNum || '1').replace(/[^0-9]/g, '').trim() || '1';
        const key = String(grade).trim() + '-' + cleanClass;
        if (!classAssignments[key]) classAssignments[key] = [];
        String(setIdsRaw).split(',').map(s => s.trim()).filter(Boolean).forEach(id => {
          if (!classAssignments[key].includes(id)) classAssignments[key].push(id);
        });
      });
    }

    const cfgSheet = ss.getSheetByName(TABS.SETTINGS);
    if (cfgSheet && cfgSheet.getLastRow() >= 2) {
      const rows = cfgSheet.getRange(2, 1, cfgSheet.getLastRow() - 1, 2).getValues();
      teacherSettings = {};
      rows.forEach(r => {
        const k = String(r[0] || '').trim();
        const rawVal = r[1];
        if (!k || rawVal === '' || rawVal === null) return;
        try {
          teacherSettings[k] = JSON.parse(String(rawVal));
        } catch (e2) {
          teacherSettings[k] = String(rawVal);
        }
      });
    }

    // 학습결과: results=1 이면 반환(g,c,n 이 있으면 해당 학생 것만)
    const results = [];
    let resultsScope = 'none';
    let resultsTruncated = false;
    if (e && e.parameter && e.parameter.results === '1') {
      const fg = String(e.parameter.g || '').trim();
      const fc = String(e.parameter.c || '').replace(/[^0-9]/g, '');
      const fn = String(e.parameter.n || '').replace(/[^0-9]/g, '');
      const onlyMine = !!(fg && fc && fn);
      resultsScope = onlyMine ? 'mine' : 'all';
      const rsSheet = ss.getSheetByName(TABS.RESULTS);
      if (rsSheet && rsSheet.getLastRow() >= 2) {
        const total = rsSheet.getLastRow() - 1;
        const take = onlyMine ? total : Math.min(total, MAX_RESULT_ROWS);
        resultsTruncated = total > take;
        const startRow = rsSheet.getLastRow() - take + 1;
        const rrows = rsSheet.getRange(startRow, 1, take, 14).getValues();
        const tz = Session.getScriptTimeZone() || 'Asia/Seoul';
        rrows.forEach(function (r, i) {
          if (!r[1] && !r[4]) return;
          if (onlyMine) {
            if (String(r[1]).trim() !== fg) return;
            if (String(r[2]).replace(/[^0-9]/g, '') !== fc) return;
            if (String(r[3]).replace(/[^0-9]/g, '') !== fn) return;
          }
          const ts = (r[0] instanceof Date) ? Utilities.formatDate(r[0], tz, 'yyyy-MM-dd HH:mm:ss') : String(r[0] || '');
          results.push({
            id: String(r[12] || '').trim() || ('sheetrow_' + (startRow + i)),
            timestamp: ts,
            grade: String(r[1] || ''),
            classNum: String(r[2] || ''),
            number: String(r[3] || ''),
            name: String(r[4] || ''),
            setTitle: String(r[5] || ''),
            stage: String(r[6] || ''),
            score: Number(r[7]) || 0,
            maxScore: Number(r[8]) || 100,
            accuracyText: String(r[9] || ''),
            durationSec: Number(r[10]) || 0,
            wrongWords: String(r[11] || '없음'),
            passed: String(r[13] || '') !== 'N'
          });
        });
      }
    }

    return jsonOut_({
      status: 'ok',
      students: students,
      passwords: passwords,
      wordSets: Object.values(wordSetMap),
      sentenceSets: Object.values(sentenceSetMap),
      classAssignments: classAssignments,
      teacherSettings: teacherSettings,
      results: results,
      resultsScope: resultsScope,
      resultsTruncated: resultsTruncated
    }, e);
  } catch (err) {
    return jsonOut_({ status: 'error', error: String(err) }, e);
  }
}

// PC 브라우저 등에서 fetch가 막힐 때를 위한 JSONP(callback 파라미터) 지원
function jsonOut_(obj, e) {
  const body = JSON.stringify(obj);
  const cb = e && e.parameter && e.parameter.callback;
  if (cb && /^[A-Za-z0-9_$.]+$/.test(cb)) {
    return ContentService.createTextOutput(cb + '(' + body + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    ensureSheets_();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const rawBody = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const data = JSON.parse(rawBody);
    const action = data.action || 'saveResult';
    const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');

    if (action === 'setPassword') {
      const pwSheet = ss.getSheetByName(TABS.PASSWORDS);
      const studentKey = String(data.studentKey || '').trim();
      const password = String(data.password || '').trim();
      if (studentKey && password) {
        const lastRow = pwSheet.getLastRow();
        let foundRow = -1;
        if (lastRow >= 2) {
          const keys = pwSheet.getRange(2, 1, lastRow - 1, 1).getValues();
          for (let i = 0; i < keys.length; i++) {
            if (String(keys[i][0] || '').trim() === studentKey) {
              foundRow = i + 2;
              break;
            }
          }
        }
        if (foundRow > 0) pwSheet.getRange(foundRow, 2, 1, 2).setValues([[password, nowStr]]);
        else pwSheet.appendRow([studentKey, password, nowStr]);
        SpreadsheetApp.flush();
      }
      return ContentService.createTextOutput(JSON.stringify({ status: 'ok', action: 'setPassword' })).setMimeType(ContentService.MimeType.JSON);
    }

    if (action === 'resetPassword') {
      const pwSheet = ss.getSheetByName(TABS.PASSWORDS);
      const targetKeys = Array.isArray(data.studentKeys) ? data.studentKeys.map(k => String(k).trim()).filter(Boolean) : [];
      const targetSet = new Set(targetKeys);
      const lastRow = pwSheet.getLastRow();
      if (lastRow >= 2 && targetSet.size > 0) {
        for (let r = lastRow; r >= 2; r--) {
          const k = String(pwSheet.getRange(r, 1).getValue() || '').trim();
          if (targetSet.has(k)) pwSheet.deleteRow(r);
        }
        SpreadsheetApp.flush();
      }
      return ContentService.createTextOutput(JSON.stringify({ status: 'ok', action: 'resetPassword' })).setMimeType(ContentService.MimeType.JSON);
    }

    if (action === 'saveTeacherSettings') {
      const cfgSheet = ss.getSheetByName(TABS.SETTINGS);
      const entries = data.settings && typeof data.settings === 'object' ? data.settings : {};
      Object.keys(entries).forEach(key => {
        const k = String(key || '').trim();
        if (!k) return;
        const valStr = typeof entries[key] === 'string' ? entries[key] : JSON.stringify(entries[key]);
        const lastRow = cfgSheet.getLastRow();
        let foundRow = -1;
        if (lastRow >= 2) {
          const keys = cfgSheet.getRange(2, 1, lastRow - 1, 1).getValues();
          for (let i = 0; i < keys.length; i++) {
            if (String(keys[i][0] || '').trim() === k) {
              foundRow = i + 2;
              break;
            }
          }
        }
        if (foundRow > 0) cfgSheet.getRange(foundRow, 2, 1, 2).setValues([[valStr, nowStr]]);
        else cfgSheet.appendRow([k, valStr, nowStr]);
      });

      if (entries.classAssignments && typeof entries.classAssignments === 'object') {
        const asSheet = ss.getSheetByName(TABS.ASSIGNMENTS);
        const lastR = asSheet.getLastRow();
        if (lastR >= 2) asSheet.getRange(2, 1, lastR - 1, 3).clearContent();
        const rowsToWrite = [];
        Object.keys(entries.classAssignments).forEach(key => {
          const ids = Array.isArray(entries.classAssignments[key]) ? entries.classAssignments[key] : [];
          if (ids.length === 0) return;
          const parts = String(key).split('-');
          rowsToWrite.push([parts[0] || '1학년', (parts[1] || '1') + '반', ids.join(', ')]);
        });
        if (rowsToWrite.length > 0) asSheet.getRange(2, 1, rowsToWrite.length, 3).setValues(rowsToWrite);
      }

      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({ status: 'ok', action: 'saveTeacherSettings' })).setMimeType(ContentService.MimeType.JSON);
    }

    if (action === 'clearResults') {
      const rs = ss.getSheetByName(TABS.RESULTS);
      const lr = rs.getLastRow();
      if (lr >= 2) rs.deleteRows(2, lr - 1);
      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({ status: 'ok', action: 'clearResults' })).setMimeType(ContentService.MimeType.JSON);
    }

    const resSheet = ss.getSheetByName(TABS.RESULTS);
    const recId = String(data.id || '').trim();
    if (recId) {
      // 같은 기록ID가 이미 있으면 다시 저장하지 않음(재전송 시 중복 방지)
      const lastRow = resSheet.getLastRow();
      if (lastRow >= 2) {
        const startRow = Math.max(2, lastRow - 1999);
        const ids = resSheet.getRange(startRow, 13, lastRow - startRow + 1, 1).getValues();
        for (let i = 0; i < ids.length; i++) {
          if (String(ids[i][0] || '').trim() === recId) {
            return ContentService.createTextOutput(JSON.stringify({ status: 'saved', duplicate: true })).setMimeType(ContentService.MimeType.JSON);
          }
        }
      }
    }
    const newRow = resSheet.getLastRow() + 1;
    resSheet.getRange(newRow, 1).setNumberFormat('@');
    resSheet.getRange(newRow, 1, 1, 14).setValues([[
      data.timestamp || Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'),
      data.grade || '', data.classNum || '', data.number || '', data.name || '',
      data.setTitle || '', data.stage || '', Number(data.score || 0),
      Number(data.maxScore || 100), data.accuracyText || ((data.score || 0) + '%'),
      Number(data.durationSec || 0), data.wrongWords || '없음',
      recId, data.passed === false ? 'N' : 'Y'
    ]]);
    SpreadsheetApp.flush();
    return ContentService.createTextOutput(JSON.stringify({ status: 'saved' })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', error: String(err) })).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function ensureSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(TABS.VOCAB)) {
    const s = ss.insertSheet(TABS.VOCAB);
    s.appendRow(['세트ID', '학년', '세트제목', '영어단어', '한글뜻', '품사/메모', '예문', '예문해석', '완료기준점수']);
    s.setFrozenRows(1);
  }
  if (!ss.getSheetByName(TABS.SENTENCES)) {
    const s = ss.insertSheet(TABS.SENTENCES);
    s.appendRow(['목록ID', '학년', '목록제목', '영어문장', '한글해석']);
    s.setFrozenRows(1);
  }
  if (!ss.getSheetByName(TABS.STUDENTS)) {
    const s = ss.insertSheet(TABS.STUDENTS);
    s.appendRow(['학년', '반', '번호', '이름']);
    s.setFrozenRows(1);
  }
  if (!ss.getSheetByName(TABS.PASSWORDS)) {
    const s = ss.insertSheet(TABS.PASSWORDS);
    s.appendRow(['학생키', '비밀번호', '갱신일시']);
    s.setFrozenRows(1);
  }
  if (!ss.getSheetByName(TABS.ASSIGNMENTS)) {
    const s = ss.insertSheet(TABS.ASSIGNMENTS);
    s.appendRow(['학년', '반', '세트ID']);
    s.setFrozenRows(1);
  }
  if (!ss.getSheetByName(TABS.SETTINGS)) {
    const s = ss.insertSheet(TABS.SETTINGS);
    s.appendRow(['설정키', '설정값(JSON)', '갱신일시']);
    s.setFrozenRows(1);
  }
  if (!ss.getSheetByName(TABS.RESULTS)) {
    const s = ss.insertSheet(TABS.RESULTS);
    s.appendRow(['기록일시', '학년', '반', '번호', '이름', '세트제목', '학습단계', '점수', '만점', '정답률', '소요시간(초)', '오답단어', '기록ID', '통과여부']);
    s.setFrozenRows(1);
  }
  // 기존 학습결과 탭에 기록ID/통과여부 열 머리글 추가
  const rs = ss.getSheetByName(TABS.RESULTS);
  if (rs && !rs.getRange(1, 13).getValue()) {
    rs.getRange(1, 13, 1, 2).setValues([['기록ID', '통과여부']]);
  }
}