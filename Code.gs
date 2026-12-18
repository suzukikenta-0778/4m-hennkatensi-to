/**
 * 異常・4M変化点管理記録（様式Q-33）  Apps Script サーバ側
 * スプレッドシートの「拡張機能 > Apps Script」に貼り付けて使います。
 * シート「記録」「マスタ」は初回の setup() 実行で自動作成されます。
 */

const FIELDS = [
  ['id','記録ID'],['dept','部署'],['name','名前'],['date','日付'],['time','時刻'],
  ['m4','4M区分'],['kind','種類'],['item','項目'],['itemOther','項目(その他)'],
  ['event','事象'],['note','補足'],['part','品番'],['process','工程'],['machine','機械№'],['machineName','機械名'],['content','異常内容・変化点内容(原文)'],['contentJa','異常内容(日本語訳)'],['lang','入力言語'],
  ['qDim','寸法異常'],['qOut','流出可能性'],['qTry','トライ・初品'],['qcNeed','品管確認要'],
  ['actTime','対応時刻'],['actionSel','処置(選択)'],['actionCat','処置区分(自動)'],['actionNote','処置補足(原文)'],['actionNoteJa','処置補足(日本語訳)'],['action','結果内容・処置内容'],['ng','NG数'],['checker','確認印の担当'],
  ['mgrBy','課長'],['mgrAt','課長確認日時'],['mgrComment','課長コメント'],
  ['qaBy','品管'],['qaAt','品管確認日時'],['qaComment','品管コメント'],['notes','追記'],
  ['status','状態'],['createdAt','登録日時'],['updatedAt','更新日時'],
  ['canceled','取消'],['photos','写真']   // 列を足すときは必ず最後に足す（既存の行がずれないように）
];
const BOOL = ['qDim','qOut','qTry','qcNeed','canceled'];
const CLEAR = ['retComment','retBy','mgrBy','mgrAt','mgrComment','qaBy','qaAt','qaComment'];
const ROLE_DO = {'課長':'課長確認待ち','部長':'課長確認待ち','品管':'品管確認待ち'};
const TZ = 'Asia/Tokyo';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('異常・4M変化点管理記録')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** 初回に一度だけ実行：シートを作成します */
function setup() {
  const ss = SpreadsheetApp.getActive();
  let rec = ss.getSheetByName('記録');
  if (!rec) {
    rec = ss.insertSheet('記録');
    rec.getRange(1, 1, 1, FIELDS.length).setValues([FIELDS.map(f => f[1])]).setFontWeight('bold');
    rec.getRange(1, 1, 1000, FIELDS.length).setNumberFormat('@');
    rec.setFrozenRows(1);
  }
  let ms = ss.getSheetByName('マスタ');
  if (!ms) {
    ms = ss.insertSheet('マスタ');
    ms.getRange(1, 1, 1, 4).setValues([['名前', '部署', '役割', 'メールアドレス']]).setFontWeight('bold');
    ms.getRange(2, 1, 1000, 4).setNumberFormat('@');
    const names = ['タケ','カツ','金田','甲斐','高橋','サユリ','タルピ','プトラ','ミカ','ディア','ウィスヌ','ヘリー','フェル','トリヴァ','ムルディ'];
    const rows = names.map(n => [n, '加工', '作業員', '']).concat([['鈴木', '加工', '課長', ''], ['浅見', '加工', '部長', ''], ['品質管理課', '加工', '品管', '']]);
    ms.getRange(2, 1, rows.length, 4).setValues(rows);
    ms.getRange(1, 6).setValue('役割は 作業員（入力画面のみ） / 課長（確認） / 部長（全画面・課長の代わりに確認可） / 品管（品質に関わる事象の確認）。部署は 加工。メールアドレスは空でもかまいません（空なら、開いたときに名前を選びます。入れておくと会社のGoogleアカウントで本人と判別し、名前を選ばずに済みます）。');
  }
  let ls = ss.getSheetByName('リスト');
  if (!ls) {
    ls = ss.insertSheet('リスト');
    const cols = [['品番', LISTS.part], ['工程', LISTS.process], ['機械№', LISTS.machine], ['機械名', LISTS.machineName], ['処置内容', LISTS.action]];
    ls.getRange(1, 1, 1000, cols.length).setNumberFormat('@');
    cols.forEach((c, i) => {
      ls.getRange(1, i + 1).setValue(c[0]).setFontWeight('bold');
      ls.getRange(2, i + 1, c[1].length, 1).setValues(c[1].map(v => [v]));
    });
    ls.getRange(1, 7).setValue('各列の2行目から選択肢。行を足す・消すとアプリのプルダウンに反映されます。機械№は配置図の番号（例 5-1）、機械名は集計用（作業員の画面には出ません）。');
  }
  let es = ss.getSheetByName('事象');
  if (!es) {
    es = ss.insertSheet('事象');
    es.getRange(1, 1, 1, 5).setValues([['グループ', '事象', '4M区分', '種類', '品管確認']]).setFontWeight('bold');
    es.getRange(2, 1, EVENTS.length, 5).setValues(EVENTS.map(e => [e[0], e[1], e[2], e[3], e[4] ? '○' : '']));
    es.getRange(1, 7).setValue('4M区分＝人/設備/材料/方法（空欄なら補足の文章から判定）。種類＝はじめて/変更/久しぶり/異常。品管確認＝○で品管の確認必須。');
  }
}

/* プルダウンの初期値（setup 時にシートへ書き込み。以後はシートを直す） */
const LISTS = {
  part: ['RD2287B-002','RD2245B-011','RD2364A-001','RD2379B-010','RD4057A-000','RD2364A-011','VA4','ZX2','ZVP','82A-F10','82A-F10HZ1'],
  process: ['捨て加工','1工程','2工程','1.2工程','ブローチ工程','マシニング工程','研磨工程'],
  machine: ['1', '2', '3', '4', '5-1', '5-2', '5-3', '6-1', '6-2', '6-3', '7', '8-1', '8-2', '8-3', '9-1', '9-2', '9-3', '10-1', '10-2', '10-3', '11-1', '11-2', '12-1', '12-2', '12-3', '12-4', '13-1', '13-2', '13-3', '13-4', '14-1', '14-2', '14-3', '14-4', '14-5', '14-6', '試作MC①', '試作MC②'],
  machineName: ['CL-25B-1491', 'RL-2500 RL251CA0012', 'RL-2500 RL251BK0008', 'CL-25-1971', 'CL25-1624', 'CL-25B-1494', 'NL255150710', 'NL255150703', 'NL255150702', 'NL255150709', 'NAKAJIMAブローチ', 'CL-253BA0372', 'CL-253-CF0533', 'CL-253-CB0504', 'CL-25-1957', 'CL-253-200', 'CL-253-AK0354', 'CL-20A №651', 'CL-201Cl0908', 'SEISHINKIKOブローチ', 'NLX2500/500 NL258190318', 'ROBODRILL a-D14 MiB-5', 'ZL-250EA0393', 'ZL-250EA0394', 'MV40E-1172', '縦ブローチ', 'CL2000B-CL201CG0824', 'AL-2BM №1367', '横ブローチ', 'SEISHINKIKOブローチ', 'CL-253A-29', 'CL-25-1661', 'NLX2500/500 NL258190319', '', '', '', 'VB53a 265', 'VB53a 266'],
  action: ['調整して加工再開','刃具・CHIP交換して再開','保全が修理し加工再開','初品確認OK・量産再開','全数検査・選別した','不良品を隔離した','品質管理課へ連絡・判断待ち','指導者が付いて作業した','標準作業書を確認して作業した','監視強化（抜取頻度アップ）']
};
const EVENTS = [
  ['設備','異音・振動','設備','異常',0],['設備','機械停止・アラーム','設備','異常',0],['設備','故障・修理','設備','変更',0],['設備','定期交換','設備','変更',0],['設備','改造','設備','変更',0],['設備','レイアウト変更','設備','変更',0],['設備','設備・工具・治具の新設','設備','はじめて',0],['設備','遊休設備の再稼働','設備','久しぶり',0],
  ['人','新人が作業開始（新人教育）','人','はじめて',0],['人','助っ人（応援）が作業','人','はじめて',0],['人','部署異動・配置変更','人','変更',0],['人','出戻り（一か月以上振り）','人','久しぶり',0],
  ['材料','新規材料の使用','材料','はじめて',0],['材料','過去に例のない不良発生','材料','はじめて',0],['材料','粗材変更（更新品/トライ品/メーカー変更）','材料','変更',0],['材料','素材不良（ス・ダコン・バリ・コブ・ワレ）','材料','異常',0],['材料','再発不良','材料','久しぶり',0],['材料','半年以上保管品の使用','材料','久しぶり',0],
  ['方法','初めての製造・検査','方法','はじめて',0],['方法','製造条件の変更','方法','変更',0],['方法','標準作業の変更','方法','変更',0],['方法','トライ・初品','方法','変更',1],['方法','半年以上間隔が空いた作業','方法','久しぶり',0],
  ['不良・異常','加工不良（高さ・ダコン・内径・バリ・むしれ）','','異常',0],['不良・異常','寸法異常','','異常',1],['不良・異常','不良品流出の可能性','','異常',1]
];

function master_() {
  const v = SpreadsheetApp.getActive().getSheetByName('マスタ').getDataRange().getDisplayValues().slice(1);
  return v.filter(r => r[0]).map(r => ({ name: r[0].trim(), dept: r[1].trim(), role: r[2].trim(), email: (r[3] || '').trim().toLowerCase(), pin: (r[4] || '').trim() }));
}
/** ログイン中のGoogleアカウントからマスタの人を探す（組織内公開のとき有効） */
function me_() {
  let mail = '';
  try { mail = (Session.getActiveUser().getEmail() || '').toLowerCase(); } catch (e) {}
  return mail ? master_().find(m => m.email === mail) || null : null;
}
function machineName_(code) {
  const l = lists_(), i = (l.machine || []).indexOf(code);
  const line = c => String(c).startsWith('試作') ? '試作' : String(c).split('-')[0];
  if (i < 0 && code && (l.machine || []).filter(x => line(x) === code).length > 1) return 'ライン' + code + '全体';
  return i >= 0 ? (l.machineName || [])[i] || '' : '';
}
function lists_() {
  const ss = SpreadsheetApp.getActive(), out = {};
  const ls = ss.getSheetByName('リスト');
  if (ls) {
    const v = ls.getDataRange().getDisplayValues();
    [['part', '品番'], ['process', '工程'], ['machine', '機械№'], ['action', '処置内容']].forEach(([k, h]) => {
      const c = v[0].indexOf(h);
      if (c >= 0) out[k] = v.slice(1).map(r => r[c].trim()).filter(Boolean);
    });
    const mc = v[0].indexOf('機械№'), nc = v[0].indexOf('機械名');
    if (mc >= 0 && nc >= 0) out.machineName = v.slice(1).filter(r => r[mc].trim()).map(r => r[nc].trim());
  }
  const es = ss.getSheetByName('事象');
  if (es) out.events = es.getDataRange().getDisplayValues().slice(1).filter(r => r[1])
    .map(r => ({ g: r[0], e: r[1], m4: r[2], kind: r[3] || '異常', qc: r[4] === '○' }));
  return out;
}
function sheet_() {
  const sh = SpreadsheetApp.getActive().getSheetByName('記録');
  // 新しい列（取消など）が見出しに無ければ足す
  const last = FIELDS[FIELDS.length - 1][1];
  if (sh.getRange(1, FIELDS.length).getDisplayValue() !== last) sh.getRange(1, 1, 1, FIELDS.length).setValues([FIELDS.map(f => f[1])]).setFontWeight('bold');
  return sh;
}
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function toObj_(row) {
  const o = {};
  FIELDS.forEach((f, i) => { o[f[0]] = BOOL.includes(f[0]) ? row[i] === '○' : row[i]; });
  return o;
}
function toRow_(o) {
  o.status = status_(o);
  return FIELDS.map(f => BOOL.includes(f[0]) ? (o[f[0]] ? '○' : '') : (o[f[0]] == null ? '' : String(o[f[0]])));
}
function status_(r) {
  if (!r.action) return '処置待ち';
  if (!r.mgrBy) return '課長確認待ち';
  if (r.qcNeed && !r.qaBy) return '品管確認待ち';
  return '完了';
}
function find_(id) {
  const sh = sheet_(), v = sh.getDataRange().getDisplayValues();
  for (let i = 1; i < v.length; i++) if (v[i][0] === id) return { sh, rowNo: i + 1, rec: toObj_(v[i]) };
  return null;
}

/* ---------- 翻訳（Google翻訳。日本語以外で書かれた内容を日本語にする） ---------- */
function isJa_(t) { return /[\u3040-\u30ff\u4e00-\u9faf]/.test(t || ''); }
function toJa_(t) {
  if (!t || isJa_(t)) return '';
  // 日本語かローマ字で書く運用。ローマ字はかなに直す（漢字への変換は集計アプリで行う）
  if (isRomaji_(t)) { const k = romaToKana_(t); if (k.rate >= 0.75) return k.text; }
  try { return LanguageApp.translate(t, '', 'ja'); } catch (e) { return ''; }
}
/* ---------- ローマ字 → かな ---------- */
const RK_ = (function () {
  const t = { a:'あ',i:'い',u:'う',e:'え',o:'お' };
  const rows = { k:'かきくけこ', g:'がぎぐげご', s:'さしすせそ', z:'ざじずぜぞ', t:'たちつてと', d:'だぢづでど', n:'なにぬねの',
    h:'はひふへほ', b:'ばびぶべぼ', p:'ぱぴぷぺぽ', m:'まみむめも', r:'らりるれろ' };
  Object.keys(rows).forEach(c => 'aiueo'.split('').forEach((v, i) => t[c + v] = rows[c][i]));
  Object.assign(t, { shi:'し', chi:'ち', tsu:'つ', fu:'ふ', ji:'じ', ya:'や', yu:'ゆ', yo:'よ', wa:'わ', wo:'を', la:'ら', li:'り', lu:'る', le:'れ', lo:'ろ', va:'ば', vi:'び', vu:'ぶ', ve:'べ', vo:'ぼ', si:'し', ti:'ち', tu:'つ', hu:'ふ', zi:'じ', di:'ぢ', du:'づ', ye:'いぇ', fa:'ふぁ', fi:'ふぃ', fe:'ふぇ', fo:'ふぉ', je:'じぇ', she:'しぇ', che:'ちぇ', ti_:'てぃ' });
  const yo = { ky:'き', gy:'ぎ', ny:'に', hy:'ひ', by:'び', py:'ぴ', my:'み', ry:'り', sy:'し', zy:'じ', ty:'ち', dy:'ぢ', jy:'じ' };
  Object.keys(yo).forEach(c => { t[c + 'a'] = yo[c] + 'ゃ'; t[c + 'u'] = yo[c] + 'ゅ'; t[c + 'o'] = yo[c] + 'ょ'; });
  ['sh','ch','j'].forEach(c => { const b = { sh:'し', ch:'ち', j:'じ' }[c]; t[c + 'a'] = b + 'ゃ'; t[c + 'u'] = b + 'ゅ'; t[c + 'o'] = b + 'ょ'; });
  return t;
})();
function romaWord_(w) {
  const s = w.toLowerCase(); let out = '', i = 0;
  while (i < s.length) {
    const c = s[i], nx = s[i + 1];
    if (c === '-') { out += 'ー'; i++; continue; }
    if (c === "'") { i++; continue; }
    if (c === nx && /[bcdfghjkmpqrstvwxyz]/.test(c)) { out += 'っ'; i++; continue; }
    if (c === 't' && nx === 'c' && s[i + 2] === 'h') { out += 'っ'; i++; continue; }
    let hit = '';
    for (const n of [3, 2, 1]) { const k = s.substr(i, n); if (RK_[k]) { hit = k; break; } }
    if (hit) { out += RK_[hit]; i += hit.length; continue; }
    if (c === 'n' && (!nx || !/[aiueoy]/.test(nx))) { out += 'ん'; i++; continue; }
    return null;
  }
  return out;
}
function isRomaji_(t) { t = String(t || ''); return !isJa_(t) && (t.match(/[a-z]/gi) || []).length >= 3; }
/** ローマ字の文をかなに直す。直せない言葉（英語など）はそのまま残す。直せた割合も返す */
function romaToKana_(t) {
  let ok = 0, all = 0;
  let s = String(t).replace(/[A-Za-z'\-]+/g, w => { all++; const k = romaWord_(w); if (k === null) return w; ok++; return k; });
  s = s.replace(/\.\s*/g, '。').replace(/,\s*/g, '、').replace(/!\s*/g, '！').replace(/\?\s*/g, '？');
  s = s.replace(/([぀-ヿ。、ー])\s+(?=[぀-ヿ])/g, '$1');
  return { text: s, rate: all ? ok / all : 0 };
}

function translate_(r) {
  if (!r.contentJa) r.contentJa = toJa_(r.content);
  if (!r.actionNoteJa) r.actionNoteJa = toJa_(r.actionNote);
}

/* ---------- 画面から呼ばれる関数 ---------- */
function apiTranslate(texts) {
  return (texts || []).map(t => toJa_(t) || t || '');
}

function apiInit() {
  const me = me_();
  return { master: master_().map(m => ({ name: m.name, dept: m.dept, role: m.role })), lists: lists_(), me: me ? me.name : '' };
}

function apiList(month, user) {
  const v = sheet_().getDataRange().getDisplayValues().slice(1);
  const login = me_();
  const list = v.filter(r => r[0] && String(r[3]).slice(0, 7) === month).map(toObj_).filter(r => !r.canceled);
  // 作業員は自分が送信した記録だけ見られる
  // メールアドレス未登録（QRコードで開いて名前を選ぶ使い方）のときは、選んだ名前の記録だけ返す
  if (!login) return user ? list.filter(r => r.name === user) : [];
  return login.role === '作業員' ? list.filter(r => r.name === login.name) : list;
}

function apiSave(rec, user) {
  const login = me_();
  if (login) user = login.name;   // Googleアカウントで判別できたら、その人として保存
  const m = master_().find(x => x.name === user);
  if (!m) throw new Error('マスタに名前がありません');
  check_(rec, m);
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const keep = ['dept','date','time','m4','kind','item','itemOther','event','note','part','process','machine','content','contentJa','lang','qDim','qOut','qTry','qcNeed','actTime','actionSel','actionNote','actionNoteJa','actionCat','action','ng'];
    translate_(rec);
    if (rec.id) {
      const f = find_(rec.id);
      if (!f) throw new Error('記録が見つかりません');
      if (f.rec.name !== user) throw new Error('他の人の記録は修正できません');
      if (f.rec.mgrBy) throw new Error('確認済みの記録は修正できません');
      keep.forEach(k => f.rec[k] = rec[k]);
      f.rec.machineName = machineName_(f.rec.machine);
      f.rec.checker = checker_(m);
      CLEAR.forEach(k => f.rec[k] = '');
      f.rec.updatedAt = now_();
      f.rec.photos = photos_(f.rec.id, rec.photoAdd, rec.photoDel);
      f.sh.getRange(f.rowNo, 1, 1, FIELDS.length).setValues([toRow_(f.rec)]);
      return f.rec;
    }
    const r = { id: 'R' + Utilities.getUuid().slice(0, 8), name: user, createdAt: now_(), updatedAt: now_() };
    keep.forEach(k => r[k] = rec[k]);
    r.machineName = machineName_(r.machine);
    r.checker = checker_(m);
    r.photos = photos_(r.id, rec.photoAdd, []);
    sheet_().appendRow(toRow_(r));
    return r;
  } finally { lock.releaseLock(); }
}

/** 作業員が自分の記録を取り消す（行は残し「取消」に○を付ける。集計アプリでは表示されなくなる） */
function apiCancel(id, user) {
  const login = me_();
  if (login) user = login.name;
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const f = find_(id);
    if (!f) throw new Error('記録が見つかりません');
    if (f.rec.name !== user) throw new Error('他の人の記録は取り消せません');
    if (f.rec.mgrBy) throw new Error('確認印が押された記録は取り消せません');
    f.rec.canceled = true; f.rec.updatedAt = now_();
    f.sh.getRange(f.rowNo, 1, 1, FIELDS.length).setValues([toRow_(f.rec)]);
    return true;
  } finally { lock.releaseLock(); }
}

/** サーバ側でも必須項目を確認（画面を通さない送信も防ぐ） */
function check_(r, m) {
  const req = ['date','time','m4','kind','item','part','process','content'];
  if (r.dept === '加工') req.push('machine');
  const miss = req.filter(k => !String(r[k] || '').trim());
  if (r.item === 'その他' && !String(r.itemOther || '').trim()) miss.push('itemOther');
  if (r.action) {
    if (!r.actTime) miss.push('actTime');
    if (r.ng !== '' && r.ng != null && !/^\d+$/.test(String(r.ng))) miss.push('ng');
  }
  if (miss.length) throw new Error('未入力の項目があります：' + miss.join(','));
  r.qcNeed = !!r.qcNeed; // 画面側で内容から自動判定（課長が確認時に修正）
}

/** 確認印の担当: 課長が記入→部長、部長が記入→課長、作業員→課長
 *  （確認・追記・集計はこのアプリでは行わず、別の集計アプリで行います） */
function checker_(m) {
  const ms = master_(), by = role => (ms.find(x => x.role === role) || {}).name || '';
  if (m.role === '課長') return by('部長');
  if (m.role === '部長') return by('課長');
  return by('課長');
}

/* ---------- 毎朝のメール通知 ----------
 * 新しい記入があった日だけ、毎朝7:30ごろ（7:15〜7:45の間）に下のアドレスへメールを送ります。
 * 使い始めるとき：上の関数の選択で setupNotify を選んで「実行」を1回押し、許可を出してください。
 * 止めたいとき：stopNotify を1回実行します。 */
const NOTIFY_TO = 'k.suzuki@stk-net.biz';
const SHUKEI_URL = 'https://claude.ai/artifact/PmMceeTJ6GcZgu2dQRghVC';

function setupNotify() {
  stopNotify();
  ScriptApp.newTrigger('dailyNotify').timeBased().atHour(7).nearMinute(30).everyDays(1).inTimezone(TZ).create();
  PropertiesService.getScriptProperties().setProperty('notifyLast', String(Date.now()));
  return '毎朝7:30ごろの通知を設定しました（送り先：' + NOTIFY_TO + '）';
}
function stopNotify() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'dailyNotify').forEach(t => ScriptApp.deleteTrigger(t));
}
function toTime_(v) {
  if (v instanceof Date) return v.getTime();
  const m = String(v || '').match(/(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})\D+(\d{1,2}):(\d{2})/);
  return m ? new Date(+m[1], +m[2] - 1, +m[3], +m[4], +m[5]).getTime() : 0;
}
function dailyNotify() {
  const props = PropertiesService.getScriptProperties();
  const last = +(props.getProperty('notifyLast') || 0), now = Date.now();
  const sh = sheet_(), vals = sh.getDataRange().getValues().slice(1), disp = sh.getDataRange().getDisplayValues().slice(1);
  const ci = FIELDS.findIndex(f => f[0] === 'createdAt');
  const list = disp.map((r, i) => ({ o: toObj_(r), t: toTime_(vals[i][ci]) }))
    .filter(x => x.o.id && !x.o.canceled && x.t > last && x.t <= now).map(x => x.o);
  props.setProperty('notifyLast', String(now));
  if (!list.length) return '新しい記入はありません';
  const body = ['異常・4M変化点管理記録に、新しい記入が ' + list.length + ' 件あります。', '',
    ...list.map(r => '・' + r.date + ' ' + r.time + '　' + r.name + '　' + (r.part || '') + ' ' + (r.machine || '') + '\n　' + String(r.contentJa || r.content || '').slice(0, 80)),
    '', '集計アプリで確認してください：', SHUKEI_URL].join('\n');
  MailApp.sendEmail({ to: NOTIFY_TO, subject: '【4M変化点】新しい記入 ' + list.length + ' 件', body: body });
  return list.length + ' 件を通知しました';
}

/* ---------- 写真 ----------
 * 写真の元データは Google ドライブのフォルダ「4M変化点_写真」に保存します。
 * 集計アプリが取り込むまでのあいだ、「写真」シートにも同じ画像を文字にして置いておきます
 * （集計アプリが取り込むと、その文字は消して「取込」に「済」が入ります）。 */
const PHOTO_SHEET = '写真', PHOTO_HEAD = ['記録ID','種類','ファイルID','登録日時','取込','画像1','画像2','画像3','画像4','画像5','画像6','画像7','画像8'];
const PHOTO_MAX = 5, CHUNK = 45000;
function photoSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(PHOTO_SHEET);
  if (!sh) { sh = ss.insertSheet(PHOTO_SHEET); sh.getRange(1, 1, 1, PHOTO_HEAD.length).setValues([PHOTO_HEAD]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}
function photoFolder_() {
  const name = '4M変化点_写真', ss = SpreadsheetApp.getActive();
  const ps = DriveApp.getFileById(ss.getId()).getParents(), parent = ps.hasNext() ? ps.next() : DriveApp.getRootFolder();
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}
/** 写真を足したり消したりして、記録シートに書く「写真」の文字（例：発生2・処置1）を返す */
function photos_(id, add, del) {
  add = add || []; del = del || [];
  if (!add.length && !del.length) { const f = find_(id); return f ? (f.rec.photos || '') : ''; }
  const sh = photoSheet_();
  let rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues() : [];
  // 消す（下の行から）
  for (let i = rows.length - 1; i >= 0; i--) {
    if (rows[i][0] === id && del.includes(rows[i][1])) {
      try { DriveApp.getFileById(rows[i][2]).setTrashed(true); } catch (e) {}
      sh.deleteRow(i + 2);
    }
  }
  rows = rows.filter(r => !(r[0] === id && del.includes(r[1])));
  const cnt = { '発生': 0, '処置': 0 };
  rows.forEach(r => { if (r[0] === id && cnt[r[1]] != null) cnt[r[1]]++; });
  if (add.length) {
    const folder = photoFolder_(), out = [];
    add.forEach(p => {
      if (cnt[p.type] == null || cnt[p.type] >= PHOTO_MAX) return;
      const b64 = String(p.data || '').replace(/^data:image\/\w+;base64,/, '');
      if (!b64) return;
      cnt[p.type]++;
      const file = folder.createFile(Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', id + '_' + p.type + cnt[p.type] + '.jpg'));
      const chunks = [];
      for (let i = 0; i < 8; i++) chunks.push(b64.slice(i * CHUNK, (i + 1) * CHUNK));
      out.push([id, p.type, file.getId(), now_(), ''].concat(chunks));
    });
    if (out.length) sh.getRange(sh.getLastRow() + 1, 1, out.length, PHOTO_HEAD.length).setValues(out);
  }
  return [cnt['発生'] ? '発生' + cnt['発生'] : '', cnt['処置'] ? '処置' + cnt['処置'] : ''].filter(Boolean).join('・');
}
