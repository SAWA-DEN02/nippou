/* ---------- 日報の音声入力 ----------
 * 各項目の 🎤 を押して話すと、聞き取った言葉をその欄に入れる（手入力もそのまま使える）。
 * 音声の聞き取りはブラウザの機能（Web Speech API）を使う。iPhone は Apple、Android は Google のサーバーで文字にする。
 * 振り分けの処理（parseXxx / matchXxx）は画面に触らないので、node でもテストできる。
 */

/* ===== 言葉の振り分け（画面に触らない） ===== */

const KANJI_DIGIT = { '〇': 0, '零': 0, '一': 1, '二': 2, '三': 3, '四': 4, '五': 5, '六': 6, '七': 7, '八': 8, '九': 9 };
const KANJI_UNIT = { '十': 10, '百': 100, '千': 1000 };

// 全角の数字・記号を半角に
function toHalf(s) {
  return String(s || '').replace(/[０-９：，]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xFEE0));
}

// 「千五百」「1万2000」「十二」などを数にする
function jaNumber(s) {
  let total = 0, section = 0, current = 0, hasDigit = false;
  for (const ch of String(s).replace(/,/g, '')) {
    if (/[0-9]/.test(ch)) { current = current * 10 + Number(ch); hasDigit = true; }
    else if (ch in KANJI_DIGIT) { current = current * 10 + KANJI_DIGIT[ch]; hasDigit = true; }
    else if (ch in KANJI_UNIT) { section += (hasDigit ? current : 1) * KANJI_UNIT[ch]; current = 0; hasDigit = false; }
    else if (ch === '万') { total += ((section + current) || 1) * 10000; section = 0; current = 0; hasDigit = false; }
  }
  return total + section + current;
}

// 文の中の漢数字をアラビア数字にする（時間・金額の読み取り用。作業内容などの文には使わない）
function kanjiToDigits(s) {
  return toHalf(s).replace(/[0-9〇零一二三四五六七八九十百千万,]+/g, m => {
    if (/^,+$/.test(m)) return m;
    return String(jaNumber(m));
  });
}

// 名前のゆれをそろえる（空白、旧字、話し言葉の「さん」など）
const VARIANT = { '澤': '沢', '邊': '辺', '邉': '辺', '髙': '高', '齋': '斎', '齊': '斎', '濱': '浜', '嶋': '島', '﨑': '崎', '櫻': '桜', '廣': '広', '國': '国', '團': '団' };
function normName(s) {
  return toHalf(s).replace(/[\s　・、。,.]/g, '').replace(/./g, c => VARIANT[c] || c).toLowerCase();
}

/* 時間：「午前8時から午後5時30分」「8時半から5時」「8:30〜17:00」
 * 戻り値 { start: 'HH:MM' | null, end: 'HH:MM' | null } */
function parseTimes(text) {
  let t = kanjiToDigits(text).replace(/時半/g, '時30分').replace(/正午/g, '12時');
  const re = /(午前|午後|朝|夕方|夜|昼)?\s*(\d{1,2})\s*(?:時|:)\s*(?:(\d{1,2})\s*分?)?/g;
  const found = [];
  let m;
  while ((m = re.exec(t)) && found.length < 2) {
    let h = Number(m[2]), min = m[3] ? Number(m[3]) : 0;
    if (h > 24 || min > 59) continue;
    found.push({ h, min, period: m[1] || '', index: m.index });
  }
  if (!found.length) return { start: null, end: null };
  const pm = p => /午後|夕方|夜/.test(p);
  found.forEach(f => { if (pm(f.period) && f.h < 12) f.h += 12; });
  if (found.length === 2) {
    const [a, b] = found;
    // 「午後1時から5時」は5時も午後。何も言わずに終わりが始まりより前なら午後とみる（8時から5時 → 17時）
    if (!b.period && pm(a.period) && b.h < 12) b.h += 12;
    else if (!b.period && b.h * 60 + b.min <= a.h * 60 + a.min && b.h + 12 <= 24) b.h += 12;
  }
  const fmt = f => `${String(f.h).padStart(2, '0')}:${String(f.min).padStart(2, '0')}`;
  if (found.length === 2) return { start: fmt(found[0]), end: fmt(found[1]) };
  // 1つだけなら、「まで」「終わり」が付いていれば終わりの時間
  const after = t.slice(found[0].index);
  return /まで|終わ|終了|あがり|上がり/.test(after) ? { start: null, end: fmt(found[0]) } : { start: fmt(found[0]), end: null };
}

/* 金額：「1500円」「千五百円」「なし」 → 数（なしは 0）。読めなければ null */
function parseYen(text) {
  const t = kanjiToDigits(text);
  if (/なし|無し|ない|ゼロ|0円|いらない/.test(t) && !/[1-9]/.test(t)) return 0;
  const m = t.match(/\d[\d,]*/);
  return m ? Number(m[0].replace(/,/g, '')) : null;
}

/* 日付：「今日」「昨日」「おととい」「12月5日」「5日」 → 'YYYY-MM-DD'。読めなければ null */
function parseDate(text, today) {
  const base = today ? new Date(today) : new Date();
  base.setHours(0, 0, 0, 0);
  const t = kanjiToDigits(text);
  const fmt = d => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  const shift = n => { const d = new Date(base); d.setDate(d.getDate() + n); return fmt(d); };
  if (/一昨日|おととい|1昨日/.test(text) || /1昨日/.test(t)) return shift(-2);
  if (/昨日|きのう/.test(text)) return shift(-1);
  if (/今日|本日|きょう/.test(text)) return shift(0);
  let m = t.match(/(\d{1,2})\s*月\s*(\d{1,2})\s*日/);
  if (m) {
    const mon = Number(m[1]), day = Number(m[2]);
    let y = base.getFullYear();
    // 日報なので先の日付は考えにくい。今年の日付にして2か月以上先になるなら去年とみる（1月に「12月28日」→ 去年の12月28日）
    const d = new Date(y, mon - 1, day);
    if (d - base > 60 * 86400000) d.setFullYear(y - 1);
    return (d.getMonth() === mon - 1) ? fmt(d) : null;
  }
  m = t.match(/(\d{1,2})\s*日/);
  if (m) {
    const day = Number(m[1]);
    const d = new Date(base.getFullYear(), base.getMonth(), day);
    if (d > base) d.setMonth(d.getMonth() - 1);   // 先の日なら先月
    return d.getDate() === day ? fmt(d) : null;
  }
  return null;
}

/* 現場名：言った言葉に近い現場を、近い順に返す（[{ site, score }]） */
function matchSites(spoken, siteList) {
  const said = normName(spoken).replace(/(の現場|現場|です|でした|に行きました|へ行きました)$/, '');
  if (!said) return [];
  const bigrams = s => { const a = []; for (let i = 0; i < s.length - 1; i++) a.push(s.slice(i, i + 2)); return a; };
  const saidBi = bigrams(said);
  return siteList.map(site => {
    const n = normName(site);
    let score = 0;
    if (n === said) score = 100;
    else if (n.includes(said)) score = 90;              // 「渋谷」→ 渋谷区　円山町
    else if (said.includes(n)) score = 85;              // 正式名を全部言った
    else {
      // 「恵比寿の現場」のように、現場名の一部（空白で区切った言葉）が入っている
      const tokens = String(site).split(/[\s　]+/).map(normName).filter(x => x.length >= 2);
      if (tokens.some(tk => said.includes(tk))) score = 80;
      else if (saidBi.length) {
        // 聞き間違いで少し違うとき用：2文字ずつの重なり具合
        const hit = saidBi.filter(b => n.includes(b)).length / saidBi.length;
        if (hit >= 0.5) score = Math.round(hit * 60);
      }
    }
    return { site, score };
  }).filter(x => x.score > 0).sort((a, b) => b.score - a.score);
}

/* 作業者：「山田と澤田」「全員」「山田さんだけ」 → { names: [...], only: bool } */
function matchWorkers(spoken, workerList) {
  const said = normName(spoken);
  if (/全員|みんな|皆/.test(said)) return { names: workerList.slice(), only: true };
  const names = workerList.filter(w => {
    const n = normName(w).replace(/さん$/, '');
    if (n && said.includes(n)) return true;
    // 「山田 太郎」のように登録していて、名字だけ言ったとき
    const first = String(w).split(/[\s　]+/)[0];
    const f = normName(first);
    return f.length >= 2 && said.includes(f);
  });
  return { names, only: /だけ|のみ/.test(said) };
}

/* ===== 画面 ===== */

const VOICE_FIELDS = {
  date:    { title: '日付', ex: '例：「今日」「昨日」「12月5日」' },
  site:    { title: '現場名', ex: '例：「渋谷」「恵比寿の現場」' },
  workers: { title: '作業者', ex: '例：「山田と澤田」「全員」「山田さんだけ」' },
  time:    { title: '作業時間', ex: '例：「午前8時から午後5時30分」「8時半から5時」' },
  task:    { title: '作業内容', ex: '話した内容が1行ぶん入ります。話し終わったら「これで入れる」', long: true },
  parking: { title: '駐車場代', ex: '例：「500円」「千五百円」「なし」' },
  highway: { title: '高速代', ex: '例：「1530円」「なし」' },
  notes:   { title: '備考', ex: '話した内容が備考に足されます。話し終わったら「これで入れる」', long: true }
};

let voiceRec = null;       // 聞き取り中の SpeechRecognition
let voiceField = '';
let voiceText = '';
let voiceError = '';
let voiceChoiceList = [];  // 現場の選択肢

function voiceSupported() {
  return !!(window.SpeechRecognition || window.webkitSpeechRecognition);
}

function startVoice(field) {
  const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
  if (!SR) {
    showToast('この端末・ブラウザでは🎤が使えません。キーボードのマイクで話してね', 'red');
    return;
  }
  stopVoiceRec(true);
  voiceField = field; voiceText = ''; voiceError = '';
  const conf = VOICE_FIELDS[field];
  document.getElementById('voiceTitle').textContent = `🎤 ${conf.title}を話してください`;
  document.getElementById('voiceEx').textContent = conf.ex;
  document.getElementById('voiceLive').textContent = '聞いています…';
  document.getElementById('voiceLive').classList.add('waiting');
  document.getElementById('voiceChoices').innerHTML = '';
  document.getElementById('voiceDoneBtn').style.display = '';
  document.getElementById('voiceRetryBtn').style.display = 'none';
  document.getElementById('voiceBg').classList.add('show');

  const rec = new SR();
  rec.lang = 'ja-JP';
  rec.interimResults = true;
  // 作業内容・備考は少し間があいても続けて聞く。ほかは話し終わったら自動で入れる
  rec.continuous = !!conf.long;
  rec.onresult = e => {
    let t = '';
    for (let i = 0; i < e.results.length; i++) t += e.results[i][0].transcript;
    voiceText = t;
    const live = document.getElementById('voiceLive');
    live.textContent = t || '聞いています…';
    live.classList.toggle('waiting', !t);
  };
  rec.onerror = e => {
    if (e.error === 'aborted') return;
    voiceError = e.error === 'not-allowed' || e.error === 'service-not-allowed'
      ? 'マイクが許可されていません。設定でマイクを許可してください'
      : e.error === 'no-speech' ? '聞き取れませんでした。もう一度どうぞ'
      : e.error === 'network' ? '通信できませんでした。電波の良いところでもう一度どうぞ'
      : '聞き取りがうまくいきませんでした（' + e.error + '）';
  };
  rec.onend = () => {
    if (voiceRec !== rec) return;   // やめた・別の項目を始めたとき
    voiceRec = null;
    const text = voiceText.trim();
    if (text) applyVoice(voiceField, text);
    else showVoiceMessage(voiceError || '聞き取れませんでした。もう一度どうぞ');
  };
  voiceRec = rec;
  try { rec.start(); }
  catch (e) { voiceRec = null; showVoiceMessage('🎤を始められませんでした。もう一度押してください'); }
}

// 聞き取りを止める。silent なら結果を使わずに捨てる
function stopVoiceRec(silent) {
  const rec = voiceRec;
  if (!rec) return;
  if (silent) { voiceRec = null; try { rec.abort(); } catch (e) {} }
  else { try { rec.stop(); } catch (e) {} }   // onend で結果を入れる
}

function voiceDone() {
  if (voiceRec) stopVoiceRec(false);
  else if (voiceText.trim()) applyVoice(voiceField, voiceText.trim());
  else closeVoice();
}

function closeVoice() {
  stopVoiceRec(true);
  document.getElementById('voiceBg').classList.remove('show');
}

function showVoiceMessage(msg) {
  const live = document.getElementById('voiceLive');
  live.textContent = msg;
  live.classList.add('waiting');
  document.getElementById('voiceDoneBtn').style.display = 'none';
  document.getElementById('voiceRetryBtn').style.display = '';
}

// 入れた欄を少し光らせて、どこに入ったか分かるようにする
function flashField(el) {
  if (!el) return;
  el.classList.remove('voice-flash');
  void el.offsetWidth;
  el.classList.add('voice-flash');
  el.scrollIntoView({ block: 'center', behavior: 'smooth' });
}

function applyVoice(field, text) {
  const done = (msg, el) => { closeVoice(); showToast(msg, 'green'); flashField(el); };
  const fail = msg => { showVoiceMessage(`「${text}」\n${msg}`); };

  if (field === 'date') {
    const d = parseDate(text);
    if (!d) return fail('日付が分かりませんでした。「今日」「12月5日」のように話してね');
    const el = document.getElementById('reportDate');
    el.value = d;
    return done(`日付を ${d.replace(/-/g, '/')} にしました`, el);
  }
  if (field === 'site') return showSiteChoices(text);
  if (field === 'workers') {
    const r = matchWorkers(text, workers);
    if (!r.names.length) return fail('登録している作業者が見つかりませんでした');
    selectedWorkers = r.only ? r.names.slice() : Array.from(new Set(selectedWorkers.concat(r.names)));
    renderWorkerPills();
    return done(`作業者：${selectedWorkers.join('、')}`, document.getElementById('workerPills'));
  }
  if (field === 'time') {
    const r = parseTimes(text);
    if (!r.start && !r.end) return fail('時間が分かりませんでした。「8時から5時半」のように話してね');
    if (r.start) document.getElementById('startTime').value = r.start;
    if (r.end) {
      // 「5時半まで」だけ言ったとき、始まり（8:00 など）より前なら午後とみる
      const cur = document.getElementById('startTime').value;
      let [h, mi] = r.end.split(':').map(Number);
      if (!r.start && cur && r.end <= cur && h + 12 <= 24) h += 12;
      document.getElementById('endTime').value = `${String(h).padStart(2, '0')}:${String(mi).padStart(2, '0')}`;
    }
    const s = document.getElementById('startTime').value, e = document.getElementById('endTime').value;
    return done(`作業時間を ${s} 〜 ${e} にしました`, document.querySelector('#reportPage .time-row'));
  }
  if (field === 'parking' || field === 'highway') {
    const n = parseYen(text);
    if (n === null) return fail('金額が分かりませんでした。「500円」のように話してね');
    const el = document.getElementById(field);
    el.value = n ? String(n) : '';
    return done(`${VOICE_FIELDS[field].title}：${n ? n.toLocaleString() + '円' : 'なし'}`, el);
  }
  if (field === 'task') {
    // 空いている行があればそこに、無ければ行を足して入れる
    let areas = Array.from(document.querySelectorAll('#taskList .task-row textarea'));
    let target = areas.find(a => !a.value.trim());
    if (!target) { addTask(); areas = Array.from(document.querySelectorAll('#taskList .task-row textarea')); target = areas[areas.length - 1]; }
    target.value = text;
    return done('作業内容を入れました', target);
  }
  if (field === 'notes') {
    const el = document.getElementById('notes');
    el.value = el.value.trim() ? el.value.replace(/\s+$/, '') + '\n' + text : text;
    return done('備考に入れました', el);
  }
}

// 現場名：1つに決まればそのまま入れる。いくつかあれば選んでもらう
function showSiteChoices(text) {
  const list = matchSites(text, sites);
  const top = list.length ? list[0].score : 0;
  // 名前がぴったり、または一部が合う現場が1つだけならそれに決める
  const sure = list.filter(x => x.score >= 80);
  if (sure.length === 1 && (list.length === 1 || list[1].score < 80)) return chooseSite(sure[0].site);

  voiceChoiceList = (top >= 80 ? sure : list).slice(0, 8).map(x => x.site);
  const live = document.getElementById('voiceLive');
  live.textContent = voiceChoiceList.length ? `「${text}」\nどの現場ですか？` : `「${text}」\n一致する現場がありませんでした`;
  live.classList.remove('waiting');
  const btns = voiceChoiceList.map((s, i) => `<button class="voice-choice" onclick="chooseSite(voiceChoiceList[${i}])">${escHtml(s)}</button>`);
  voiceChoiceList.push(text);
  btns.push(`<button class="voice-choice new" onclick="chooseSite(voiceChoiceList[${voiceChoiceList.length - 1}], true)">＋「${escHtml(text)}」を新しい現場として入れる</button>`);
  document.getElementById('voiceChoices').innerHTML = btns.join('');
  document.getElementById('voiceDoneBtn').style.display = 'none';
  document.getElementById('voiceRetryBtn').style.display = '';
}

function chooseSite(site, isNew) {
  const sel = document.getElementById('siteName');
  if (!isNew && sites.includes(site)) {
    sel.value = site;
    document.getElementById('newSiteInput').value = '';
  } else {
    sel.value = NEW_SITE;
    document.getElementById('newSiteInput').value = site;
  }
  onSiteChange();
  closeVoice();
  showToast(`現場名：${site}`, 'green');
  flashField(sel.closest('.select-wrap'));
}

// node でテストするとき用
if (typeof module !== 'undefined') {
  module.exports = { jaNumber, kanjiToDigits, parseTimes, parseYen, parseDate, matchSites, matchWorkers, normName };
}
