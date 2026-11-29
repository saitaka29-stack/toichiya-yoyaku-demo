/**
 * トヰチ屋 パンのお取り置き予約 — 本番用 Google Apps Script
 *
 * 店主さんはスマホのオーナー画面（予約ページURL#admin）だけを使う。
 * このスクリプトとスプレッドシートは「裏側の保存場所」で、店主さんが触る必要はない。
 *   - 商品・お休み・設定 … スクリプトプロパティに保存（オーナー画面から変更）
 *   - 予約               … このスプレッドシートの「予約」シートに自動で追記（控え・バックアップを兼ねる）
 *
 * 設置手順は README.md の「本番化の手順」を参照。
 */

const OWNER_EMAIL = 'ここにオーナーさまのGmail'; // ← 要変更（予約の通知先）
const ADMIN_PIN   = '要変更';                    // ← 要変更（オーナー画面の暗証番号。4〜8桁の数字）
const SHOP_NAME   = '天然酵母ベーカリー トヰチ屋';
const SHOP_TEL    = '0940-35-5575';
const RANGE_DAYS  = 14;   // index.html と同じ値に
const MAX_QTY     = 9;
const TZ          = 'Asia/Tokyo';
const WD          = ['日', '月', '火', '水', '木', '金', '土'];
const SHEET       = '予約';
const HEADER      = ['予約番号', '受付日時', '受け取り日', '時間帯', 'お名前', '電話', 'メール', '内容', '合計', 'ご要望', '状態', '明細JSON'];
const ST_JA       = { new: '受付', ready: '準備済', done: '受け渡し済', cancel: 'キャンセル' };

// ================================================================ 初回だけ実行
/** エディタ上部の関数メニューで setup を選んで ▶実行。シートと初期データを作る */
function setup() {
  sheet_();
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('settings')) p.setProperty('settings', JSON.stringify({
    closedDays: [2, 5], cutoff: 12, slots: ['7:00〜9:00', '9:00〜11:00', '11:00〜13:00', '13:00〜16:00'],
  }));
  if (!p.getProperty('products')) p.setProperty('products', JSON.stringify([]));
  if (!p.getProperty('holidays')) p.setProperty('holidays', JSON.stringify([]));
  // 許可ダイアログを出すため、メール送信の権限もここで確認しておく
  MailApp.getRemainingDailyQuota();
}

// ================================================================ GET：お客さま画面の読み込み
function doGet(e) {
  if (e && e.parameter.action === 'init') {
    const all = readAll_();
    return json_({ first: firstDay_(all.settings.cutoff), products: all.products, settings: all.settings, holidays: all.holidays.filter(h => h >= today_()), counts: counts_(all.reservations) });
  }
  return json_({ ok: false, error: 'unknown action' });
}

// ================================================================ POST
function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (ex) { return json_({ ok: false, error: 'bad request' }); }
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (req.action === 'admin') return json_(admin_(req));
    return json_(reserve_(req));
  } catch (ex) {
    return json_({ ok: false, error: String(ex.message || ex) });
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------- 予約を受ける
function reserve_(req) {
  const err = validate_(req);
  if (err) return { ok: false, error: err };
  const all = readAll_(), s = all.settings;

  const dow = dowOf_(req.date);
  if (s.closedDays.includes(dow) || all.holidays.includes(req.date)) throw new Error('その日はお休みです');
  const first = firstDay_(s.cutoff), last = addDays_(first, RANGE_DAYS - 1);
  if (req.date < first || req.date > last) throw new Error('受け取り日がご予約できる期間の外です（しめきりを過ぎた可能性があります）');
  if (!s.slots.includes(req.slot)) throw new Error('時間帯が変更されました。もう一度お選びください');

  // 値段・上限はお客さま側の値を信用せず、保存されている商品データで計算し直す
  const counts = counts_(all.reservations)[req.date] || {};
  const want = {};
  const items = req.items.map(i => {
    const p = all.products.find(x => x.id === i.pid);
    if (!p || !p.active) throw new Error('受付を止めている商品が含まれています');
    if (p.days && !p.days.includes(dow)) throw new Error(`${p.name}はその日は焼きません`);
    const z = p.sizes.find(sz => sz.label === i.size);
    if (!z) throw new Error(`${p.name}のサイズが変更されました。もう一度お選びください`);
    const opt = p.opt ? String(i.opt) : '';
    if (p.opt && !p.opt.choices.includes(opt)) throw new Error(`${p.name}の切り方が変更されました。もう一度お選びください`);
    const qty = Math.min(MAX_QTY, Math.max(1, Math.floor(Number(i.qty)) || 1));
    want[p.id] = (want[p.id] || 0) + qty;
    return { pid: p.id, name: p.name, size: z.label, opt, qty, price: z.price, limit: p.limit };
  });
  items.forEach(i => {
    if ((counts[i.pid] || 0) + want[i.pid] > i.limit) throw new Error(`${i.name}はご予約の上限に達しました。数を減らしてお試しください`);
  });
  const total = items.reduce((a, i) => a + i.price * i.qty, 0);

  const sh = sheet_();
  const no = 'T-' + String(sh.getLastRow()).padStart(4, '0');
  const lines = items.map(i => `・${i.name}（${i.size}${i.opt ? '・' + i.opt : ''}）× ${i.qty}　¥${(i.price * i.qty).toLocaleString()}`).join('\n');
  const detail = JSON.stringify(items.map(({ limit, ...rest }) => rest));
  // 受け取り日は先頭に ' を付けて文字列のまま保存（日付への自動変換を防ぐ）
  sh.appendRow([no, new Date(), "'" + req.date, req.slot, req.name, "'" + req.tel, req.email, lines, total, req.memo || '', ST_JA.new, detail]);

  const when = `${jpDate_(req.date)} ${req.slot}`;
  const body =
`■ 予約番号：${no}
■ 受け取り：${when}
■ お名前　：${req.name} 様
■ 電話　　：${req.tel}
■ メール　：${req.email}

■ ご予約のパン
${lines}
合計：¥${total.toLocaleString()}（受け取り時にお支払い）
${req.memo ? '\n■ ご要望\n' + req.memo + '\n' : ''}`;

  MailApp.sendEmail(OWNER_EMAIL, `【パンのご予約】${when} ${req.name}様`, '新しいご予約が入りました。\n\n' + body + '\nスマホのオーナー画面で確認できます。');
  MailApp.sendEmail(req.email, `【${SHOP_NAME}】ご予約ありがとうございます（${no}）`,
    `${req.name} 様\n\nご予約ありがとうございます。以下の内容で承りました。\n\n${body}\n` +
    `ご予約のパンは、選んだ時間帯が終わるまでお取り置きします。\n変更・キャンセルはお電話（${SHOP_TEL}）でご連絡ください。\n\n${SHOP_NAME}`,
    { replyTo: OWNER_EMAIL, name: SHOP_NAME });

  return { ok: true, no };
}

// ---------------------------------------------------------------- オーナー画面
function admin_(req) {
  // 暗証番号の総当たり対策：10分間に5回まちがえたら10分ロック
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('pinFails') || 0);
  if (fails >= 5) return { ok: false, error: '暗証番号を何度もまちがえたため、10分ほど待ってからお試しください' };
  if (String(req.pin || '') !== ADMIN_PIN || ADMIN_PIN === '要変更') {
    cache.put('pinFails', String(fails + 1), 600);
    return { ok: false, error: 'auth' };
  }

  const props = PropertiesService.getScriptProperties();
  if (req.op === 'status') {
    if (!ST_JA[req.status]) throw new Error('状態が不正です');
    const sh = sheet_();
    const last = sh.getLastRow();
    if (last >= 2) {
      const nos = sh.getRange(2, 1, last - 1, 1).getValues();
      const i = nos.findIndex(r => r[0] === req.no);
      if (i >= 0) sh.getRange(i + 2, 11).setValue(ST_JA[req.status]);
    }
  } else if (req.op === 'save') {
    if (req.products) props.setProperty('products', JSON.stringify(cleanProducts_(req.products)));
    if (req.holidays) props.setProperty('holidays', JSON.stringify(cleanHolidays_(req.holidays)));
    if (req.settings) props.setProperty('settings', JSON.stringify(cleanSettings_(req.settings)));
  } else if (req.op !== 'load') {
    throw new Error('unknown op');
  }

  const all = readAll_();
  const from = addDays_(today_(), -3);
  return { ok: true, products: all.products, settings: all.settings, holidays: all.holidays, reservations: all.reservations.filter(r => r.date >= from) };
}

// ---------------------------------------------------------------- 仕込み数メール（任意）
/** トリガー：時間主導型 → 日付ベース → 毎日 午後5〜6時 に設定すると、翌日分が届く */
function sendPrepSummary() {
  const all = readAll_(), tomorrow = addDays_(today_(), 1);
  if (all.settings.closedDays.includes(dowOf_(tomorrow)) || all.holidays.includes(tomorrow)) return;
  const rows = all.reservations.filter(r => r.date === tomorrow && r.status !== 'cancel');
  const g = {};
  rows.forEach(r => r.items.forEach(i => {
    const k = i.pid + '|' + i.size;
    g[k] = g[k] || { name: i.name, size: i.size, n: 0, opt: {} };
    g[k].n += i.qty;
    if (i.opt) g[k].opt[i.opt] = (g[k].opt[i.opt] || 0) + i.qty;
  }));
  const lines = Object.values(g).map(x => `・${x.name}（${x.size}）× ${x.n}` +
    (Object.keys(x.opt).length ? `　[${Object.entries(x.opt).map(([o, n]) => o + ' ' + n).join('・')}]` : ''));
  const list = rows.map(r => `${r.slot}　${r.name} 様（${r.no}）`);
  MailApp.sendEmail(OWNER_EMAIL, `【仕込み数】${jpDate_(tomorrow)} 予約${rows.length}件`,
    rows.length ? `明日のご予約分です。\n\n■ 合計\n${lines.join('\n')}\n\n■ 受け取り予定\n${list.join('\n')}` : '明日のご予約はありません。');
}

// ================================================================ 読み書き
function readAll_() {
  const p = PropertiesService.getScriptProperties();
  const get = (k, d) => { try { return JSON.parse(p.getProperty(k)) || d; } catch (e) { return d; } };
  return {
    products: get('products', []),
    holidays: get('holidays', []),
    settings: get('settings', { closedDays: [2, 5], cutoff: 12, slots: ['7:00〜9:00'] }),
    reservations: reservations_(),
  };
}

function sheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) { sh = ss.insertSheet(SHEET); sh.appendRow(HEADER); sh.setFrozenRows(1); }
  return sh;
}

function reservations_() {
  const sh = sheet_();
  if (sh.getLastRow() < 2) return [];
  const toKey = Object.fromEntries(Object.entries(ST_JA).map(([k, v]) => [v, k]));
  return sh.getRange(2, 1, sh.getLastRow() - 1, 12).getValues().filter(r => r[0]).map(r => {
    let items = [];
    try { items = JSON.parse(r[11] || '[]'); } catch (e) {}
    return {
      no: String(r[0]), createdAt: r[1] instanceof Date ? r[1].toISOString() : String(r[1]),
      date: toYmd_(r[2]), slot: String(r[3]), name: String(r[4]), tel: String(r[5]), email: String(r[6]),
      memo: String(r[9] || ''), status: toKey[r[10]] || 'new', items,
    };
  });
}

/** { 'yyyy-MM-dd': { pid: 予約数 } }（キャンセル除く・今日以降） */
function counts_(rs) {
  const from = today_(), out = {};
  rs.forEach(r => {
    if (r.status === 'cancel' || r.date < from) return;
    out[r.date] = out[r.date] || {};
    r.items.forEach(i => out[r.date][i.pid] = (out[r.date][i.pid] || 0) + Number(i.qty));
  });
  return out;
}

// ---------------------------------------------------------------- 入力チェック
const str_ = (v, max) => String(v == null ? '' : v).trim().slice(0, max);

function cleanProducts_(list) {
  if (!Array.isArray(list) || list.length > 50) throw new Error('商品の数が多すぎます');
  return list.map(p => {
    const sizes = (p.sizes || []).slice(0, 3).map(z => ({ label: str_(z.label, 10), price: Math.max(0, Math.floor(Number(z.price) || 0)) }))
      .filter(z => z.label && z.price > 0);
    if (!str_(p.name, 40) || !sizes.length) throw new Error('商品名と値段を入れてください');
    const days = Array.isArray(p.days) ? p.days.map(Number).filter(d => d >= 0 && d <= 6) : null;
    const choices = p.opt ? (p.opt.choices || []).map(c => str_(c, 12)).filter(Boolean).slice(0, 5) : [];
    return {
      id: str_(p.id, 20).replace(/[^\w-]/g, '') || 'p' + Date.now().toString(36),
      name: str_(p.name, 40), cat: str_(p.cat, 20), desc: str_(p.desc, 120),
      opt: choices.length ? { label: str_(p.opt.label, 10) || 'スライス', choices } : null,
      sizes, limit: Math.min(99, Math.max(1, Math.floor(Number(p.limit) || 1))),
      days: days && days.length ? days : null, active: p.active === true,
    };
  });
}
function cleanHolidays_(list) {
  if (!Array.isArray(list)) throw new Error('bad holidays');
  const from = addDays_(today_(), -7);
  return [...new Set(list.map(String).filter(d => /^\d{4}-\d{2}-\d{2}$/.test(d) && d >= from))].sort().slice(0, 100);
}
function cleanSettings_(s) {
  const closedDays = [...new Set((s.closedDays || []).map(Number).filter(d => d >= 0 && d <= 6))];
  if (closedDays.length >= 7) throw new Error('全部お休みにはできません');
  const slots = (s.slots || []).map(x => str_(x, 20)).filter(Boolean).slice(0, 8);
  if (!slots.length) throw new Error('受け取り時間帯を1つ以上残してください');
  return { closedDays, cutoff: Math.min(22, Math.max(6, Math.floor(Number(s.cutoff) || 12))), slots };
}
function validate_(r) {
  if (!r || !Array.isArray(r.items) || !r.items.length || r.items.length > 20) return 'パンが選ばれていません';
  if (r.website) return 'invalid'; // スパム対策用の隠し項目（人間は空のまま）
  if (!r.name || String(r.name).length > 50) return 'お名前を確認してください';
  if (!/^[0-9０-９\-－ ()（）+]{10,15}$/.test(r.tel || '')) return '電話番号を確認してください';
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(r.email || '') || String(r.email).length > 100) return 'メールアドレスを確認してください';
  if (!/^\d{4}-\d{2}-\d{2}$/.test(r.date || '') || !r.slot) return '受け取り日時を選んでください';
  if (r.memo && String(r.memo).length > 500) return 'ご要望は500文字以内でお願いします';
  return '';
}

// ---------------------------------------------------------------- 日付
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function firstDay_(cutoff) {
  const hour = Number(Utilities.formatDate(new Date(), TZ, 'H'));
  return addDays_(today_(), hour < cutoff ? 1 : 2);
}
function addDays_(ymd, n) {
  const d = new Date(ymd + 'T12:00:00Z'); d.setUTCDate(d.getUTCDate() + n);
  return Utilities.formatDate(d, 'UTC', 'yyyy-MM-dd');
}
function dowOf_(ymd) { return new Date(ymd + 'T12:00:00Z').getUTCDay(); }
function jpDate_(ymd) { const [, m, d] = ymd.split('-').map(Number); return `${m}月${d}日（${WD[dowOf_(ymd)]}）`; }
function toYmd_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  const m = String(v || '').trim().replace(/\//g, '-').match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  return m ? `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}` : '';
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
