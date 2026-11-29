/**
 * トヰチ屋 パンのお取り置き予約 — 本番用 Google Apps Script（たたき台）
 * スプレッドシートに紐づけて使う。シート構成は README.md を参照。
 *  - GET  ?action=init  … 商品・臨時休業日・日ごとの予約済み数を返す
 *  - POST {予約内容}     … 検証して「予約」シートに追記し、オーナーとお客さまにメール
 *  - sendPrepSummary    … 翌日の仕込み数をオーナーにメール（時間主導トリガーで毎日夕方に実行）
 *
 * ※ index.html 側の SLOTS / OPEN_DAYS / CUTOFF_HOUR / RANGE_DAYS と同じ値にすること
 */

const OWNER_EMAIL = 'ここにオーナーさまのGmail'; // ← 要変更
const SHOP_NAME   = '天然酵母ベーカリー トヰチ屋';
const SHOP_TEL    = '0940-35-5575';
const SLOTS       = ['7:00〜9:00', '9:00〜11:00', '11:00〜13:00', '13:00〜16:00'];
const OPEN_DAYS   = [0, 1, 3, 4, 6]; // 日月水木土
const CUTOFF_HOUR = 12;              // 前日12時まで
const RANGE_DAYS  = 14;
const MAX_QTY     = 9;
const TZ          = 'Asia/Tokyo';
const WD          = ['日', '月', '火', '水', '木', '金', '土'];

// ---------------------------------------------------------------- GET
function doGet(e) {
  if (e && e.parameter.action === 'init') {
    return json_({ products: readProducts_(), holidays: readHolidays_(), counts: readCounts_() });
  }
  return json_({ ok: false, error: 'unknown action' });
}

// ---------------------------------------------------------------- POST
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const req = JSON.parse(e.postData.contents);
    const err = validate_(req);
    if (err) return json_({ ok: false, error: err });

    // 受け取り日の検証（営業日・臨時休業・締め切り・予約可能期間）
    const dow = dowOf_(req.date);
    if (!OPEN_DAYS.includes(dow) || readHolidays_().includes(req.date)) throw new Error('その日はお休みです');
    const first = firstDay_(), last = addDays_(first, RANGE_DAYS - 1);
    if (req.date < first || req.date > last) throw new Error('受け取り日がご予約可能な期間外です');
    if (!SLOTS.includes(req.slot)) throw new Error('時間帯が不正です');

    // 価格・上限はクライアントの値を信用せず、シートの値で再計算する
    const products = readProducts_();
    const counts = readCounts_()[req.date] || {};
    const want = {};
    const items = req.items.map(i => {
      const p = products.find(x => x.id === i.pid);
      if (!p || !p.active) throw new Error('受付停止中の商品が含まれています');
      if (p.days && !p.days.includes(dow)) throw new Error(`${p.name}はその日は焼きません`);
      const z = p.sizes.find(s => s.label === i.size);
      if (!z) throw new Error('サイズが不正です');
      const opt = p.opt ? String(i.opt) : '';
      if (p.opt && !p.opt.choices.includes(opt)) throw new Error('オプションが不正です');
      const qty = Math.min(MAX_QTY, Math.max(1, Math.floor(Number(i.qty)) || 1));
      want[p.id] = (want[p.id] || 0) + qty;
      return { pid: p.id, name: p.name, size: z.label, opt, qty, price: z.price, limit: p.limit };
    });
    items.forEach(i => {
      if ((counts[i.pid] || 0) + want[i.pid] > i.limit) throw new Error(`${i.name}はご予約の上限に達しました。数を減らしてお試しください`);
    });
    const total = items.reduce((a, i) => a + i.price * i.qty, 0);

    const sh = SpreadsheetApp.getActive().getSheetByName('予約');
    const no = 'T-' + String(sh.getLastRow()).padStart(4, '0');
    const lines = items.map(i => `・${i.name}（${i.size}${i.opt ? '・' + i.opt : ''}）× ${i.qty}　¥${(i.price * i.qty).toLocaleString()}`).join('\n');
    const detail = JSON.stringify(items.map(i => ({ pid: i.pid, size: i.size, opt: i.opt, qty: i.qty })));

    // 受け取り日は文字列として保存（先頭の ' で日付への自動変換を防ぐ）
    sh.appendRow([no, new Date(), "'" + req.date, req.slot, req.name, req.tel, req.email, lines, total, req.memo || '', '受付', detail]);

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

    MailApp.sendEmail(OWNER_EMAIL, `【パンのご予約】${when} ${req.name}様`, '新しいご予約が入りました。\n\n' + body);
    MailApp.sendEmail(req.email, `【${SHOP_NAME}】ご予約ありがとうございます（${no}）`,
      `${req.name} 様\n\nご予約ありがとうございます。以下の内容で承りました。\n\n${body}\n` +
      `ご予約のパンは、選んだ時間帯が終わるまでお取り置きします。\n変更・キャンセルはお電話（${SHOP_TEL}）でご連絡ください。\n\n${SHOP_NAME}`,
      { replyTo: OWNER_EMAIL, name: SHOP_NAME });

    return json_({ ok: true, no });
  } catch (ex) {
    return json_({ ok: false, error: String(ex.message || ex) });
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------- 仕込み数メール
/** トリガー：時間主導型 → 日付ベース → 毎日 午後5〜6時 などに設定 */
function sendPrepSummary() {
  const tomorrow = addDays_(today_(), 1);
  if (!OPEN_DAYS.includes(dowOf_(tomorrow)) || readHolidays_().includes(tomorrow)) return;
  const names = {};
  readProducts_().forEach(p => names[p.id] = p.name);
  const rows = reservationRows_().filter(r => r.date === tomorrow && r.status !== 'キャンセル');
  const g = {};
  rows.forEach(r => r.items.forEach(i => {
    const k = i.pid + '|' + i.size;
    g[k] = g[k] || { name: names[i.pid] || i.pid, size: i.size, n: 0, opt: {} };
    g[k].n += i.qty;
    if (i.opt) g[k].opt[i.opt] = (g[k].opt[i.opt] || 0) + i.qty;
  }));
  const lines = Object.values(g).map(x => `・${x.name}（${x.size}）× ${x.n}` +
    (Object.keys(x.opt).length ? `　[${Object.entries(x.opt).map(([o, n]) => o + ' ' + n).join('・')}]` : ''));
  const list = rows.map(r => `${r.slot}　${r.name} 様（${r.no}）`);
  MailApp.sendEmail(OWNER_EMAIL, `【仕込み数】${jpDate_(tomorrow)} 予約${rows.length}件`,
    rows.length ? `明日のご予約分です。\n\n■ 合計\n${lines.join('\n')}\n\n■ 受け取り予定\n${list.join('\n')}` : '明日のご予約はありません。');
}

// ---------------------------------------------------------------- シート読み込み
/**
 * 「商品」シート:
 * id | 商品名 | 分類 | 説明 | タグ(、区切り) | オプション名 | オプション選択肢(、区切り) |
 * サイズ1 | 価格1 | サイズ2 | 価格2 | 1日の予約上限 | 焼く曜日(例: 日、木、土 / 空欄＝毎営業日) | 受付中(チェック)
 */
function readProducts_() {
  const split = v => String(v || '').split(/[、,，]/).map(s => s.trim()).filter(Boolean);
  const rows = SpreadsheetApp.getActive().getSheetByName('商品').getDataRange().getValues().slice(1);
  return rows.filter(r => r[0]).map(r => {
    const days = split(r[12]).map(d => WD.indexOf(d.replace('曜', '').charAt(0))).filter(d => d >= 0);
    return {
      id: String(r[0]), name: String(r[1]), cat: String(r[2] || ''), desc: String(r[3] || ''), tags: split(r[4]),
      opt: r[5] ? { label: String(r[5]), choices: split(r[6]) } : null,
      sizes: [[r[7], r[8]], [r[9], r[10]]].filter(s => s[0]).map(s => ({ label: String(s[0]), price: Number(s[1]) })),
      limit: Number(r[11]) || 0,
      days: days.length ? days : null,
      active: r[13] === true,
    };
  });
}

/** 「休業日」シート: 日付 | メモ */
function readHolidays_() {
  const sh = SpreadsheetApp.getActive().getSheetByName('休業日');
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => toYmd_(r[0])).filter(Boolean);
}

/**
 * 「予約」シート:
 * 予約番号 | 受付日時 | 受け取り日 | 時間帯 | お名前 | 電話 | メール | 内容 | 合計 | ご要望 | 状態 | 明細JSON
 * 状態はプルダウン（受付／準備済／受け渡し済／キャンセル）。明細JSON列は非表示にしてよい（数の集計に使う）。
 */
function reservationRows_() {
  const sh = SpreadsheetApp.getActive().getSheetByName('予約');
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 12).getValues().filter(r => r[0]).map(r => {
    let items = [];
    try { items = JSON.parse(r[11] || '[]'); } catch (e) {}
    return { no: r[0], date: toYmd_(r[2]), slot: r[3], name: r[4], status: r[10], items };
  });
}

/** { 'yyyy-MM-dd': { pid: 予約数 } }（キャンセル除く・今日以降のみ） */
function readCounts_() {
  const from = today_(), out = {};
  reservationRows_().forEach(r => {
    if (r.status === 'キャンセル' || r.date < from) return;
    out[r.date] = out[r.date] || {};
    r.items.forEach(i => out[r.date][i.pid] = (out[r.date][i.pid] || 0) + Number(i.qty));
  });
  return out;
}

// ---------------------------------------------------------------- util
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
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function firstDay_() {
  const hour = Number(Utilities.formatDate(new Date(), TZ, 'H'));
  return addDays_(today_(), hour < CUTOFF_HOUR ? 1 : 2);
}
function addDays_(ymd, n) {
  const d = new Date(ymd + 'T12:00:00Z'); d.setUTCDate(d.getUTCDate() + n);
  return Utilities.formatDate(d, 'UTC', 'yyyy-MM-dd');
}
function dowOf_(ymd) { return new Date(ymd + 'T12:00:00Z').getUTCDay(); }
function jpDate_(ymd) { const [, m, d] = ymd.split('-').map(Number); return `${m}月${d}日（${WD[dowOf_(ymd)]}）`; }
function toYmd_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  const s = String(v || '').trim().replace(/\//g, '-');
  const m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  return m ? `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}` : '';
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
