"use strict";
const SCOPES = ["Files.ReadWrite.AppFolder"];
const ROOT = "https://graph.microsoft.com/v1.0/me/drive/special/approot";
const START = "2027-01-01";
const CATS = ["資産", "負債", "純資産", "収益", "費用"];
// 大分類コードは CATS の順(1〜5)。中分類は [コード, 名称]
const DEFAULT_GROUPS = [["11", "流動資産"], ["12", "固定資産"], ["21", "流動負債"], ["22", "固定負債"], ["31", "純資産"], ["41", "収益"], ["51", "費用"]];
const MASTER = encodeURIComponent("科目マスタ.xlsx");
const XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const HEAD = {
  科目: ["科目コード", "科目名", "大分類コード", "大分類名", "中分類コード", "中分類名", "表示順", "非表示"],
  補助科目: ["科目コード", "補助コード", "補助科目名", "表示順", "非表示"]
};
const $ = s => document.querySelector(s);
// 入力欄の金額を3桁区切りにする(数字として読めない途中の入力は、そのまま)
const fmtAmt = v => { const s = String(v ?? ""), n = num(s); return s.trim() === "" || Number.isNaN(n) ? s : n.toLocaleString("ja-JP"); };
function formatWhileTyping(e) {
  const el = e.target;
  if (e.isComposing || !el.matches?.("input.amt")) return;
  const next = fmtAmt(el.value);
  if (next === el.value) return;
  // カンマが増減しても、カーソルを同じ数字の後ろに保つ
  const digits = el.value.slice(0, el.selectionStart).normalize("NFKC").replace(/[^\d-]/g, "").length;
  el.value = next;
  let pos = 0;
  for (let n = 0; pos < next.length && n < digits; pos++) if (/[\d-]/.test(next[pos])) n++;
  el.setSelectionRange(pos, pos);
}
document.addEventListener("input", formatWhileTyping, true);
document.addEventListener("compositionend", formatWhileTyping, true);
const esc = v => String(v ?? "").replace(/[&<>"']/g, c => `&#${c.charCodeAt(0)};`);
const yen = n => n.toLocaleString("ja-JP");
const num = v => { const s = String(v).normalize("NFKC").replace(/[,\s円]/g, ""); return /^-?\d+$/.test(s) ? Number(s) : s === "" ? 0 : NaN; };
const load = k => { try { return localStorage.getItem(k) || ""; } catch { return ""; } };
const store = (k, v) => { try { localStorage.setItem(k, v); } catch {} };
const say = m => { $("#msg").textContent = m; };
const pad = n => String(n).padStart(2, "0");
// 端末の設定にかかわらず、日本時間の今日(YYYY-MM-DD)
const today = () => new Intl.DateTimeFormat("sv-SE", { timeZone: "Asia/Tokyo" }).format(new Date());

let client, data, etag = null, masterTag = null, masterErrors = [], tab = "entry", busy = false;

/* ---------- サインインとOneDrive ---------- */
async function signInClient() {
  const c = new msal.PublicClientApplication({
    auth: { clientId: load("clientId"), authority: "https://login.microsoftonline.com/consumers", redirectUri: location.origin + location.pathname },
    cache: { cacheLocation: "localStorage" }
  });
  await c.initialize();
  const result = await c.handleRedirectPromise();
  const account = result?.account || c.getAllAccounts()[0];
  if (account) c.setActiveAccount(account);
  return c;
}
async function token() {
  const account = client.getActiveAccount();
  try { return (await client.acquireTokenSilent({ scopes: SCOPES, account })).accessToken; }
  catch (e) {
    if (e instanceof msal.InteractionRequiredAuthError || ["monitor_window_timeout", "timed_out"].includes(e.errorCode)) {
      await client.acquireTokenRedirect({ scopes: SCOPES, account });
      return new Promise(() => {});
    }
    throw e;
  }
}
async function api(path, options = {}) {
  return fetch(ROOT + path, { cache: "no-store", ...options, headers: { ...options.headers, Authorization: "Bearer " + await token() } });
}
async function fail(res) { throw new Error("OneDrive HTTP " + res.status + " " + await res.text()); }
async function meta(name) {
  const res = await api(":/" + name);
  if (res.status === 404) return null;
  if (!res.ok) await fail(res);
  return res.json();
}
async function download(m) {
  const res = await fetch(m["@microsoft.graph.downloadUrl"], { cache: "no-store" });
  if (!res.ok) await fail(res);
  return res;
}
async function put(name, type, body, query = "", headers = {}) {
  const res = await api(`:/${name}:/content${query}`, { method: "PUT", headers: { "Content-Type": type, ...headers }, body });
  if (res.status === 409 || res.status === 412) return null;
  if (res.status === 423) throw new Error("ファイルがExcelなどで開かれています。閉じてから、もう一度操作してください");
  if (!res.ok) await fail(res);
  return res.json();
}
// 読み込んだ版のままのときだけ上書きする
const save = (name, type, body, tag) => tag
  ? put(name, type, body, "", { "If-Match": tag })
  : put(name, type, body, "?@microsoft.graph.conflictBehavior=fail");

async function pull() {
  // アプリ用フォルダは呼び出すまで作られないことがある
  if (!(await api("")).ok) await api("/children");
  const m = await meta("data.json");
  data = m ? await (await download(m)).json() : { version: 1, entries: [], recurring: [], nextNo: 1 };
  data.lastCode ??= {}; data.lastSub ??= {};
  etag = m?.eTag ?? null;
  let x = await meta(MASTER);
  if (!x) {
    await save(MASTER, XLSX, writeXlsx(masterSheets([])), null);
    x = await meta(MASTER);
  }
  masterTag = x.eTag;
  const parsed = parseMaster(await readXlsx(await (await download(x)).arrayBuffer()), data);
  data.accounts = parsed.accounts; masterErrors = parsed.errors;
  // 空欄だった科目コードなどは、自動で振ってファイルに書き戻す
  if (!masterErrors.length && parsed.filled) {
    try {
      const saved = await save(MASTER, XLSX, writeXlsx(masterSheets(data.accounts)), masterTag);
      if (saved) masterTag = saved.eTag;
    } catch (e) { masterErrors = ["自動で振ったコードを書き戻せません。" + e.message]; }
  }
}

/* データを書き換えて保存する。科目はExcel、仕訳はJSONに保存する */
async function commit(change) {
  if (busy) return false;
  if (masterErrors.length) { say("科目マスタ.xlsx を直してから、「設定」で読み込み直してください"); return false; }
  busy = true; say("保存中…");
  try {
    const next = structuredClone(data);
    change(next);
    sortAccounts(next.accounts);
    const [m, x] = [await meta("data.json"), await meta(MASTER)];
    const stale = async () => { await pull(); say("別の場所で更新されていたため、読み込み直しました。内容を確認して、もう一度操作してください。"); render(); return false; };
    if ((m?.eTag ?? null) !== etag || (x?.eTag ?? null) !== masterTag) return await stale();
    if (JSON.stringify(next.accounts) !== JSON.stringify(data.accounts)) {
      const saved = await save(MASTER, XLSX, writeXlsx(masterSheets(next.accounts)), masterTag);
      if (!saved) return await stale();
      masterTag = saved.eTag; data.accounts = structuredClone(next.accounts);
    }
    const { accounts, ...body } = next;
    const saved = await save("data.json", "application/json", JSON.stringify(body), etag);
    if (!saved) return await stale();
    data = next; etag = saved.eTag;
    try { await exportCsv(); say("保存しました"); }
    catch (e) { say("データは保存しましたが、Excel用CSVの更新に失敗しました。設定の「CSVを再出力」を押してください。\n" + e.message); }
    return true;
  } catch (e) { say("保存できませんでした: " + e.message); return false; }
  finally { busy = false; }
}

/* ---------- xlsx の読み書き(端末内で処理し、外部ライブラリは使わない) ---------- */
async function unzip(buf) {
  const v = new DataView(buf), dec = new TextDecoder(), files = {};
  let end = buf.byteLength - 22;
  while (end >= 0 && v.getUint32(end, true) !== 0x06054b50) end--;
  if (end < 0) throw new Error("科目マスタ.xlsx を読み取れません");
  let p = v.getUint32(end + 16, true);
  for (let n = v.getUint16(end + 10, true); n > 0; n--) {
    const method = v.getUint16(p + 10, true), size = v.getUint32(p + 20, true), nameLen = v.getUint16(p + 28, true), local = v.getUint32(p + 42, true);
    const name = dec.decode(new Uint8Array(buf, p + 46, nameLen));
    const start = local + 30 + v.getUint16(local + 26, true) + v.getUint16(local + 28, true);
    files[name] = async () => {
      const raw = new Blob([new Uint8Array(buf, start, size)]);
      return new Response(method === 0 ? raw : raw.stream().pipeThrough(new DecompressionStream("deflate-raw"))).text();
    };
    p += 46 + nameLen + v.getUint16(p + 30, true) + v.getUint16(p + 32, true);
  }
  return files;
}
async function readXlsx(buf) {
  const files = await unzip(buf);
  const xml = async name => new DOMParser().parseFromString(await files[name](), "application/xml");
  const all = (node, tag) => [...node.getElementsByTagNameNS("*", tag)];
  const text = node => all(node, "t").filter(t => t.parentNode.localName !== "rPh").map(t => t.textContent).join(""); // ふりがなは除く
  const rels = all(await xml("xl/_rels/workbook.xml.rels"), "Relationship");
  const shared = files["xl/sharedStrings.xml"] ? all(await xml("xl/sharedStrings.xml"), "si").map(text) : [];
  const book = {};
  for (const sheet of all(await xml("xl/workbook.xml"), "sheet")) {
    const rid = sheet.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id");
    let target = rels.find(r => r.getAttribute("Id") === rid).getAttribute("Target");
    target = target.startsWith("/") ? target.slice(1) : "xl/" + target;
    const rows = [];
    all(await xml(target), "row").forEach(row => {
      const cells = [];
      all(row, "c").forEach(c => {
        const col = [...c.getAttribute("r").replace(/\d/g, "")].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
        const type = c.getAttribute("t"), val = all(c, "v")[0]?.textContent ?? "";
        cells[col] = type === "s" ? shared[Number(val)] : type === "inlineStr" ? text(c) : val;
      });
      rows[Number(row.getAttribute("r")) - 1] = Array.from(cells, x => String(x ?? "").trim());
    });
    book[sheet.getAttribute("name")] = Array.from(rows, r => r ?? []);
  }
  return book;
}
const CRC = Array.from({ length: 256 }, (_, n) => { for (let k = 0; k < 8; k++) n = n & 1 ? 0xedb88320 ^ (n >>> 1) : n >>> 1; return n >>> 0; });
function zip(entries) {
  const enc = new TextEncoder(), parts = [], dir = [];
  let offset = 0;
  const bytes = list => { const out = []; for (const [n, v] of list) for (let i = 0; i < n; i++) out.push((v >>> (8 * i)) & 255); return new Uint8Array(out); };
  for (const [name, content] of entries) {
    const n = enc.encode(name), d = enc.encode(content);
    const crc = (d.reduce((c, b) => CRC[(c ^ b) & 255] ^ (c >>> 8), 0xffffffff) ^ 0xffffffff) >>> 0;
    const common = [[2, 20], [2, 0x800], [2, 0], [2, 0], [2, 0x21], [4, crc], [4, d.length], [4, d.length], [2, n.length], [2, 0]];
    parts.push(bytes([[4, 0x04034b50], ...common]), n, d);
    dir.push(bytes([[4, 0x02014b50], [2, 20], ...common, [2, 0], [2, 0], [2, 0], [4, 0], [4, offset]]), n);
    offset += 30 + n.length + d.length;
  }
  const size = dir.reduce((t, x) => t + x.length, 0);
  return new Blob([...parts, ...dir, bytes([[4, 0x06054b50], [2, 0], [2, 0], [2, entries.length], [2, entries.length], [4, size], [4, offset], [2, 0]])], { type: XLSX });
}
function writeXlsx(sheets) {
  const x = v => esc(String(v).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, ""));
  const head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  const main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main", rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const type = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
  const names = Object.keys(sheets);
  const sheet = rows => `${head}<worksheet xmlns="${main}"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" state="frozen"/></sheetView></sheetViews><cols>${rows[0].map((h, i) => `<col min="${i + 1}" max="${i + 1}" width="${h.endsWith("名") ? 22 : 14}" style="1" customWidth="1"/>`).join("")}</cols><sheetData>${rows.map((r, i) => `<row r="${i + 1}">${r.map((v, j) => `<c r="${String.fromCharCode(65 + j)}${i + 1}" t="inlineStr" s="${i ? 1 : 2}"><is><t xml:space="preserve">${x(v)}</t></is></c>`).join("")}</row>`).join("")}</sheetData></worksheet>`;
  return zip([
    ["[Content_Types].xml", `${head}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${type}sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="${type}styles+xml"/>${names.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="${type}worksheet+xml"/>`).join("")}</Types>`],
    ["_rels/.rels", `${head}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
    ["xl/workbook.xml", `${head}<workbook xmlns="${main}" xmlns:r="${rel}"><sheets>${names.map((n, i) => `<sheet name="${x(n)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join("")}</sheets></workbook>`],
    ["xl/_rels/workbook.xml.rels", `${head}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${names.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${rel}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join("")}<Relationship Id="rId${names.length + 1}" Type="${rel}/styles" Target="styles.xml"/></Relationships>`],
    ["xl/styles.xml", `${head}<styleSheet xmlns="${main}"><fonts count="2"><font><sz val="11"/><name val="Yu Gothic"/></font><font><b/><sz val="11"/><name val="Yu Gothic"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="3"><xf xfId="0"/><xf numFmtId="49" xfId="0" applyNumberFormat="1"/><xf numFmtId="49" fontId="1" xfId="0" applyNumberFormat="1" applyFont="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`],
    ...names.map((n, i) => [`xl/worksheets/sheet${i + 1}.xml`, sheet(sheets[n])])
  ]);
}

/* ---------- 科目マスタ ---------- */
const sortAccounts = list => {
  list.sort((a, b) => CATS.indexOf(a.cat) - CATS.indexOf(b.cat) || a.gcode.localeCompare(b.gcode) || a.order - b.order || a.code.localeCompare(b.code));
  list.forEach(a => a.subs.sort((x, y) => x.order - y.order || x.code.localeCompare(y.code)));
};
function masterSheets(accounts) {
  const flag = h => h ? "1" : "";
  return {
    科目: [HEAD.科目, ...accounts.map(a => [a.code, a.name, String(CATS.indexOf(a.cat) + 1), a.cat, a.gcode, a.group, String(a.order), flag(a.hidden)])],
    補助科目: [HEAD.補助科目, ...accounts.flatMap(a => a.subs.map(s => [a.code, s.code, s.name, String(s.order), flag(s.hidden)]))]
  };
}
function groupsOf(cat, accounts) {
  const n = String(CATS.indexOf(cat) + 1), m = new Map(DEFAULT_GROUPS.filter(g => g[0][0] === n));
  accounts.filter(a => a.cat === cat).forEach(a => m.set(a.gcode, a.group));
  return [...m].sort();
}
function nextCode(d, gcode) {
  const base = Number(gcode) * 100;
  let code = Math.max(d.lastCode[gcode] ?? base, base) + 10;
  while (d.accounts.some(a => Number(a.code) === code)) code += 10;
  if (code >= base + 100) throw new Error("この中分類の科目コードを使い切りました");
  d.lastCode[gcode] = code;
  return String(code);
}
function nextSub(d, a) {
  const n = Math.max(d.lastSub[a.code] ?? 0, ...a.subs.map(s => Number(s.code) || 0)) + 1;
  if (n > 99) throw new Error("補助科目は99個までです");
  d.lastSub[a.code] = n;
  return pad(n);
}
function parseMaster(book, d) {
  const accounts = [], errors = [], names = new Map();
  let filled = false;
  const table = sheet => {
    const rows = book[sheet];
    if (!rows) { errors.push(`「${sheet}」シートがありません`); return []; }
    const head = rows[0] ?? [], missing = HEAD[sheet].filter(h => !head.includes(h));
    if (missing.length) { errors.push(`「${sheet}」シートの1行目に ${missing.join("・")} がありません`); return []; }
    return rows.map((r, i) => ({ line: i + 1, get: h => (r[head.indexOf(h)] ?? "").normalize("NFC").trim(), empty: !r.some(x => x) })).slice(1).filter(r => !r.empty);
  };
  const half = v => v.normalize("NFKC");
  const bad = (sheet, r, message) => errors.push(`${sheet} ${r.line}行目: ${message}`);
  const order = (sheet, r, i) => {
    const v = half(r.get("表示順"));
    if (!v) { filled = true; return (i + 1) * 10; }
    if (!Number.isFinite(Number(v))) bad(sheet, r, "表示順は数字にしてください");
    return Number(v) || 0;
  };
  const hidden = (sheet, r) => {
    const v = half(r.get("非表示"));
    if (v && v !== "0" && v !== "1") bad(sheet, r, "非表示は「1」か空欄にしてください");
    return v === "1";
  };
  const later = [];
  table("科目").forEach((r, i) => {
    const code = half(r.get("科目コード")), name = r.get("科目名"), ccode = half(r.get("大分類コード")), cname = r.get("大分類名"), gcode = half(r.get("中分類コード")), group = r.get("中分類名");
    const cat = cname || CATS[Number(ccode) - 1];
    if (!name) return bad("科目", r, "科目名がありません");
    if (!CATS.includes(cat) || (ccode && CATS[Number(ccode) - 1] !== cat)) return bad("科目", r, "大分類のコードと名称が正しくありません");
    if (!/^\d\d$/.test(gcode) || gcode[0] !== String(CATS.indexOf(cat) + 1) || !group) return bad("科目", r, "中分類コード(2桁、先頭は大分類コード)と中分類名を確認してください");
    if (names.has(gcode) && names.get(gcode) !== group) return bad("科目", r, `中分類コード ${gcode} の名称は「${names.get(gcode)}」です`);
    names.set(gcode, group);
    if (accounts.some(a => a.cat === cat && a.name === name)) return bad("科目", r, "同じ大分類に同じ科目名があります");
    const a = { code, cat, gcode, group, name, order: order("科目", r, i), hidden: hidden("科目", r), subs: [] };
    if (!ccode || !cname) filled = true;
    if (code) {
      if (!/^\d{4}$/.test(code)) return bad("科目", r, "科目コードは4桁の数字にしてください");
      if (accounts.some(x => x.code === code)) return bad("科目", r, `科目コード ${code} が重複しています`);
      if (!code.startsWith(gcode) && !d.entries.some(e => e.lines.some(l => l.code === code))) return bad("科目", r, `科目コードの先頭2桁は中分類コード ${gcode} にしてください`);
    } else later.push(a);
    accounts.push(a);
  });
  if (!errors.length) {
    const work = { ...d, accounts };
    for (const a of later) { try { a.code = nextCode(work, a.gcode); filled = true; } catch (e) { errors.push(`${a.name}: ${e.message}`); } }
  }
  table("補助科目").forEach((r, i) => {
    const code = half(r.get("科目コード")), name = r.get("補助科目名"), a = code && accounts.find(x => x.code === code);
    let sub = half(r.get("補助コード"));
    if (!a) return bad("補助科目", r, "科目コードが科目シートにありません");
    if (!name) return bad("補助科目", r, "補助科目名がありません");
    if (a.subs.some(s => s.name === name)) return bad("補助科目", r, "同じ科目に同じ補助科目名があります");
    if (sub) {
      if (!/^\d{1,2}$/.test(sub) || Number(sub) < 1) return bad("補助科目", r, "補助コードは01〜99にしてください");
      sub = pad(Number(sub));
      if (a.subs.some(s => s.code === sub)) return bad("補助科目", r, `補助コード ${sub} が重複しています`);
    }
    a.subs.push({ code: sub, name, order: order("補助科目", r, i), hidden: hidden("補助科目", r) });
  });
  if (!errors.length) {
    for (const a of accounts) for (const s of a.subs) if (!s.code) { s.code = nextSub(d, a); filled = true; }
    // 仕訳で使ったコードが消えていないか確認する
    const lost = new Set();
    for (const e of d.entries) for (const l of e.lines) {
      const a = accounts.find(x => x.code === l.code);
      if (!a || (l.sub && !a.subs.some(s => s.code === l.sub))) lost.add(l.sub ? `${l.code}-${l.sub}` : l.code);
    }
    if (lost.size) errors.push("仕訳で使っているコードがありません: " + [...lost].join(", "));
  }
  sortAccounts(accounts);
  return { accounts, errors, filled };
}

/* ---------- CSV ---------- */
const csv = rows => "\uFEFF" + rows.map(r => r.map(v => /[",\r\n]/.test(v) ? `"${String(v).replace(/"/g, '""')}"` : v).join(",")).join("\r\n") + "\r\n";
const acc = code => data.accounts.find(a => a.code === code);
const subName = (code, sub) => acc(code)?.subs.find(s => s.code === sub)?.name ?? "";
const slash = d => d.replaceAll("-", "/");
// 消込は行ごとに「消込日(yyyymmdd)」と「消込金額」の組を並べて出力する。空きは 99999999 と 0
const SLOTS = 12;
function settleColumns(no, i) {
  const byDate = new Map();
  for (const s of settlements()) for (const x of s.items) if (x.no === no && x.i === i) {
    const day = s.date.replaceAll("-", "");
    byDate.set(day, (byDate.get(day) ?? 0) + x.amt);
  }
  const list = [...byDate].sort();
  // 12回を超えて分割した分は、最後の枠にまとめて最新の日付にする
  if (list.length > SLOTS) { const tail = list.splice(SLOTS - 1); list.push([tail.at(-1)[0], tail.reduce((t, x) => t + x[1], 0)]); }
  return [...Array.from({ length: SLOTS }, (_, k) => list[k]?.[0] ?? "99999999"), ...Array.from({ length: SLOTS }, (_, k) => list[k]?.[1] ?? 0)];
}
function journalRows() {
  const nums = Array.from({ length: SLOTS }, (_, k) => k + 1);
  const rows = [["日付", "仕訳番号", "借貸", "科目コード", "科目名", "補助コード", "補助科目名", "金額", "貸借差額", "メモ", ...nums.map(n => "消込日" + n), ...nums.map(n => "消込額" + n)]];
  for (const e of [...data.entries].sort((a, b) => a.date.localeCompare(b.date) || a.no - b.no))
    for (const [i, l] of e.lines.entries())
      rows.push([slash(e.date), String(e.no).padStart(6, "0"), l.side === "D" ? "借方" : "貸方", l.code, acc(l.code)?.name ?? "", l.sub, subName(l.code, l.sub), l.amt, l.side === "D" ? l.amt : -l.amt, e.memo, ...settleColumns(e.no, i)]);
  return rows;
}
async function exportCsv() {
  if (!await put("journal.csv", "text/csv", csv(journalRows()))) throw new Error("journal.csv が更新できません");
}

/* ---------- 科目の操作 ---------- */
function addAccount(d, cat, gcode, name) {
  name = name.trim();
  if (!name) throw new Error("科目名を入力してください");
  if (d.accounts.some(a => a.cat === cat && a.name === name)) throw new Error("同じ大分類に同じ科目名があります");
  const group = groupsOf(cat, d.accounts).find(g => g[0] === gcode)[1];
  const order = Math.max(0, ...d.accounts.filter(a => a.gcode === gcode).map(a => a.order)) + 10;
  const code = nextCode(d, gcode);
  d.accounts.push({ code, cat, gcode, group, name, order, hidden: false, subs: [] });
  return code;
}
const used = (code, sub) => data.entries.some(e => e.lines.some(l => l.code === code && (sub === undefined || l.sub === sub)));

/* ---------- 画面の共通部品 ---------- */
// 行の中分類の絞り込み。未操作の行は、選択済みの科目の中分類を表示する
const lineGroup = l => l.group ?? acc(l.code)?.gcode ?? "";
const groupFilterOptions = selected => {
  const groups = new Map(data.accounts.filter(a => !a.hidden || lineGroup({ code: a.code }) === selected).map(a => [a.gcode, a.group]));
  return `<option value="">すべて</option>` + [...groups].map(([code, name]) => `<option value="${code}" ${code === selected ? "selected" : ""}>${esc(name)}</option>`).join("");
};
function accountOptions(selected, only = "") {
  return `<option value="">科目を選ぶ</option>` + CATS.map(cat => {
    const list = data.accounts.filter(a => a.cat === cat && (!only || a.gcode === only) && (!a.hidden || a.code === selected));
    return list.length ? `<optgroup label="${cat}">${list.map(a => `<option value="${a.code}" ${a.code === selected ? "selected" : ""}>${esc(a.name)}</option>`).join("")}</optgroup>` : "";
  }).join("");
}
function subOptions(code, selected) {
  const subs = (acc(code)?.subs ?? []).filter(s => !s.hidden || s.code === selected);
  return `<option value="">補助なし</option>` + subs.map(s => `<option value="${s.code}" ${s.code === selected ? "selected" : ""}>${esc(s.name)}</option>`).join("");
}
function render() {
  const tabs = [["entry", "仕訳入力"], ["list", "一覧"], ["settle", "消込"], ["accounts", "科目"], ["opening", "期首残高"], ["settings", "設定"]];
  $("#app").innerHTML = `<nav>${tabs.map(([k, v]) => `<button data-tab="${k}" aria-current="${tab === k}">${v}</button>`).join("")}</nav><main></main>`;
  document.querySelectorAll("[data-tab]").forEach(b => b.onclick = () => { tab = b.dataset.tab; say(""); render(); });
  if (masterErrors.length) $("nav").insertAdjacentHTML("afterend", `<div class="card"><b>科目マスタ.xlsx を直してください(直るまで保存できません)</b><pre style="white-space:pre-wrap">${esc(masterErrors.join("\n"))}</pre></div>`);
  ({ entry: viewEntry, list: viewList, settle: viewSettle, accounts: viewAccounts, opening: viewOpening, settings: viewSettings })[tab]();
}

/* ---------- 仕訳入力 ---------- */
const blankLine = () => ({ code: "", sub: "", amt: "", typed: false });
const blankForm = date => ({ no: null, date: date || (today() < START ? START : today()), day: today(), memo: "", D: [blankLine()], C: [blankLine()] });
let form;
const total = side => form[side].reduce((s, l) => s + (num(l.amt) || 0), 0);
const keepDraft = () => store("draft", JSON.stringify(form));
function autofill() {
  for (const [side, other] of [["D", "C"], ["C", "D"]]) {
    const l = form[side][0];
    if (form[side].length === 1 && !l.typed && form[other].some(x => x.typed)) l.amt = total(other) || "";
  }
}
function viewEntry() {
  if (!form) { try { form = JSON.parse(load("draft")); } catch {} if (!form?.D) form = blankForm(); }
  // 入力途中の内容がなく日付が変わっていれば、今日の日付に戻す
  const empty = !form.no && !form.memo && [...form.D, ...form.C].every(l => !l.code && !l.amt);
  if (empty && form.day !== today()) form = blankForm();
  const main = $("main");
  if (!data.accounts.length) { main.innerHTML = `<p>先に「科目」タブで勘定科目を登録してください。</p>`; return; }
  const side = (key, label) => `<div class="card"><b>${label}</b>${form[key].map((l, i) => `
    <div class="line" data-side="${key}" data-i="${i}">
      <select data-f="group" aria-label="${label}の中分類">${groupFilterOptions(lineGroup(l))}</select>
      <select data-f="code" aria-label="${label}の科目">${accountOptions(l.code, lineGroup(l))}</select>
      <select data-f="sub" aria-label="補助科目">${subOptions(l.code, l.sub)}</select>
      <input data-f="amt" class="amt" inputmode="numeric" placeholder="金額" value="${esc(fmtAmt(l.amt))}">
      <button data-del ${form[key].length === 1 ? "disabled" : ""} aria-label="行を削除">×</button>
    </div>`).join("")}<button data-add="${key}">+ 行を追加</button></div>`;
  main.innerHTML = `<h2>${form.no ? "仕訳の修正 No." + form.no : "仕訳入力"}</h2>
    ${form.no ? "" : presetPicker()}
    <label>日付<input type="date" id="date" min="${START}" value="${esc(form.date)}"></label>
    <label>メモ<input id="memo" value="${esc(form.memo)}"></label>
    ${side("D", "借方")}${side("C", "貸方")}<p id="diff"></p>
    <button class="primary" id="save">${form.no ? "更新" : "登録"}</button>
    <button id="clear">${form.no ? "修正をやめる" : "入力をクリア"}</button>
    <button id="preset-save">この内容を定型仕訳に登録</button>`;
  const diff = () => { $("#diff").textContent = `借方 ${yen(total("D"))} / 貸方 ${yen(total("C"))} / 差額 ${yen(total("D") - total("C"))}`; };
  diff();
  $("#date").oninput = e => { form.date = e.target.value; keepDraft(); };
  $("#memo").oninput = e => { form.memo = e.target.value; keepDraft(); };
  main.querySelectorAll(".line").forEach(row => {
    const { side: s, i } = row.dataset, l = form[s][i];
    row.querySelector('[data-f="group"]').onchange = e => {
      l.group = e.target.value;
      if (l.code && l.group && acc(l.code)?.gcode !== l.group) { l.code = ""; l.sub = ""; row.querySelector('[data-f="sub"]').innerHTML = subOptions("", ""); }
      row.querySelector('[data-f="code"]').innerHTML = accountOptions(l.code, l.group); keepDraft();
    };
    row.querySelector('[data-f="code"]').onchange = e => { l.code = e.target.value; l.sub = ""; row.querySelector('[data-f="sub"]').innerHTML = subOptions(l.code, ""); keepDraft(); };
    row.querySelector('[data-f="sub"]').onchange = e => { l.sub = e.target.value; keepDraft(); };
    row.querySelector('[data-f="amt"]').oninput = e => {
      l.amt = e.target.value; l.typed = e.target.value !== ""; autofill();
      main.querySelectorAll(".line").forEach(r => { const inp = r.querySelector('[data-f="amt"]'); if (inp !== e.target) inp.value = fmtAmt(form[r.dataset.side][r.dataset.i].amt); });
      diff(); keepDraft();
    };
    row.querySelector("[data-del]").onclick = () => { form[s].splice(i, 1); autofill(); keepDraft(); render(); };
  });
  main.querySelectorAll("[data-add]").forEach(b => b.onclick = () => {
    const s = b.dataset.add;
    // 自動入力した金額は、行を分けるときに消す
    form[s].forEach(l => { if (!l.typed) l.amt = ""; });
    form[s].push(blankLine()); keepDraft(); render();
  });
  $("#clear").onclick = () => { const back = form.no; form = blankForm(); keepDraft(); if (back) tab = "list"; say(""); render(); };
  $("#save").onclick = saveEntry;
  $("#preset-save").onclick = savePreset;
  if ($("#preset")) {
    $("#preset").onchange = e => applyPreset(e.target.value);
    $("#preset-del").onclick = () => removePreset($("#preset").value);
  }
}

/* ---------- 定型仕訳(data.recurring に保存し、選んで入力欄に呼び出す) ---------- */
const presets = () => data.recurring ?? [];
const presetPicker = () => !presets().length ? "" : `<div class="row"><select id="preset" class="grow" aria-label="定型仕訳">
  <option value="">定型仕訳から入力</option>${presets().map(p => `<option value="${esc(p.name)}" ${p.name === form.preset ? "selected" : ""}>${esc(p.name)}</option>`).join("")}
  </select><button id="preset-del">この定型を削除</button></div>`;
function applyPreset(name) {
  const p = presets().find(x => x.name === name);
  if (!p) return;
  form = { ...blankForm(form.date), memo: p.memo, preset: p.name };
  let missing = false;
  for (const side of ["D", "C"]) {
    const lines = p.lines.filter(l => l.side === side).map(l => {
      const ok = !l.code || acc(l.code);
      if (!ok) missing = true;
      return { code: ok ? l.code : "", sub: ok && acc(l.code)?.subs.some(s => s.code === l.sub) ? l.sub : "", amt: l.amt || "", typed: !!l.amt };
    });
    if (lines.length) form[side] = lines;
  }
  autofill(); keepDraft();
  say(missing ? "定型仕訳の科目の一部が見つかりません。科目を選び直してください" : ""); render();
}
async function savePreset() {
  const name = prompt("定型仕訳の名前", form.preset || form.memo)?.trim();
  if (!name) return;
  if (presets().some(p => p.name === name) && !confirm(`定型仕訳「${name}」を上書きします`)) return;
  // 自動で入った金額は保存しない
  const lines = ["D", "C"].flatMap(side => form[side].map(l => ({ side, code: l.code, sub: l.sub, amt: l.typed ? num(l.amt) || "" : "" })));
  if (!lines.some(l => l.code)) return say("科目を選んでから登録してください");
  const item = { name, memo: form.memo, lines };
  const ok = await commit(d => {
    d.recurring ??= [];
    const i = d.recurring.findIndex(p => p.name === name);
    if (i >= 0) d.recurring[i] = item; else d.recurring.push(item);
  });
  if (ok) { form.preset = name; keepDraft(); render(); }
}
async function removePreset(name) {
  if (!name) return say("削除する定型仕訳を選んでください");
  if (!confirm(`定型仕訳「${name}」を削除します(登録済みの仕訳は残ります)`)) return;
  const ok = await commit(d => { d.recurring = d.recurring.filter(p => p.name !== name); });
  if (ok) { delete form.preset; keepDraft(); render(); }
}
async function saveEntry() {
  const lines = [];
  if (!form.date || form.date < START) return say("日付は " + slash(START) + " 以降にしてください");
  for (const side of ["D", "C"]) for (const l of form[side]) {
    const amt = num(l.amt);
    if (!l.code) return say("科目を選んでください");
    if (!(amt > 0)) return say("金額は1円以上の整数で入力してください");
    lines.push({ side, code: l.code, sub: l.sub, amt });
  }
  if (total("D") !== total("C")) return say("借方と貸方の合計が一致していません");
  const { no, date, memo } = form;
  const ok = await commit(d => {
    if (no) {
      const e = d.entries.find(x => x.no === no);
      if (!e) throw new Error("この仕訳は削除されています");
      if ((d.settlements ?? []).some(s => s.items.some(x => x.no === no))) throw new Error("消込がある仕訳は変更できません");
      Object.assign(e, { date, memo, lines });
    } else d.entries.push({ no: d.nextNo++, date, memo, lines });
  });
  if (ok) { form = blankForm(date); keepDraft(); if (no) tab = "list"; render(); }
}

/* ---------- 一覧 ---------- */
const filter = { from: "", to: "", code: "", sub: "", text: "" };
function setMonth(y, m) {
  const first = new Date(y, m, 1), last = new Date(y, m + 1, 0);
  filter.from = `${first.getFullYear()}-${pad(first.getMonth() + 1)}-01`;
  filter.to = `${last.getFullYear()}-${pad(last.getMonth() + 1)}-${pad(last.getDate())}`;
}
function viewList() {
  if (!filter.from) { const d = new Date((today() < START ? START : today()) + "T00:00"); setMonth(d.getFullYear(), d.getMonth()); }
  $("main").innerHTML = `<h2>仕訳一覧</h2>
    <div class="row"><button id="prev">前の月</button><input type="date" id="from" value="${filter.from}">〜<input type="date" id="to" value="${filter.to}"><button id="next">次の月</button></div>
    <div class="row"><select id="fcode" class="grow">${accountOptions(filter.code)}</select><select id="fsub" class="grow">${subOptions(filter.code, filter.sub)}</select><input id="ftext" class="grow" placeholder="メモで検索" value="${esc(filter.text)}"></div>
    <div id="rows"></div>`;
  const draw = () => {
    const hit = data.entries.filter(e => e.date >= filter.from && e.date <= filter.to && e.memo.includes(filter.text) &&
      (!filter.code || e.lines.some(l => l.code === filter.code && (!filter.sub || l.sub === filter.sub))))
      .sort((a, b) => b.date.localeCompare(a.date) || b.no - a.no);
    $("#rows").innerHTML = hit.map(e => `<div class="card" data-no="${e.no}"><div><b>${slash(e.date)}</b> ${e.opening ? "期首残高" : esc(e.memo)}</div>
      ${e.lines.map(l => `<div class="row"><span>${l.side === "D" ? "借" : "貸"}</span><span class="grow">${esc(acc(l.code)?.name)} ${esc(subName(l.code, l.sub))}</span><span class="amt">${yen(l.amt)}</span></div>`).join("")}
      <div class="row"><button data-edit>修正</button><button data-remove>削除</button><span class="muted">No.${e.no}</span></div></div>`).join("") || "<p>該当する仕訳はありません</p>";
    document.querySelectorAll("[data-no]").forEach(card => {
      const e = data.entries.find(x => x.no === Number(card.dataset.no));
      const locked = () => isSettled(e.no) && (say("消込がある仕訳は変更できません。先に「消込」タブで解除してください"), true);
      card.querySelector("[data-edit]").onclick = () => {
        if (!e.opening && locked()) return;
        if (e.opening) { tab = "opening"; return render(); }
        const make = side => e.lines.filter(l => l.side === side).map(l => ({ code: l.code, sub: l.sub, amt: l.amt, typed: true }));
        form = { no: e.no, date: e.date, memo: e.memo, D: make("D"), C: make("C") };
        keepDraft(); tab = "entry"; say(""); render();
      };
      card.querySelector("[data-remove]").onclick = async () => {
        if (locked()) return;
        if (!confirm(`${slash(e.date)} の仕訳(No.${e.no})を削除します。元に戻せません。`)) return;
        if (await commit(d => { d.entries = d.entries.filter(x => x.no !== e.no); })) {
          if (form?.no === e.no) { form = blankForm(); keepDraft(); }
          render();
        }
      };
    });
  };
  draw();
  const move = step => { const d = new Date((filter.from || START) + "T00:00"); setMonth(d.getFullYear(), d.getMonth() + step); render(); };
  $("#prev").onclick = () => move(-1); $("#next").onclick = () => move(1);
  $("#from").onchange = e => { filter.from = e.target.value; draw(); };
  $("#to").onchange = e => { filter.to = e.target.value; draw(); };
  $("#fcode").onchange = e => { filter.code = e.target.value; filter.sub = ""; render(); };
  $("#fsub").onchange = e => { filter.sub = e.target.value; draw(); };
  $("#ftext").oninput = e => { filter.text = e.target.value; draw(); };
}

/* ---------- 消込 ---------- */
// 仕訳の行は「仕訳番号」と「行の位置」で指す。消込がある仕訳は修正・削除できないので、位置はずれない
const settlements = () => data.settlements ?? [];
const isSettled = no => settlements().some(s => s.items.some(x => x.no === no));
const settledAmt = (no, i) => settlements().flatMap(s => s.items).reduce((t, x) => t + (x.no === no && x.i === i ? x.amt : 0), 0);
const openLines = (d, code, sub) => d.entries.flatMap(e => e.lines.map((l, i) => ({ e, l, i })))
  .filter(x => x.l.code === code && x.l.sub === sub)
  .map(x => ({ ...x, rest: x.l.amt - (d.settlements ?? []).flatMap(s => s.items).reduce((t, y) => t + (y.no === x.e.no && y.i === x.i ? y.amt : 0), 0) }))
  .filter(x => x.rest > 0)
  .sort((a, b) => a.e.date.localeCompare(b.e.date) || a.e.no - b.e.no);
const pick = { code: "", sub: "" };
function viewSettle() {
  const usable = data.accounts.filter(a => ["資産", "負債", "純資産"].includes(a.cat));
  // 未消込の明細がある科目・補助科目だけを選べるようにする
  const targets = usable.flatMap(a => [...a.subs.map(s => [a, s.code, a.name + " / " + s.name]), [a, "", a.name + (a.subs.length ? " / 補助なし" : "")]])
    .filter(([a, sub]) => openLines(data, a.code, sub).length || settlements().some(s => s.code === a.code && s.sub === sub));
  const key = pick.code + "|" + pick.sub;
  if (!targets.some(([a, sub]) => a.code + "|" + sub === key)) { pick.code = ""; pick.sub = ""; }
  const list = pick.code ? openLines(data, pick.code, pick.sub) : [];
  const side = (s, label) => `<div class="card"><b>${label}</b>${list.map((x, k) => x.l.side !== s ? "" : `<div class="pick" data-k="${k}">
      <label class="chk"><input type="checkbox" aria-label="全額"><span>${slash(x.e.date)} ${esc(x.e.memo)}<br><span class="muted">${esc(counterName(x.e, x.l))}　未消込 ${yen(x.rest)}${x.rest < x.l.amt ? `(元の金額 ${yen(x.l.amt)})` : ""}</span></span></label>
      <input class="amt" inputmode="numeric" placeholder="消込金額" aria-label="消込金額"></div>`).join("") || "<p class=muted>未消込の明細はありません</p>"}</div>`;
  const done = settlements().filter(s => s.code === pick.code && s.sub === pick.sub).sort((a, b) => b.date.localeCompare(a.date) || b.id - a.id);
  $("main").innerHTML = `<h2>消込</h2>
    <p class="muted">全額はチェック、一部は消込金額を入力します。借方と貸方の消込金額が同じになると消し込めます。</p>
    <label>科目<select id="target"><option value="">科目を選ぶ</option>${targets.map(([a, sub, label]) => `<option value="${a.code}|${sub}" ${a.code === pick.code && sub === pick.sub ? "selected" : ""}>${esc(label)}</option>`).join("")}</select></label>
    ${pick.code ? `${side("D", "借方")}${side("C", "貸方")}<p id="sum"></p><button class="primary" id="settle" disabled>消込</button>
    <h3>消込の履歴</h3>${done.map(s => `<div class="card row" data-sid="${s.id}"><span class="grow">${slash(s.date)}　${yen(s.total)}(${s.items.length}件)</span><button data-undo>解除</button></div>`).join("") || "<p class=muted>まだありません</p>"}` : ""}`;
  $("#target").onchange = e => { [pick.code, pick.sub] = e.target.value ? e.target.value.split("|") : ["", ""]; say(""); render(); };
  if (!pick.code) return;
  const rows = [...document.querySelectorAll(".pick")].map(r => ({ x: list[r.dataset.k], box: r.querySelector("[type=checkbox]"), input: r.querySelector(".amt") }));
  const read = () => rows.map(r => ({ ...r.x, amt: num(r.input.value) }));
  const total = s => read().filter(x => x.l.side === s).reduce((t, x) => t + (x.amt || 0), 0);
  const bad = () => read().some(x => Number.isNaN(x.amt) || x.amt < 0 || x.amt > x.rest);
  const sum = () => {
    const d = total("D"), c = total("C");
    $("#sum").textContent = bad() ? "消込金額は、未消込の金額以下の整数で入力してください" : `借方 ${yen(d)} / 貸方 ${yen(c)} / 差額 ${yen(d - c)}`;
    $("#settle").disabled = bad() || !d || d !== c;
  };
  rows.forEach(r => {
    r.box.onchange = () => { r.input.value = r.box.checked ? fmtAmt(r.x.rest) : ""; sum(); };
    r.input.oninput = () => { r.box.checked = num(r.input.value) === r.x.rest; sum(); };
  });
  sum();
  $("#settle").onclick = async () => {
    const items = read().filter(x => x.amt > 0);
    const { code, sub } = pick;
    const ok = await commit(d => {
      d.settlements ??= [];
      // 読み込み直した内容でも金額が足りることを確かめる
      const now = openLines(d, code, sub);
      if (items.some(x => !now.some(y => y.e.no === x.e.no && y.i === x.i && y.rest >= x.amt))) throw new Error("明細の内容が変わっています。読み込み直してください");
      d.nextSettle ??= 1;
      d.settlements.push({ id: d.nextSettle++, code, sub, date: items.map(x => x.e.date).sort().at(-1), total: total("D"), items: items.map(x => ({ no: x.e.no, i: x.i, amt: x.amt })) });
    });
    if (ok) render();
  };
  document.querySelectorAll("[data-undo]").forEach(b => b.onclick = async () => {
    const id = Number(b.closest("[data-sid]").dataset.sid);
    if (!confirm("この消込を解除します")) return;
    if (await commit(d => { d.settlements = d.settlements.filter(s => s.id !== id); })) render();
  });
}
// 相手側の科目名(2行以上なら諸口)
function counterName(e, line) {
  const other = e.lines.filter(l => l.side !== line.side);
  return other.length > 1 ? "諸口" : [acc(other[0]?.code)?.name, subName(other[0]?.code, other[0]?.sub)].filter(Boolean).join(" / ");
}

/* ---------- 科目管理 ---------- */
let newCat = "資産";
function viewAccounts() {
  const groups = groupsOf(newCat, data.accounts);
  $("main").innerHTML = `<h2>科目</h2><p class="muted">OneDriveの「科目マスタ.xlsx」を直接編集することもできます。編集後は保存して閉じ、「設定」で読み込み直してください。</p><div class="card">
    <label>大分類<select id="cat">${CATS.map(c => `<option ${c === newCat ? "selected" : ""}>${c}</option>`).join("")}</select></label>
    <label>中分類<select id="group">${groups.map(([c, n]) => `<option value="${c}">${esc(n)}</option>`).join("")}</select></label>
    <label>科目名<input id="name"></label><button class="primary" id="add">科目を追加</button></div>
    ${data.accounts.map(a => `<div class="card" data-code="${a.code}">
      <div class="row"><span class="grow"><b>${esc(a.name)}</b>${a.hidden ? "(非表示)" : ""} <span class="muted">${a.code} ${esc(a.group)}</span></span>
      <button data-up>▲</button><button data-rename>名前</button><button data-hide>${a.hidden ? "表示" : "非表示"}</button><button data-remove ${used(a.code) ? "disabled" : ""}>削除</button></div>
      ${a.subs.map(s => `<div class="row" data-sub="${s.code}"><span class="grow">└ ${esc(s.name)}${s.hidden ? "(非表示)" : ""} <span class="muted">${a.code}-${s.code}</span></span>
        <button data-srename>名前</button><button data-shide>${s.hidden ? "表示" : "非表示"}</button><button data-sremove ${used(a.code, s.code) ? "disabled" : ""}>削除</button></div>`).join("")}
      <button data-sadd>+ 補助科目</button></div>`).join("")}`;
  const run = async change => { if (await commit(change)) render(); };
  $("#cat").onchange = e => { newCat = e.target.value; render(); };
  $("#add").onclick = () => { const name = $("#name").value, group = $("#group").value; run(d => addAccount(d, newCat, group, name)); };
  document.querySelectorAll("[data-code]").forEach(card => {
    const code = card.dataset.code, a = acc(code), find = d => d.accounts.find(x => x.code === code);
    const q = s => card.querySelector(s);
    const rename = (list, item, apply) => {
      const name = prompt("新しい名前", item.name)?.trim();
      if (!name || name === item.name) return;
      if (list.some(x => x.name === name)) return say("同じ名前があります");
      run(d => apply(d, name));
    };
    q("[data-rename]").onclick = () => rename(data.accounts.filter(x => x.cat === a.cat), a, (d, n) => { find(d).name = n; });
    q("[data-hide]").onclick = () => run(d => { find(d).hidden = !a.hidden; });
    q("[data-remove]").onclick = () => confirm(`科目「${a.name}」を削除します`) && run(d => { d.accounts = d.accounts.filter(x => x.code !== code); });
    q("[data-up]").onclick = () => run(d => {
      const list = d.accounts.filter(x => x.gcode === a.gcode), i = list.findIndex(x => x.code === code);
      if (i < 1) return;
      [list[i - 1], list[i]] = [list[i], list[i - 1]];
      list.forEach((x, n) => { x.order = (n + 1) * 10; });
    });
    q("[data-sadd]").onclick = () => {
      const name = prompt(`「${a.name}」の補助科目名`)?.trim();
      if (!name) return;
      if (a.subs.some(s => s.name === name)) return say("同じ名前があります");
      run(d => { const x = find(d); x.subs.push({ code: nextSub(d, x), name, order: Math.max(0, ...x.subs.map(s => s.order)) + 10, hidden: false }); });
    };
    card.querySelectorAll("[data-sub]").forEach(row => {
      const s = a.subs.find(x => x.code === row.dataset.sub), sfind = d => find(d).subs.find(x => x.code === s.code);
      row.querySelector("[data-srename]").onclick = () => rename(a.subs, s, (d, n) => { sfind(d).name = n; });
      row.querySelector("[data-shide]").onclick = () => run(d => { sfind(d).hidden = !s.hidden; });
      row.querySelector("[data-sremove]").onclick = () => confirm(`補助科目「${s.name}」を削除します`) && run(d => { const x = find(d); x.subs = x.subs.filter(y => y.code !== s.code); });
    });
  });
}

/* ---------- 期首残高 ---------- */
const EQUITY = "可処分所得";
function viewOpening() {
  const old = data.entries.find(e => e.opening);
  const value = (a, sub) => {
    const l = old?.lines.find(x => x.code === a.code && x.sub === sub);
    return l ? ((l.side === "D") === (a.cat === "資産") ? l.amt : -l.amt) : "";
  };
  const items = data.accounts.filter(a => a.cat === "資産" || a.cat === "負債" || (a.cat === "純資産" && a.name !== EQUITY)).flatMap(a =>
    a.subs.length
      ? [...a.subs.map(s => ({ a, sub: s.code, label: a.name + " / " + s.name })), ...(value(a, "") !== "" ? [{ a, sub: "", label: a.name + " / 補助なし" }] : [])]
      : [{ a, sub: "", label: a.name }]);
  $("main").innerHTML = `<h2>期首残高(${slash(START)})</h2>
    ${items.length ? "" : "<p>先に資産・負債の科目を登録してください。</p>"}
    <p class="muted">${EQUITY}は入力不要です。差額が自動で入ります。</p>
    ${items.map(({ a, sub, label }, i) => `<label>${a.cat}:${esc(label)}<input class="amt" inputmode="numeric" data-i="${i}" value="${fmtAmt(value(a, sub))}"></label>`).join("")}
    <p id="sum"></p><button class="primary" id="save">期首残高を保存</button>`;
  const read = () => items.map((it, i) => ({ ...it, v: num($(`[data-i="${i}"]`).value) }));
  const sum = () => {
    const r = read(), t = cat => r.filter(x => x.a.cat === cat).reduce((s, x) => s + (x.v || 0), 0);
    $("#sum").textContent = `資産 ${yen(t("資産"))} / 負債 ${yen(t("負債"))} / 純資産(${EQUITY}以外) ${yen(t("純資産"))} / ${EQUITY} ${yen(t("資産") - t("負債") - t("純資産"))}`;
  };
  sum();
  document.querySelectorAll("[data-i]").forEach(i => i.oninput = sum);
  $("#save").onclick = async () => {
    const r = read();
    if (r.some(x => Number.isNaN(x.v))) return say("金額は整数で入力してください");
    const lines = r.filter(x => x.v).map(x => ({ side: (x.a.cat === "資産") === (x.v > 0) ? "D" : "C", code: x.a.code, sub: x.sub, amt: Math.abs(x.v) }));
    const diff = lines.reduce((s, l) => s + (l.side === "D" ? l.amt : -l.amt), 0);
    const ok = await commit(d => {
      if (diff) {
        const code = d.accounts.find(a => a.cat === "純資産" && a.name === EQUITY)?.code ?? addAccount(d, "純資産", "31", EQUITY);
        lines.push({ side: diff > 0 ? "C" : "D", code, sub: "", amt: Math.abs(diff) });
      }
      const i = d.entries.findIndex(e => e.opening);
      if (i >= 0 && (d.settlements ?? []).some(s => s.items.some(x => x.no === d.entries[i].no))) throw new Error("期首残高に消込があります。先に「消込」タブで解除してください");
      const entry = { no: i >= 0 ? d.entries[i].no : d.nextNo++, date: START, memo: "期首残高", opening: true, lines };
      if (i >= 0) d.entries.splice(i, 1);
      if (lines.length) d.entries.push(entry);
    });
    if (ok) render();
  };
}

/* ---------- 設定 ---------- */
function viewSettings() {
  $("main").innerHTML = `<h2>設定</h2>
    <p><button id="reload">OneDriveから読み込み直す</button></p>
    <p><button id="export">CSVを再出力</button></p>
    <p><button id="logout">サインアウト</button></p>`;
  $("#reload").onclick = () => pull().then(() => { say("読み込みました"); render(); }).catch(e => say(e.message));
  $("#export").onclick = () => exportCsv().then(() => say("出力しました")).catch(e => say(e.message));
  $("#logout").onclick = () => client.logoutRedirect();
}

/* ---------- 起動 ---------- */
function viewSignIn() {
  $("#app").innerHTML = `<h1>家計簿</h1><label>クライアントID<input id="cid" value="${esc(load("clientId"))}"></label><button class="primary" id="login">サインイン</button>`;
  $("#login").onclick = async () => {
    const id = $("#cid").value.trim();
    if (!id) return say("クライアントIDを入力してください");
    store("clientId", id);
    try { client = await signInClient(); await client.loginRedirect({ scopes: SCOPES }); }
    catch (e) { say("サインインできません: " + e.message); }
  };
}
(async () => {
  try {
    if (load("clientId")) {
      client = await signInClient();
      if (client.getActiveAccount()) { say("読み込み中…"); await pull(); say(""); return render(); }
    }
    viewSignIn();
  } catch (e) { viewSignIn(); say("起動できません: " + e.message); }
})();
