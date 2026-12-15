// 利用日誌Excel（目印方式）の差し込みロジック。ExcelJSの最小限のAPIだけを使う（テストで差し替え可能にするため）。
export const CATS: [string, string[]][] = [
  ["来所", ["来所", "到着", "入室", "登所", "お迎え", "迎えに"]],
  ["ベッドメイク", ["ベッドメイク", "ベッドメーキング", "布団敷", "寝具準備"]],
  ["夕食準備（調理）", ["夕食準備", "夕飯準備", "夕食の準備", "夕食づくり", "調理", "下ごしらえ", "下準備"]],
  ["朝食準備", ["朝食準備", "朝食の準備", "朝食づくり"]],
  ["食器洗い", ["食器洗い", "皿洗い", "洗い物", "食器を洗", "食器片"]],
  ["夕食", ["夕食", "夕飯", "夕ご飯", "夕ごはん"]],
  ["朝食", ["朝食", "朝ご飯", "朝ごはん"]],
  ["入浴", ["入浴", "お風呂", "風呂", "シャワー", "清拭"]],
  ["洗濯", ["洗濯", "ランドリー", "洗濯物"]],
  ["口腔ケア", ["口腔", "歯磨き", "歯みがき", "うがい", "義歯"]],
  ["就寝", ["就寝", "消灯", "寝る", "床に就", "入眠", "おやすみ"]],
  ["起床", ["起床", "起きる", "目覚め", "覚醒"]],
  ["巡回", ["巡回", "巡視", "見回り", "ラウンド", "安否確認"]],
  ["シーツ外し", ["シーツ外し", "シーツを外", "シーツ剥", "シーツ交換", "シーツはがし", "シーツ畳"]],
  ["体操（ダンス）", ["体操", "ダンス", "ストレッチ", "運動"]],
  ["身支度", ["身支度", "着替え", "更衣", "整容", "洗面", "身だしなみ"]],
  ["清掃", ["清掃", "掃除", "片付け", "片づけ", "モップ", "ゴミ"]],
  ["余暇時間", ["余暇", "YouTube", "ユーチューブ", "テレビ", "TV", "休憩", "自由時間", "読書", "ゲーム", "音楽", "談笑", "レクリエーション", "レク", "番組", "動画"]],
  ["出勤or帰宅", ["出勤", "帰宅", "退勤", "降所", "退所", "お帰り"]],
];
export function detectTitles(text: string): string[] {
  let w = text; const hits: string[] = [];
  for (const [label, kws] of CATS) {
    if (kws.some((k) => w.includes(k))) {
      if (label === "出勤or帰宅") hits.push(/帰宅|退勤|降所|退所|お帰り/.test(w) ? "帰宅" : "出勤");
      else hits.push(label);
      if (label === "夕食準備（調理）") w = w.split("夕食準備").join("").split("夕飯準備").join("");
      if (label === "朝食準備") w = w.split("朝食準備").join("");
    }
  }
  return [...new Set(hits)];
}
// 1件の記録の分類（かっこ内の補足は見ない：例「巡回（就寝中）」を就寝と数えない）
function entryCat(body: string): string { const t = detectTitles(body.replace(/[（(][^）)]*[）)]/g, "")); return t[0] || ""; }
// 見出し列と同じ言葉が記録の頭にあれば外す（例：見出し「巡回」→「24時巡回(巡視)（就寝中）」は「（就寝中）」）
function stripLead(body: string, label: string): string {
  const ent = CATS.find((c) => c[0] === label || (label === "帰宅" || label === "出勤") && c[0] === "出勤or帰宅"); if (!ent) return body;
  const kws = ent[1].slice().sort((a, b) => b.length - a.length);
  for (const k of kws) {
    const m = body.match(new RegExp("^(\\d{1,2}時)?" + k.replace(/[.*+?^${}()|[\]\\]/g, "\\$&") + "(?=$|[\\s　（(：:、。])"));
    if (m) { let rest = body.slice(m[0].length); rest = rest.replace(/^(\(巡視\)|（巡視）)/, "").replace(/^[\s　：:、。]+/, ""); const pm = rest.match(/^[（(]([^（）()]*)[）)]$/); return pm ? pm[1] : rest; }
  }
  return body;
}
// 時間の行に入れる文：「5分 来所」のように分だけにし、同じ時間の記録は続けて書く
// 1ページに収まらないときは、記録を段階的に短くする（0：そのまま、1：排泄・内服・水分など別の欄にある記録を省く、2〜4：1件を短く）
const DUP_RE = /^(トイレ（[小大]）|内服（済み）|内服[：:]?\s*済み|水分摂取(（[^）]*）)?)$/;
function firstSentence(t: string): string { let d = 0; for (let i = 0; i < t.length; i++) { const ch = t[i]; if (ch === "（" || ch === "(" || ch === "「" || ch === "｢") d++; else if (ch === "）" || ch === ")" || ch === "」" || ch === "｣") d = Math.max(0, d - 1); else if (ch === "。" && d === 0) return t.slice(0, i); } return t; }
function shorten(body: string, max: number): string { let b = firstSentence(body).trim(); if (max <= 18) b = b.replace(/[（(][^（）()]{7,}[）)]/g, "").replace(/\s{2,}/g, " ").trim(); if (dispLen(b) <= max) return b; let out = "", n = 0; for (const ch of b) { const w = dispLen(ch); if (n + w > max) break; out += ch; n += w; } return out + "…"; }
export function hourCell(lines: string[], hour?: number, level = 0): { content: string; title: string } {
  const morning = hour != null && hour >= 4 && hour <= 11; const MAXL = [0, 0, 28, 18, 12][Math.min(4, level)] || 0;
  const items = lines.map((l, i) => { const m = l.match(/^(\d{1,2})[:：](\d{2})\s*([\s\S]*)$/); return m ? { i, t: parseInt(m[1], 10) * 60 + parseInt(m[2], 10), mm: parseInt(m[2], 10), body: m[3].trim() } : { i, t: null as number | null, mm: -1, body: l.trim() }; })
    .sort((a, b) => (Number(a.t == null) - Number(b.t == null)) || ((a.t ?? 0) - (b.t ?? 0)) || (a.i - b.i));
  const cats: string[] = []; for (const it of items) { const c = entryCat(it.body); if (c && !cats.includes(c)) cats.push(c); }
  const title = cats.map((c) => c === "出勤or帰宅" ? "帰宅" : (morning && c === "夕食準備（調理）") ? "朝食準備（調理）" : c).join("・");
  const single = cats.length === 1 ? cats[0] : "";
  const parts = items.filter((it) => !(level >= 1 && DUP_RE.test(it.body.replace(/\s/g, "")))).map((it) => { let body = it.body; if (single && entryCat(body) === single) body = stripLead(body, single); if (MAXL && body) body = shorten(body, MAXL); const head = it.mm < 0 ? "" : (it.mm === 0 ? "00分" : it.mm + "分"); return (head + (body ? (head ? " " : "") + body : "")).trim(); }).filter(Boolean);
  return { content: parts.join("　/　"), title };
}
// 目印 {{活動記録}}：1つの欄に、上から順に「16:05 来所 / 16:22 …」と書き、時間（時）が変わるところで改行する
const HOUR_ORDER = ["16","17","18","19","20","21","22","23","0","1","2","3","4","5","6","7","8","9"];
export function activityBlock(bucket: Record<string, string[]>, level = 0): string {
  const out: string[] = [];
  for (const h of HOUR_ORDER) {
    const arr = bucket[h] || []; if (!arr.length) continue;
    const items = arr.map((l, i) => { const m = l.match(/^(\d{1,2})[:：](\d{2})\s*([\s\S]*)$/); return m ? { i, t: parseInt(m[1], 10) * 60 + parseInt(m[2], 10), text: parseInt(m[1], 10) + ":" + m[2] + " " + m[3].trim(), body: m[3].trim() } : { i, t: null as number | null, text: l.trim(), body: l.trim() }; })
      .sort((a, b) => (Number(a.t == null) - Number(b.t == null)) || ((a.t ?? 0) - (b.t ?? 0)) || (a.i - b.i))
      .filter((it) => !(level >= 1 && DUP_RE.test(it.body.replace(/\s/g, ""))));
    if (items.length) out.push(items.map((it) => { if (level < 2 || it.t == null) return it.text.trim(); const sp = it.text.indexOf(" "); const head = it.text.slice(0, sp + 1); return (head + firstSentence(it.text.slice(sp + 1)).trim()).trim(); }).join(" / "));
  }
  return out.join("\n");
}
export function dispLen(s: string): number { let n = 0; for (const ch of s) n += /[\x00-\xff｡-ﾟ]/.test(ch) ? 0.5 : 1; return n; }
export function wrapLines(text: string, widthUnits: number, fontSize: number, div: number): number {
  const perLine = Math.max(4, (widthUnits / div) * (11 / fontSize));
  let lines = 0; for (const seg of text.split("\n")) lines += Math.max(1, Math.ceil(dispLen(seg) / perLine));
  return Math.max(1, lines);
}
export function hardWrap(text: string, widthUnits: number, fontSize: number, div: number): string {
  const perLine = Math.max(4, (widthUnits / div) * (11 / fontSize)); const out: string[] = [];
  for (const seg of text.split("\n")) { let line = "", n = 0; for (const ch of seg) { const w = dispLen(ch); if (n + w > perLine && line) { out.push(line); line = ""; n = 0; } line += ch; n += w; } out.push(line); }
  return out.join("\n");
}
function parseTime(l: string): number | null { const m = l.match(/(\d{1,2})[:：](\d{2})/); return m ? parseInt(m[1], 10) * 60 + parseInt(m[2], 10) : null; }
function eatLine(main: any, side: any): string {
  const m = (main === "" || main == null) ? null : Number(main); const s = (side === "" || side == null) ? null : Number(side);
  if (m == null && s == null) return "";
  const part = (v: number | null, label: string) => v == null ? null : (v <= 0 ? label + "完食" : label + v + "割残し");
  const parts = [part(m, "主食"), part(s, "副食")].filter(Boolean); return parts.length ? "喫食　" + parts.join("／") : "";
}
export function colNum(s: string): number { let n = 0; for (const ch of s) n = n * 26 + (ch.charCodeAt(0) - 64); return n; }
export const MK = /\{\{([^{}|]+?)(?:\|([^{}]*))?\}\}/g;
export const KNOWN_MARKERS = ["利用者名", "利用日時", "測定時間1", "体温1", "血圧1", "脈拍1", "測定時間2", "体温2", "血圧2", "脈拍2", "排尿", "排便", "投薬", "担当職員", "他利用者",
  "活動16", "活動17", "活動18", "活動19", "活動20", "活動21", "活動22", "活動23", "活動0", "活動1", "活動2", "活動3", "活動4", "活動5", "活動6", "活動7", "活動8", "活動9",
  "活動記録", "活動帯1", "活動帯2", "活動帯3", "活動帯4", "帯見出し1", "帯見出し2", "帯見出し3", "帯見出し4", "夕食メニュー", "朝食メニュー", "夕食写真", "朝食写真", "ご様子", "次回利用予定日", "次回へのお願い", "写真", "記録者", "日付"];
const DIV_NARROW = 1.75, DIV_WIDE = 1.9, DIV_MATOME = 1.9, LH = 1.9;
// ver.232: 試しのフォームの基本の欄の高さ（pt・住さん 12/4 の出力と同じ）。文章が入らないときだけ、その欄を縦に伸ばす
const LITE_BAND_H = 300, LITE_MEAL_H = 217, LITE_MATOME_H = 57;
const LH_LITE = 1.35; // ver.231: 試しのフォームの行の高さ（以前の見積もりの3/4。実際の印刷で欄に空白が多かったため）
const LH_BLOCK = 1.8; // 1つにまとめた活動記録の欄は行数が多いので、游ゴシックの実際の行間（約1.7倍）に近い値で見積もる
type Rng = { r1: number; c1: number; r2: number; c2: number };
export function cellText(v: any): string {
  if (v == null) return ""; if (typeof v === "string") return v; if (typeof v === "number") return String(v);
  if (Array.isArray(v.richText)) return v.richText.map((x: any) => x.text || "").join("");
  if (v.text != null) return String(v.text); if (v.result != null) return String(v.result); return "";
}
export function mergeMap(ws: any) {
  const list: Rng[] = [];
  for (const m of ((ws.model && ws.model.merges) || [])) { const x = String(m).match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/); if (x) list.push({ c1: colNum(x[1]), r1: +x[2], c2: colNum(x[3]), r2: +x[4] }); }
  const slave = new Set<string>(); for (const g of list) for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) if (!(r === g.r1 && c === g.c1)) slave.add(r + "_" + c);
  const at = (r: number, c: number) => list.find((g) => r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2);
  return { list, slave, at };
}
export function scanMarkers(ws: any) {
  const mm = mergeMap(ws); const out: { name: string; def: string; r: number; c: number; raw: string }[] = [];
  const R = Math.min(ws.rowCount || 0, 300), C = Math.min(ws.columnCount || 0, 60);
  for (let r = 1; r <= R; r++) for (let c = 1; c <= C; c++) {
    if (mm.slave.has(r + "_" + c)) continue; const t = cellText(ws.getCell(r, c).value); if (!t || t.indexOf("{{") < 0) continue;
    MK.lastIndex = 0; let m: RegExpExecArray | null; while ((m = MK.exec(t))) out.push({ name: m[1].trim(), def: m[2] ?? "", r, c, raw: t });
  }
  return out;
}
function b64ToBytes(s: string): Uint8Array { const bin = atob(s); const u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return u; }
export function imgSize(b: Uint8Array): { w: number; h: number } {
  if (b[0] === 0x89 && b[1] === 0x50) return { w: ((b[16] << 24) | (b[17] << 16) | (b[18] << 8) | b[19]) >>> 0, h: ((b[20] << 24) | (b[21] << 16) | (b[22] << 8) | b[23]) >>> 0 };
  if (b[0] === 0xFF && b[1] === 0xD8) { let i = 2; while (i + 9 < b.length) { if (b[i] !== 0xFF) { i++; continue; } const m = b[i + 1]; if (m >= 0xC0 && m <= 0xCF && m !== 0xC4 && m !== 0xC8 && m !== 0xCC) return { h: (b[i + 5] << 8) | b[i + 6], w: (b[i + 7] << 8) | b[i + 8] }; if (m === 0xD8 || m === 0x01 || (m >= 0xD0 && m <= 0xD7)) { i += 2; continue; } const len = (b[i + 2] << 8) | b[i + 3]; i += 2 + len; } }
  return { w: 4, h: 3 };
}
// 活動記録の文章を「時刻つきの1件」ごとにまとめる。時刻のない行は直前の件の続き。
// メニュー（朝）／（晩）の記録と写真の行は、メニュー欄と重なるので活動記録には出さない。
export function programEntries(program: string): { h: string; line: string }[] {
  const out: { h: string; line: string; drop: boolean }[] = [];
  for (let l of String(program || "").split("\n")) {
    l = l.trim(); if (!l) continue;
    const m = l.match(/^(\d{1,2})[:：](\d{2})\s*(.*)$/);
    if (m) { const body = m[3] || ""; out.push({ h: String(parseInt(m[1], 10)), line: l, drop: /^(メニュー（(朝|晩)）|📷)/.test(body) }); }
    else if (out.length) { const last = out[out.length - 1]; last.line += "　" + l; }
    else out.push({ h: "16", line: l, drop: /^(メニュー（(朝|晩)）|📷)/.test(l) });
  }
  return out.filter((e) => !e.drop).map((e) => ({ h: e.h, line: e.line }));
}
// 印刷範囲（例 "B1:K50"）。無ければ使われている範囲。
function printRange(ws: any): Rng {
  const pa = ws.pageSetup && ws.pageSetup.printArea; const x = pa && String(pa).replace(/\$/g, "").split(",")[0].match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
  if (x) return { c1: colNum(x[1]), r1: +x[2], c2: colNum(x[3]), r2: +x[4] };
  return { c1: 1, r1: 1, c2: Math.max(1, ws.columnCount || 11), r2: Math.max(1, ws.rowCount || 50) };
}
// A4縦・幅いっぱいにしたとき、1ページに収まる行の高さの合計（pt）
export function pageBudget(ws: any, colW: (n: number) => number, pxw = 8): { budget: number; scale: number; pr: Rng } {
  const pr = printRange(ws); const m = (ws.pageSetup && ws.pageSetup.margins) || {};
  const L = m.left ?? 0.7, R = m.right ?? 0.7, T = m.top ?? 0.75, B = m.bottom ?? 0.75;
  const pw = (8.27 - L - R) * 72, ph = (11.69 - T - B) * 72;
  // 游ゴシック11ptの標準では、列幅1あたり約8ピクセル（Excelの「8.38＝72ピクセル」）
  let sw = 0; for (let c = pr.c1; c <= pr.c2; c++) sw += (colW(c) * pxw + 5) * 0.75;
  const scale = Math.min(1, pw / Math.max(1, sw));
  return { budget: ph / scale, scale, pr };
}
export function fmtNextVisit(s: string): string { if (!s) return ""; const d = new Date(s + "T00:00:00"); if (isNaN(d.getTime())) return ""; return (d.getMonth() + 1) + "月" + d.getDate() + "日（" + ["日", "月", "火", "水", "木", "金", "土"][d.getDay()] + "曜日）"; }

// 試しのフォームの時間帯の欄に入れる写真の高さ（pt）
const BAND_PH = 108; // ver.229: 以前（96pt）の1.12倍。これより小さくしない
// 写真を置くときの列幅→ピクセル（ひな形の標準書体 游ゴシック12pt では、列幅1あたり約9ピクセル）
const PXW = 9;
// ver.237: 時間帯の欄の写真は、欄の下に横に2枚並べる（左半分・右半分）。縦に積まない
const BAND_BOX_H = 173; // px
const BAND_GAP = 6; // 2枚のあいだ（px）
function dimsOf(data: string): { w: number; h: number } { const m = String(data).match(/^data:image\/(png|jpe?g|gif);base64,(.*)$/); if (!m) return { w: 4, h: 3 }; try { const d = imgSize(b64ToBytes(m[2].slice(0, 400000))); return d.w && d.h ? d : { w: 4, h: 3 }; } catch (_e) { return { w: 4, h: 3 }; } }
function bandPhotoPx(data: string, colPx: number): { w: number; h: number } { const d = dimsOf(data); const bw = Math.max(20, Math.floor((colPx - 10 - BAND_GAP) / 2)); const s = Math.min(bw / d.w, BAND_BOX_H / d.h); return { w: Math.round(d.w * s), h: Math.round(d.h * s) }; }
// ver.230: 写真の横は狭い幅、写真より下は欄いっぱいの幅で折り返す（試しのフォームの食事欄）
export function wrapAround(text: string, narrowUnits: number, fullUnits: number, fontSize: number, div: number, narrowLines: number): string {
  const per = (u: number) => Math.max(4, (u / div) * (11 / fontSize)); const out: string[] = [];
  let line = "", n = 0; const lim = () => per(out.length < narrowLines ? narrowUnits : fullUnits);
  for (const ch of String(text)) { if (ch === "\n") { out.push(line); line = ""; n = 0; continue; } const w = dispLen(ch); if (n + w > lim() && line) { out.push(line); line = ""; n = 0; } line += ch; n += w; }
  out.push(line); return out.join("\n");
}
export function fillMarked(wb: any, ws: any, f: any, imgs: { day?: string | null; dinner?: string | null; breakfast?: string | null; band?: { data: string; ts: string }[] }) {
  const mm = mergeMap(ws); const marks = scanMarkers(ws);
  const colW = (n: number) => { const w = ws.getColumn(n).width; return (w && w > 0) ? w : 8.43; };
  const rngOf = (r: number, c: number): Rng => mm.at(r, c) || { r1: r, c1: c, r2: r, c2: c };
  const widthOf = (g: Rng) => { let w = 0; for (let c = g.c1; c <= g.c2; c++) w += colW(c); return w; };
  const v1 = f.v1 || {}, v2 = f.v2 || {};
  let appear = String(f.appearance || ""); if (f.special && String(f.special).trim()) appear += (appear ? "\n\n" : "") + "【特記】" + String(f.special).trim();
  const V: Record<string, string> = {
    "利用者名": f.name || "", "利用日時": f.period || "", "測定時間1": v1.time || "", "体温1": v1.temp || "", "血圧1": v1.bp || "", "脈拍1": v1.pulse || "",
    "測定時間2": v2.time || "", "体温2": v2.temp || "", "血圧2": v2.bp || "", "脈拍2": v2.pulse || "", "排尿": f.urine || "", "排便": f.stool || "",
    "投薬": f.medication || "", "担当職員": f.staff || "", "他利用者": f.otherUsers || "", "次回利用予定日": fmtNextVisit(f.nextVisitDate || ""),
    "次回へのお願い": f.nextRequest || "", "記録者": f.writer || "", "日付": f.date || "", "ご様子": appear,
  };
  const names = new Set(marks.map((m) => m.name));
  // いちばん小さい文字の大きさ＝バイタル記録の欄の文字の大きさ（これより小さくしない）
  const refMark = marks.find((m) => m.name === "活動帯1") || marks.find((m) => m.name === "体温1") || marks.find((m) => m.name === "測定時間1") || marks.find((m) => m.name === "血圧1");
  const refFs = (refMark && ws.getCell(refMark.r, refMark.c).font && ws.getCell(refMark.r, refMark.c).font.size) || 0;
  const nameMark = marks.find((m) => m.name === "利用者名");
  const cells = new Map<string, { r: number; c: number; raw: string; names: { name: string; def: string }[] }>();
  for (const m of marks) { const k = m.r + "_" + m.c; if (!cells.has(k)) cells.set(k, { r: m.r, c: m.c, raw: m.raw, names: [] }); cells.get(k)!.names.push({ name: m.name, def: m.def }); }
  const hourRow: Record<string, boolean> = {}; for (const h of ["16","17","18","19","20","21","22","23","0","1","2","3","4","5","6","7","8","9"]) hourRow[h] = true;
  const bucket: Record<string, string[]> = {};
  programEntries(f.program).forEach((e) => { const key = hourRow[e.h] ? e.h : "16"; (bucket[key] = bucket[key] || []).push(e.line); });
  const baseH: Record<number, number> = {}; const tH = (r: number) => (baseH[r] ?? (baseH[r] = ws.getRow(r).height || 18));
  const actJobs: { r: number; cell: any; titleW: number; dCell: any; dW: number; nar: boolean; content: string; titleStr: string; base: number; lines: string[]; hour: number }[] = [];
  const menuJobs: { cell: any; g: Rng; label: string; body: string; eat: string; inBox: boolean; photoW: number; textUnits: number; base: number; nm: string; color: any }[] = [];
  const imgJobs: { g: Rng; data: string; kind: "full" | "right" | "belowLabel" | "bottom"; w?: number; slot?: number; bh?: number; off?: number; tot?: number; txt?: number }[] = [];
  let matome: { g: Rng; cell: any } | null = null;
  const blockMode = names.has("活動記録"); let block: { g: Rng; cell: any } | null = null;
  // 試しのフォーム：活動記録を時間帯（夕方・夜・深夜・朝）の欄に分けて、1行1件で縦に並べる
  const bandJobs: { g: Rng; cell: any; idx: number; text: string; photos: string[]; phPx: { w: number; h: number }[]; photoPt: number }[] = [];
  const bandHdr: { idx: number; cell: any }[] = [];
  // 記録を時刻順のまま、4つの欄の長さがそろうように分ける（見出しはその欄の最初〜最後の時刻）
  const bandAll: string[] = marks.some((m) => /^活動帯\d$/.test(m.name)) ? programEntries(f.program).map((e) => { const m = e.line.match(/^(\d{1,2})[:：](\d{2})\s*([\s\S]*)$/); return m ? (parseInt(m[1], 10) + ":" + m[2] + " " + m[3].trim()) : e.line; }) : [];
  const titleJobs: { r: number; cell: any; titleW: number; titleStr: string; base: number }[] = [];
  for (const it of cells.values()) {
    const cell = ws.getCell(it.r, it.c); const first = it.names[0].name; const only = it.names.length === 1 && it.raw.trim() === it.raw.match(/\{\{[^{}]*\}\}/)![0];
    if (first === "活動記録" && only) { block = { g: rngOf(it.r, it.c), cell }; continue; }
    const bm = first.match(/^活動帯(\d)$/);
    if (bm && only) { const g = rngOf(it.r, it.c); const idx = parseInt(bm[1], 10); bandJobs.push({ g, cell, idx, text: "", photos: [], phPx: [], photoPt: 0 }); for (let r = g.r1; r <= g.r2; r++) tH(r); continue; }
    const bh = first.match(/^帯見出し(\d)$/);
    if (bh && only) { bandHdr.push({ idx: parseInt(bh[1], 10), cell }); continue; }
    const act = first.match(/^活動(\d{1,2})$/);
    if (act && only && blockMode) {
      // 時間・見出しの列だけ埋める（内容は {{活動記録}} の欄にまとめて入れる）
      const h = String(parseInt(act[1], 10)); const arr = bucket[h] || []; const r = it.r;
      // 見出しは短く（かっこの中は省き、2つまで。3つ以上は「他」）：細い列で行が高くならないように
      const tl = arr.length ? hourCell(arr, parseInt(h, 10), 0).title.split("・").filter(Boolean).map((x) => x.replace(/（[^）]*）/g, "")) : [];
      const titleStr = tl.length > 2 ? tl.slice(0, 2).join("・") + "他" : tl.join("・");
      cell.value = titleStr || null; if (titleStr) cell.alignment = { wrapText: true, vertical: "top", horizontal: "left" };
      tH(r); titleJobs.push({ r, cell, titleW: colW(it.c), titleStr, base: (cell.font && cell.font.size) || 12 });
      continue;
    }
    if (act && only) {
      const h = String(parseInt(act[1], 10)); const arr = bucket[h] || []; const r = it.r;
      const hc = arr.length ? hourCell(arr, parseInt(h, 10), 0) : { content: "", title: "" };
      const content = hc.content; const titleStr = hc.title;
      cell.value = titleStr || null;
      const cg = rngOf(r, it.c + 1); const dCell = ws.getCell(cg.r1, cg.c1);
      if (content) { dCell.value = content; const da = dCell.alignment || {}; dCell.alignment = { wrapText: true, vertical: "top", horizontal: da.horizontal || "left" }; }
      const dFont = (dCell.font && dCell.font.size) ? dCell.font.size : 12;
      if (titleStr) { cell.alignment = { wrapText: true, vertical: "top", horizontal: "left" }; }
      tH(r); actJobs.push({ r, cell, titleW: colW(it.c), dCell, dW: widthOf(cg), nar: cg.c2 < 11, content, titleStr, base: dFont, lines: arr, hour: parseInt(h, 10) });
      continue;
    }
    if ((first === "夕食メニュー" || first === "朝食メニュー") && only) {
      const isD = first === "夕食メニュー"; const g = rngOf(it.r, it.c);
      const body = String((isD ? f.dinnerMenu : f.breakfastMenu) || "") + ((isD ? f.dinnerAmount : f.breakfastAmount) ? "（" + (isD ? f.dinnerAmount : f.breakfastAmount) + "）" : "");
      const eat = isD ? eatLine(f.dinnerMainLeft, f.dinnerSideLeft) : eatLine(f.breakfastMainLeft, f.breakfastSideLeft);
      const photo = (isD ? imgs.dinner : imgs.breakfast) || null; const sepMarker = names.has(isD ? "夕食写真" : "朝食写真");
      const inBox = !!photo && !sepMarker; const boxPx = widthOf(g) * 7 + 5 * (g.c2 - g.c1 + 1);
      const photoW = inBox ? Math.round(bandAll.length || marks.some((m) => /^活動帯\d$/.test(m.name)) ? Math.min(boxPx * 0.4, 190) : Math.min(boxPx * 0.42, 210)) : 0; /* 試しのフォームは以前の写真の1.12倍 */ const textUnits = widthOf(g) - (inBox ? (photoW + 10) / 7 : 0);
      const label = isD ? "夕食メニュー" : "朝食メニュー"; const bf = cell.font || {}; const nm = bf.name || "游ゴシック";
      const mBase = Math.max(refFs || 0, (bf.size && bf.size <= 13) ? bf.size : 13); // 旧ひな形（18pt）は従来どおり13ptを基準にする
      for (let r = g.r1; r <= g.r2; r++) tH(r);
      menuJobs.push({ cell, g, label, body, eat, inBox, photoW, textUnits, base: mBase, nm, color: bf.color });
      if (inBox) imgJobs.push({ g, data: photo!, kind: "right", w: photoW });
      continue;
    }
    if (first === "ご様子" && only) { matome = { g: rngOf(it.r, it.c), cell }; continue; }
    const pic = it.names.find((x) => x.name === "写真" || x.name === "夕食写真" || x.name === "朝食写真");
    if (pic) {
      const rest = it.raw.replace(MK, (m0: string, n: string, d?: string) => { const k = n.trim(); if (k === "写真" || k === "夕食写真" || k === "朝食写真") return ""; const v = V[k]; return (v != null && String(v).trim() !== "") ? String(v) : (d ?? ""); }).trim();
      cell.value = rest || null;
      const data = pic.name === "写真" ? imgs.day : pic.name === "夕食写真" ? imgs.dinner : imgs.breakfast;
      if (data) imgJobs.push({ g: rngOf(it.r, it.c), data, kind: rest ? "belowLabel" : "full" });
      continue;
    }
    const out = it.raw.replace(MK, (m0: string, n: string, d?: string) => { const v = V[n.trim()]; return (v != null && String(v).trim() !== "") ? String(v) : (d ?? ""); });
    cell.value = out;
    // ver.229: 試しのフォームは文字が大きいので、担当職員などが1行に入らないときは折り返して行を高くする
    if (marks.some((m) => /^活動帯\d$/.test(m.name)) && it.names.some((x) => ["担当職員", "他利用者", "投薬", "排尿", "排便", "利用日時"].includes(x.name)) && out) {
      const g = rngOf(it.r, it.c); const fs = (cell.font && cell.font.size) || 18; const n = wrapLines(out, widthOf(g), fs, DIV_WIDE);
      if (n > 1) { cell.alignment = Object.assign({}, cell.alignment || {}, { wrapText: true, vertical: "center" }); const hh = Math.round(n * fs * 1.45 + 6); const cur = tH(it.r); if (hh > cur) { baseH[it.r] = hh; ws.getRow(it.r).height = hh; } }
    }
  }
  // ver.228: 時間帯の欄の分け方を作る関数。文字はバイタル記録と同じ大きさのまま、1ページに収まらないときは
  // 写真は小さくしない（ver.229）。上の欄と重なる記録（排尿・投薬・水分）を省く（level1）→ 1件を短く（level2・3）の順に詰める
  let bandPh = BAND_PH;
  const buildBands = (level: number, ph: number) => {
    bandPh = ph; if (!bandJobs.length) return;
    bandJobs.sort((a, b) => a.idx - b.idx); const K = bandJobs.length;
    const bw = Math.min(...bandJobs.map((j) => widthOf(j.g))); const fs0 = Math.max(refFs || 0, 12);
    const MAXL = [0, 0, 40, 28, 18][Math.min(4, level)] || 0;
    // level1：上の欄と重なる記録を省き、「【目標：…】」の見出しを外す（内容は残す）
    const src = bandAll.filter((t) => !(level >= 1 && /^\d{1,2}:\d{2}\s*(トイレ（|内服|水分)/.test(t))).map((t) => level >= 1 ? t.replace(/【目標[：:][^】]*】\s*/, "") : t).map((t) => { if (!MAXL) return t; const m = t.match(/^(\d{1,2}:\d{2})\s*([\s\S]*)$/); return m ? (m[1] + " " + shorten(m[2], MAXL)) : shorten(t, MAXL); });
    // 時間帯の写真（各欄に2枚まで・欄の下に左詰めで横に並べる）。写真は撮った時刻の位置に入れ、写真のある欄は「写真の高さぶん」記録を少なくして、欄の長さがそろうように分ける
    const rel = (t: string) => { const m = String(t || "").match(/(\d{1,2})[:：](\d{2})/); if (!m) return -1; return ((parseInt(m[1], 10) * 60 + parseInt(m[2], 10)) - 12 * 60 + 1440) % 1440; };
    const photos = (imgs.band || []).filter((p) => p && p.data).slice(0, K * 2).map((p) => ({ data: p.data, r: rel(p.ts), ts: p.ts })).sort((x, y) => x.r - y.r);
    let colPx = 9999; for (const j of bandJobs) { let px = 0; for (let c = j.g.c1; c <= j.g.c2; c++) px += colW(c) * 8 + 5; colPx = Math.min(colPx, px); }
    const phW = (d: string) => Math.ceil((bandPhotoPx(d, colPx).h * 0.75 + 6) / (fs0 * LH_LITE) / 2); // 写真1枚ぶんの行数（2枚で1段なので半分）
    type It = { t: string; w: number; ph?: string; ts?: string };
    const items: It[] = []; let pi = 0;
    src.forEach((t) => { const r = rel(t); while (pi < photos.length && photos[pi].r >= 0 && r >= 0 && photos[pi].r < r) { items.push({ t: "", w: phW(photos[pi].data), ph: photos[pi].data, ts: photos[pi].ts }); pi++; } items.push({ t, w: wrapLines(t, bw, fs0, DIV_WIDE) }); });
    while (pi < photos.length) { items.push({ t: "", w: phW(photos[pi].data), ph: photos[pi].data, ts: photos[pi].ts }); pi++; }
    const n = items.length;
    const pre = [0], pc = [0]; items.forEach((it) => { pre.push(pre[pre.length - 1] + it.w); pc.push(pc[pc.length - 1] + (it.ph ? 1 : 0)); }); const sum = (a: number, b: number) => pre[b] - pre[a];
    const INF = 1e9; const dp: number[][] = []; const cut: number[][] = [];
    for (let k = 0; k <= K; k++) { dp.push(new Array(n + 1).fill(INF)); cut.push(new Array(n + 1).fill(0)); }
    dp[0][0] = 0; for (let k = 1; k <= K; k++) for (let i = 0; i <= n; i++) for (let j = 0; j <= i; j++) { if (dp[k - 1][j] >= INF || pc[i] - pc[j] > 2) continue; const v = Math.max(dp[k - 1][j], sum(j, i)); if (v < dp[k][i]) { dp[k][i] = v; cut[k][i] = j; } }
    const parts: [number, number][] = []; let i = n; for (let k = K; k >= 1; k--) { const j = cut[k][i]; parts.unshift([j, i]); i = j; }
    const tm = (t: string) => { const m = t.match(/^(\d{1,2}:\d{2})/); return m ? m[1] : ""; };
    bandJobs.forEach((j, x) => { const [a, b] = parts[x] || [0, 0]; const seg = items.slice(a, b); const ls = seg.filter((y) => !y.ph).map((y) => y.t); j.text = ls.join("\n"); j.photos = seg.filter((y) => y.ph).map((y) => y.ph as string); { let px = 0; for (let c = j.g.c1; c <= j.g.c2; c++) px += colW(c) * 8 + 5; j.phPx = j.photos.map((d) => bandPhotoPx(d, px)); j.photoPt = j.phPx.length ? Math.max(...j.phPx.map((q) => q.h)) * 0.75 + 10 : 0; }
      const h = bandHdr.find((y) => y.idx === j.idx); if (h) { const ts = seg.map((y) => y.ph ? tm(String(y.ts || "")) : tm(y.t)).filter(Boolean); const t1 = ts[0] || "", t2 = ts[ts.length - 1] || ""; h.cell.value = ts.length ? (t1 + (t2 && t2 !== t1 ? "〜" + t2 : "")) : null; } });
  };
  buildBands(0, BAND_PH);
  // ===== 高さの調整：A4の幅いっぱいで1ページに収まるよう、まず文字を少し小さくしてから行を広げる =====
  if (matome) { const mc = matome.cell; mc.value = appear || null; if (appear) { const aa = mc.alignment || {}; mc.alignment = { wrapText: true, vertical: "top", horizontal: aa.horizontal || "left" }; } for (let r = matome.g.r1; r <= matome.g.r2; r++) tH(r); }
  if (block) for (let r = block.g.r1; r <= block.g.r2; r++) tH(r);
  const blockBase = block && block.cell.font && block.cell.font.size ? block.cell.font.size : 12;
  const actBase = Math.max(refFs || 0, blockMode ? blockBase : (actJobs.length ? Math.max(...actJobs.map((j) => j.base)) : 12));
  const mtBase = Math.max(refFs || 0, matome && matome.cell.font && matome.cell.font.size ? matome.cell.font.size : 14);
  const floorFs = refFs || 9;
  const pb = pageBudget(ws, colW, bandJobs.length ? PXW : 8); const pr = pb.pr; // 試しのフォームのひな形は標準の文字が游ゴシック12pt（列幅1あたり約9ピクセル）
  // 試しのフォームは、実際のExcelで2ページ目にはみ出さないよう少し余裕をとる
  const budget = bandJobs.length ? pb.budget * 0.95 : pb.budget; // 試しのフォームは横幅をA4いっぱいのまま1ページに収める（少しだけ余裕）
  // 食事欄の文章：試しのフォームは写真の横だけ狭く、写真より下は欄いっぱいで折り返す
  const menuText = (mj: any, fs: number) => { if (!mj.inBox) return mj.body; if (!bandJobs.length) return hardWrap(mj.body, mj.textUnits, fs, DIV_WIDE); const lhm = LH_LITE; const nl = Math.max(0, Math.ceil((105 + 8) / (fs * lhm))); /* 写真の下端に文字がかからないよう1行多めに狭くする */ return wrapAround(mj.body, mj.textUnits, widthOf(mj.g) - 1, fs, DIV_WIDE, nl); };
  const layout = (aFs: number, mMin: number, level = 0) => {
    const H: Record<number, number> = {};
    for (const j of actJobs) {
      if (j.lines.length) { const hc = hourCell(j.lines, j.hour, level); j.content = hc.content; j.titleStr = hc.title; }
      if (!j.content) { H[j.r] = Math.max(H[j.r] || 0, tH(j.r)); continue; }
      const dLines = wrapLines(j.content, j.dW, aFs, j.nar ? DIV_NARROW : DIV_WIDE); const cLines = j.titleStr ? wrapLines(j.titleStr, j.titleW, aFs, DIV_NARROW) : 1;
      H[j.r] = Math.max(H[j.r] || 0, tH(j.r), Math.round(Math.max(dLines, cLines) * aFs * LH + 4));
    }
    let blockText = "";
    if (blockMode) {
      for (const t of titleJobs) { const n = t.titleStr ? wrapLines(t.titleStr, t.titleW, aFs, DIV_NARROW) : 0; H[t.r] = Math.max(H[t.r] || 0, tH(t.r), n === 0 ? 0 : n === 1 ? Math.round(aFs * 1.75) : Math.round(n * aFs * LH + 4)); }
      if (block) {
        blockText = activityBlock(bucket, Math.min(level, 2));
        const g = block.g; const rows: number[] = []; for (let r = g.r1; r <= g.r2; r++) rows.push(r);
        const box = rows.reduce((s, r) => s + (H[r] || tH(r)), 0);
        const need = blockText ? wrapLines(blockText, widthOf(g), aFs, DIV_WIDE) * aFs * LH_BLOCK + 8 : 0;
        if (need > box) { const add = (need - box) / rows.length; rows.forEach((r) => { H[r] = (H[r] || tH(r)) + add; }); }
      }
    }
    let bandNeed = 0;
    if (bandJobs.length) {
      const g0 = bandJobs[0].g; const rows: number[] = []; for (let r = g0.r1; r <= g0.r2; r++) rows.push(r);
      rows.forEach((r) => { H[r] = LITE_BAND_H / rows.length; }); // 基本の高さ
      const box = LITE_BAND_H;
      const need = Math.max(0, ...bandJobs.map((j) => (j.text ? Math.ceil(wrapLines(j.text, widthOf(j.g), aFs, DIV_WIDE) * 1.12) * aFs * LH_LITE + 8 : 0) /* 句読点の折り返しで行が増えるぶんの余裕 */ + (j.photos.length ? j.photoPt : 0)));
      bandNeed = need;
      if (need > box) { const add = (need - box) / rows.length; rows.forEach((r) => { H[r] = (H[r] || tH(r)) + add; }); }
    }
    const menuFs: number[] = [];
    for (const mj of menuJobs) {
      const rows: number[] = []; for (let r = mj.g.r1; r <= mj.g.r2; r++) rows.push(r);
      if (bandJobs.length) rows.forEach((r) => { if (!(H[r] > LITE_MEAL_H / rows.length)) H[r] = LITE_MEAL_H / rows.length; }); // 基本の高さ
      const box = rows.reduce((s, r) => s + (H[r] || tH(r)), 0);
      const lhm = bandJobs.length ? LH_LITE : LH;
      const need = (fs: number) => { if (bandJobs.length) { const bl = mj.body.trim() ? menuText(mj, fs).split("\n").length : 0; let n = (Math.max(refFs || 0, fs - 1)) * lhm + bl * fs * lhm + (mj.eat ? Math.max(refFs || 0, fs - 2) * lhm : 0) + fs * lhm * 0.6 + 8; if (mj.inBox) n = Math.max(n, 115); return n; } /* 折り返しの見積もり違いで最後の行が切れないよう少し余裕 */
        const bl = mj.body.trim() ? wrapLines(mj.inBox ? hardWrap(mj.body, mj.textUnits, fs, DIV_WIDE) : mj.body, mj.textUnits, fs, DIV_WIDE) : 0; let n = (fs - 1) * LH + bl * fs * LH + (mj.eat ? (fs - 2) * LH : 0) + 8; if (mj.inBox) n = Math.max(n, 82); return n; };
      const mFloor = bandJobs.length ? Math.min(refFs || 11, aFs) : Math.max(floorFs, 9, mj.base - 4); // 試しのフォームはバイタル記録と同じ大きさ（どうしても入らないときだけ時間帯の文字と一緒に少し小さく）
      let fs = mj.base; while (fs > mFloor && need(fs) > box) fs--;
      menuFs.push(fs); const n = need(fs); if (n > box) { const add = (n - box) / rows.length; rows.forEach((r) => { H[r] = (H[r] || tH(r)) + add; }); }
    }
    let mFs = mtBase;
    if (matome && appear) {
      const g = matome.g; const wB = widthOf(g); const nrows = g.r2 - g.r1 + 1; let box = 0; for (let r = g.r1; r <= g.r2; r++) box += (H[r] || tH(r));
      for (let fs = mtBase; fs >= mMin; fs--) { mFs = fs; if (wrapLines(appear, wB, fs, DIV_MATOME) * fs * LH + 8 <= box) break; }
      const needH = wrapLines(appear, wB, mFs, DIV_MATOME) * mFs * LH + 8;
      if (needH > box) { const per = Math.round(needH / nrows); for (let r = g.r1; r <= g.r2; r++) H[r] = Math.max(H[r] || tH(r), per); }
    }
    // ver.230: 試しのフォームは、ご様子まとめの欄を文章の長さぴったりにする（空白をつくらない）
    if (bandJobs.length && matome) { const g = matome.g; const nrows = g.r2 - g.r1 + 1; const lines = appear ? wrapLines(appear, widthOf(g), mFs, DIV_MATOME) : 2; const needH = Math.max(LITE_MATOME_H, Math.max(2, lines) * mFs * LH_LITE + 8); for (let r = g.r1; r <= g.r2; r++) H[r] = needH / nrows; }
    let total = 0; for (let r = pr.r1; r <= pr.r2; r++) total += Math.min(240, H[r] ?? (ws.getRow(r).height || 15));
    return { H, menuFs, mFs, total, blockText, bandNeed };
  };
  let aFs = actBase, mMin = refFs ? mtBase : Math.min(mtBase, 12); let lv = 0; let L = layout(aFs, mMin, lv);
  const aMin = refFs ? refFs : Math.max(9, actBase - 3);
  while (L.total > budget && aFs > aMin) { aFs--; L = layout(aFs, mMin, lv); }
  // 試しのフォーム：文字も写真も小さくせず、重なる記録を省く→1件を短く、の順で1ページに収める
  // （ご様子まとめの欄に空きがあれば、記録を短くする前にその空きを使う。下の「欄を詰める」処理で吸収できる分は詰めてよい）
  const mSlack = (LL: any) => { if (!matome) return 0; const g = matome.g; let box = 0; for (let r = g.r1; r <= g.r2; r++) box += (LL.H[r] ?? tH(r)); const need = appear ? wrapLines(appear, widthOf(g), LL.mFs, DIV_MATOME) * LL.mFs * LH + 8 : 2 * mtBase * LH; return bandJobs.length ? 0 : Math.max(0, box - need); };
  // ver.232: サービス内容の欄が基本の高さに入らないときは、まず重なる記録（トイレ・内服・水分）と【目標】見出しを外す
  if (bandJobs.length && L.bandNeed > LITE_BAND_H) { buildBands(1, BAND_PH); lv = 1; L = layout(aFs, mMin, lv); }
  // ver.230: 順番 ①重なる記録と【目標】見出しを外す ②長い記録を短く(40字) ③文字を17→16pt ④さらに短く(28→18字) ⑤15pt
  if (bandJobs.length && L.total > budget) { const base = aFs; for (const [bl, df] of [[1, 0], [2, 0], [2, 1], [2, 2], [3, 2], [4, 2], [4, 3]] as [number, number][]) { if (bl !== lv) buildBands(bl, BAND_PH); lv = bl; aFs = base - df; L = layout(aFs, mMin, lv); if (L.total <= budget) break; } }
  // それでも入らないときだけ、時間帯と食事の文字を少しずつ小さくする（最小15pt）。用紙全体を縮めて横幅が狭くなるのを防ぐ
  if (bandJobs.length) { while (L.total > budget && aFs > 15) { aFs--; L = layout(aFs, mMin, lv); } }
  if (L.total > budget && !refFs && mMin > 10) { mMin = Math.max(10, mtBase - 4); L = layout(aFs, mMin, lv); }
  if (bandJobs.length) { /* 上で処理済み */ }
  else if (L.total > budget && blockMode) { lv = 1; L = layout(aFs, mMin, 1); if (L.total > budget) { lv = 2; L = layout(aFs, mMin, 2); } }
  else if (L.total > budget) { let fit = -1; for (let k = 1; k <= 4; k++) { const T = layout(aFs, mMin, k); if (T.total <= budget) { fit = k; L = T; lv = k; break; } } if (fit < 0) { lv = 3; L = layout(aFs, mMin, 3); } }
  // まだ1ページに収まらないときは、ご様子まとめの欄の空いている分を詰める（文章が入る高さは残す）
  if (L.total > budget && matome) {
    const g = matome.g; const rows: number[] = []; for (let r = g.r1; r <= g.r2; r++) rows.push(r);
    const box = rows.reduce((s2, r) => s2 + (L.H[r] ?? tH(r)), 0);
    const need = Math.max(appear ? wrapLines(appear, widthOf(g), L.mFs, DIV_MATOME) * L.mFs * LH + 8 : 2 * mtBase * LH, 0);
    const cut = Math.min(L.total - budget, box - Math.max(need, 2 * L.mFs * LH + 8));
    if (cut > 0) { rows.forEach((r) => { const h = L.H[r] ?? tH(r); L.H[r] = Math.max(8, h - cut * h / box); }); L.total -= cut; }
  }
  // 試しのフォーム：下に余った分は、ご様子まとめの欄を縦に広げてA4いっぱいにする（手書きでも書けるように）
  // ご様子の欄は空き全体の2/3まで、残りは上の行（利用日時・バイタル・排泄・投薬・担当職員・他利用者）の高さに回す
  // ver.231: 余った分で欄を広げない（空白が多くなるため）。紙の下が少し空くだけにする
  // ver.233: プレビューで手で調整した枠の高さ（1段=10%）
  if (bandJobs.length && f.frame && typeof f.frame === "object") {
    const fr = f.frame; const scaleRows = (g: Rng | null | undefined, k: string) => { const st = Number(fr[k] || 0); if (!st || !g) return; const fac = Math.max(0.3, 1 + st * 0.1); for (let r = g.r1; r <= g.r2; r++) L.H[r] = Math.max(6, (L.H[r] ?? tH(r)) * fac); };
    scaleRows(bandJobs[0].g, "band");
    scaleRows(menuJobs.length ? menuJobs[0].g : null, "meal"); scaleRows(matome ? matome.g : null, "matome");
    const rq = marks.find((m) => m.name === "次回へのお願い"); scaleRows(rq ? rngOf(rq.r, rq.c) : null, "req");
  }
  Object.keys(L.H).forEach((k) => { const r = Number(k); ws.getRow(r).height = Math.min(240, Math.round(L.H[r] * 10) / 10); });
  for (const j of bandJobs) { const c = j.cell; c.value = j.text || null; const bf = c.font || {}; c.font = Object.assign({}, bf, { name: bf.name || "游ゴシック", size: aFs }); c.alignment = { wrapText: true, vertical: "top", horizontal: "left" }; }
  for (const j of actJobs) { j.cell.value = j.titleStr || null; if (j.lines.length) j.dCell.value = j.content || null; const df = j.dCell.font || {}; if (j.content) j.dCell.font = Object.assign({}, df, { name: df.name || "游ゴシック", size: aFs }); if (j.titleStr) { const bf = j.cell.font || {}; j.cell.font = { name: bf.name || "游ゴシック", size: aFs, bold: bf.bold, italic: bf.italic, underline: bf.underline, color: bf.color }; } }
  if (blockMode) {
    for (const t of titleJobs) if (t.titleStr) { const bf = t.cell.font || {}; t.cell.font = { name: bf.name || "游ゴシック", size: aFs, bold: bf.bold, italic: bf.italic, underline: bf.underline, color: bf.color }; }
    if (block) { const bc = block.cell; bc.value = L.blockText || null; const bf = bc.font || {}; bc.font = Object.assign({}, bf, { name: bf.name || "游ゴシック", size: aFs }); bc.alignment = { wrapText: true, vertical: "top", horizontal: "left" }; }
  }
  menuJobs.forEach((mj, i) => {
    const fs = L.menuFs[i]; const bodyW = mj.inBox && mj.body.trim() ? menuText(mj, fs) : mj.body;
    const lf = refFs ? Math.max(refFs, fs - 1) : fs - 1, ef = refFs ? Math.max(refFs, fs - 2) : fs - 2;
    const runs: any[] = [{ text: mj.label + (bodyW || mj.eat ? "\n" : ""), font: { name: mj.nm, size: lf, bold: true, underline: true, color: mj.color } }];
    if (bodyW.trim()) runs.push({ text: bodyW + (mj.eat ? "\n" : ""), font: { name: mj.nm, size: fs, bold: false, underline: false, color: mj.color } });
    if (mj.eat) runs.push({ text: mj.eat, font: { name: mj.nm, size: ef, bold: false, underline: false, color: mj.color } });
    mj.cell.value = { richText: runs }; const a = mj.cell.alignment || {}; mj.cell.alignment = { wrapText: true, vertical: "top", horizontal: a.horizontal || "left" };
  });
  if (matome && appear) matome.cell.font = Object.assign({}, matome.cell.font || {}, { size: L.mFs });
  if (nameMark && refFs) { const nc = ws.getCell(nameMark.r, nameMark.c); const nf = nc.font || {}; const want = Math.round(refFs * 1.2); if (!nf.size || nf.size < want) nc.font = Object.assign({}, nf, { size: want }); }
  const cpx = (c: number) => Math.round(colW(c) * PXW + 5); const rpx = (r: number) => (ws.getRow(r).height || 15) * 4 / 3;
  // ver.264: 写真は欄の一番下ではなく、文字のすぐ下に置く（文字と写真のあいだを空けすぎない）。欄が低いときは欄の下端に合わせる
  /* 4つの時間帯の写真は上端をそろえる：いちばん長い文章の下にそろえ、入りきらなければ全部いっしょに下端側へ */
  const bandPJ = bandJobs.filter((j) => j.phPx.length);
  const bandTot = bandPJ.length ? Math.max(...bandPJ.map((j) => Math.max(...j.phPx.map((q) => q.h)))) : 0;
  const bandTxt = bandPJ.length ? Math.max(...bandPJ.map((j) => j.text ? (wrapLines(j.text, widthOf(j.g), aFs, DIV_WIDE) * aFs * 1.45 + 6) * 4 / 3 : 0)) : 0;
  bandJobs.forEach((j) => { const tot = bandTot; const txtPx = bandTxt; let off = 0; j.photos.forEach((d, k) => { const q = j.phPx[k]; imgJobs.push({ g: j.g, data: d, kind: "bottom", slot: k, w: q.w, bh: q.h, off, tot, txt: txtPx }); off += q.w + BAND_GAP; }); });
  const placed: any[] = [];
  for (const job of imgJobs) {
    const m = String(job.data).match(/^data:image\/(png|jpe?g|gif);base64,(.*)$/); if (!m) continue;
    const ext = m[1] === "jpg" ? "jpeg" : m[1]; let sz = { w: 4, h: 3 }; try { sz = imgSize(b64ToBytes(m[2].slice(0, 400000))); } catch (_e) { /* keep default */ }
    const g = job.g; let W = 0; for (let c = g.c1; c <= g.c2; c++) W += cpx(c); let H = 0; for (let r = g.r1; r <= g.r2; r++) H += rpx(r);
    let x0 = 4, y0 = 4, w = W - 8, h = H - 8;
    if (job.kind === "right") { let W8 = 0; for (let c = g.c1; c <= g.c2; c++) W8 += colW(c) * 8 + 5; w = job.w || Math.round(W * 0.4); x0 = Math.min(W, W8) - w - 5; y0 = 5; h = H - 10; if (bandJobs.length) h = Math.min(h, 140); } /* 列幅が少し狭く表示されるパソコンでも隣の欄にかからないよう、1列8ピクセルで見積もった右端に合わせる */
    if (job.kind === "belowLabel") { y0 = 24; h = H - y0 - 4; }
    // 時間帯の欄の写真：欄の下に、左から2つの枠（左半分・右半分）に1枚ずつ。1枚だけのときも左半分に入れて左詰めにそろえる
    // ver.235: 時間帯の欄の写真は、欄の下に左詰めで縦に積む（1枚ずつ以前の1.2倍の大きさ）
    // ver.237: 欄の下に横に並べる（off は左からの位置）。2枚の上の端をそろえる
    if (job.kind === "bottom") { w = job.w || 100; h = job.bh || 75; x0 = 4 + (job.off || 0); y0 = Math.max(4, Math.min((job.txt || 0) + 6, H - 4 - (job.tot || h))); }
    if (w < 10 || h < 10 || !sz.w || !sz.h) continue;
    const s = Math.min(w / sz.w, h / sz.h); const dw = sz.w * s, dh = sz.h * s; const x = job.kind === "bottom" ? x0 : x0 + (w - dw) / 2, y = job.kind === "bottom" ? y0 : y0 + (h - dh) / 2;
    const anchor = (px: number, py: number) => { let c = g.c1, xx = px; while (c < g.c2 && xx > cpx(c)) { xx -= cpx(c); c++; } let r = g.r1, yy = py; while (r < g.r2 && yy > rpx(r)) { yy -= rpx(r); r++; } return { nativeCol: c - 1, nativeColOff: Math.round(Math.max(0, xx) * 9525), nativeRow: r - 1, nativeRowOff: Math.round(Math.max(0, yy) * 9525) }; };
    const id = wb.addImage({ base64: job.data, extension: ext });
    // ver.219: 左上の位置と「写真の大きさ（ピクセル）」で置く。列の幅がパソコンによって違っても、写真の縦横の比率がくずれない
    const tl = anchor(x, y); const size = { width: Math.round(dw), height: Math.round(dh) }; ws.addImage(id, { tl, ext: size, editAs: "oneCell" }); placed.push({ kind: job.kind, tl, ext: size });
  }
  return { markers: [...names], placed, fit: { budget: Math.round(budget), total: Math.round(L.total), level: lv, refFs, actFont: aFs, matomeFont: L.mFs, menuFont: L.menuFs } };
}
