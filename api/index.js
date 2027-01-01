// Satu-satunya fungsi backend. Semua endpoint /api/* diarahkan ke sini lewat vercel.json.
const { google } = require("googleapis");
const crypto = require("crypto");

const env = process.env;
const SHEET_ID = env.SHEET_ID;
const PERCENT = Number(env.CASHBACK_PERCENT || 20);
const IDX = "INDEX($A:$A,ROW())"; // referensi kolom A di baris yang sama (formula tidak bergantung nomor baris)

// ---------- util ----------
const fail = (status, msg) => { const e = new Error(msg); e.status = status; throw e; };
const safeEq = (a, b) => {
  if (!a || !b) return false;
  const x = Buffer.from(String(a)), y = Buffer.from(String(b));
  return x.length === y.length && crypto.timingSafeEqual(x, y);
};
const iso = (sec) => new Date(sec * 1000).toISOString().replace("T", " ").slice(0, 19); // UTC
const q = (tab) => `'${tab}'`;

let _s;
function sheets() {
  if (!_s) {
    const auth = new google.auth.JWT({
      email: env.GOOGLE_CLIENT_EMAIL,
      key: (env.GOOGLE_PRIVATE_KEY || "").replace(/\\n/g, "\n"),
      scopes: ["https://www.googleapis.com/auth/spreadsheets"],
    });
    _s = google.sheets({ version: "v4", auth });
  }
  return _s;
}
const get = async (range) =>
  (await sheets().spreadsheets.values.get({ spreadsheetId: SHEET_ID, range })).data.values || [];
const put = (range, values) =>
  sheets().spreadsheets.values.update({
    spreadsheetId: SHEET_ID, range, valueInputOption: "USER_ENTERED", requestBody: { values },
  });
const append = (tab, row) =>
  sheets().spreadsheets.values.append({
    spreadsheetId: SHEET_ID, range: `${q(tab)}!A1`, valueInputOption: "USER_ENTERED",
    insertDataOption: "INSERT_ROWS", requestBody: { values: [row] },
  });
// nomor baris (1-based) dari nilai di kolom A, atau -1
async function findRow(tab, id) {
  const col = await get(`${q(tab)}!A2:A`);
  const i = col.findIndex((r) => String(r[0]) === String(id));
  return i === -1 ? -1 : i + 2;
}

// ---------- struktur Google Sheets ----------
const HEADERS = {
  "CASHBACK": ["UserId", "Username", "TotalSpent (R$ aktual)", "TotalCashback (R$)", "Balance (R$)", "Pending (R$)", "PaidOut (R$)", "Purchases", "LastPurchase"],
  "TRANSACTIONS": ["TransactionId", "Time (UTC)", "UserId", "Username", "ProductId", "Product", "NormalPrice (katalog)", "ActualPrice / dasar cashback", "Cashback (R$)", "PriceSource"],
  "TOP SPENDER": ["Username", "TotalSpent (R$)", "Purchases"],
  "TOP CASHBACK": ["Username", "TotalCashback (R$)", "Purchases"],
  "PAYOUT HISTORY": ["PayoutId", "UserId", "Username", "Amount (R$)", "Status", "RequestedAt (UTC)", "DoneAt (UTC)", "DoneBy", "RobloxConfirmedAt (UTC)"],
  "MEMBERSHIP": ["UserId", "Username", "JoinedCommunity (UTC)", "EligibleAt (+14 hari, UTC)", "Status", "Source"],
};
// Catatan kolom TRANSACTIONS: A=Id B=Time C=UserId D=Username E=ProductId F=Product G=Normal H=Actual I=Cashback
// Agar rumus CASHBACK tetap sederhana, harga aktual ada di kolom H dan cashback di kolom I.

async function setup() {
  const s = sheets();
  const meta = await s.spreadsheets.get({ spreadsheetId: SHEET_ID });
  const existing = meta.data.sheets.map((x) => x.properties.title);
  const requests = [{ updateSpreadsheetProperties: { properties: { timeZone: "Etc/UTC" }, fields: "timeZone" } }];
  for (const t of Object.keys(HEADERS)) {
    if (!existing.includes(t)) requests.push({ addSheet: { properties: { title: t } } });
  }
  await s.spreadsheets.batchUpdate({ spreadsheetId: SHEET_ID, requestBody: { requests } });
  for (const [t, h] of Object.entries(HEADERS)) await put(`${q(t)}!A1`, [h]);
  await put(`${q("TOP SPENDER")}!A2`, [[`=IFERROR(QUERY(CASHBACK!A2:I,"select B,C,H where A is not null order by C desc limit 10",0),"")`]]);
  await put(`${q("TOP CASHBACK")}!A2`, [[`=IFERROR(QUERY(CASHBACK!A2:I,"select B,D,H where A is not null order by D desc limit 10",0),"")`]]);
  const meta2 = await s.spreadsheets.get({ spreadsheetId: SHEET_ID });
  const cb = meta2.data.sheets.find((x) => x.properties.title === "CASHBACK").properties.sheetId;
  await s.spreadsheets.batchUpdate({
    spreadsheetId: SHEET_ID,
    requestBody: { requests: [{ repeatCell: {
      range: { sheetId: cb, startRowIndex: 1, startColumnIndex: 8, endColumnIndex: 9 },
      cell: { userEnteredFormat: { numberFormat: { type: "DATE_TIME" } } },
      fields: "userEnteredFormat.numberFormat",
    } }] },
  });
  return { ok: true, tabs: Object.keys(HEADERS) };
}

// Satu baris per pemain. Semua angka dihitung rumus dari TRANSACTIONS & PAYOUT HISTORY,
// jadi tidak pernah "melenceng" walau ada percobaan ulang.
const cashbackRow = (userId, username) => [
  userId, username,
  `=ROUND(SUMIFS(TRANSACTIONS!$H:$H,TRANSACTIONS!$C:$C,${IDX}),2)`,
  `=ROUND(SUMIFS(TRANSACTIONS!$I:$I,TRANSACTIONS!$C:$C,${IDX}),2)`,
  `=ROUND(INDEX($D:$D,ROW())-INDEX($F:$F,ROW())-INDEX($G:$G,ROW()),2)`,
  `=ROUND(SUMIFS('PAYOUT HISTORY'!$D:$D,'PAYOUT HISTORY'!$B:$B,${IDX},'PAYOUT HISTORY'!$E:$E,"PENDING"),2)`,
  `=ROUND(SUMIFS('PAYOUT HISTORY'!$D:$D,'PAYOUT HISTORY'!$B:$B,${IDX},'PAYOUT HISTORY'!$E:$E,"DONE"),2)`,
  `=COUNTIFS(TRANSACTIONS!$C:$C,${IDX})`,
  `=MAXIFS(TRANSACTIONS!$B:$B,TRANSACTIONS!$C:$C,${IDX})`,
];

// ---------- Discord ----------
// Gambar item dari Roblox. Kalau gagal/lambat, notifikasi tetap dikirim tanpa gambar.
async function thumbnail(b) {
  const id = Number(b.productId);
  if (!id) return null;
  const bundle = String(b.itemType || "").toLowerCase() === "bundle";
  const path = bundle ? `bundles/thumbnails?bundleIds=${id}` : `assets?assetIds=${id}`;
  try {
    const r = await fetch(`https://thumbnails.roblox.com/v1/${path}&size=150x150&format=Png`, { signal: AbortSignal.timeout(3000) });
    return (await r.json()).data?.[0]?.imageUrl || null;
  } catch (e) { return null; }
}

async function discord(b) {
  if (!env.DISCORD_WEBHOOK_URL) return;
  try {
    const image = await thumbnail(b);
    const robux = (n) => `\`R$ ${n}\``;
    await fetch(env.DISCORD_WEBHOOK_URL, {
      method: "POST",
      headers: { "Content-Type": "application/json; charset=utf-8" },
      body: JSON.stringify({ allowed_mentions: { parse: [] }, embeds: [{
        author: { name: "\u{1F6CD}\uFE0F Pembelian Baru" },
        title: String(b.productName).slice(0, 250),
        url: `https://www.roblox.com/${String(b.itemType || "").toLowerCase() === "bundle" ? "bundles" : "catalog"}/${b.productId}`,
        description: `**@${b.username}** \u00B7 \`${b.userId}\`` + (b.category ? `\n${b.category}` : ""),
        color: 0x7c3aed,
        ...(image && { thumbnail: { url: image } }),
        fields: [
          { name: "Harga", value: robux(b.actualPrice), inline: true },
          { name: `Cashback ${PERCENT}%`, value: robux(b.cashbackCenti / 100), inline: true },
        ],
        footer: { text: String(b.id).slice(0, 100) + (b.placeId ? ` | Place ${b.placeId}` : "") },
        timestamp: new Date(b.timestamp * 1000).toISOString(),
      }] }),
      signal: AbortSignal.timeout(5000),
    });
  } catch (e) { console.error("discord", e.message); }
}

// ---------- estimasi 14 hari & top spender (hanya informasi, tidak memblokir payout) ----------
const raw = async (range) =>
  (await sheets().spreadsheets.values.get({ spreadsheetId: SHEET_ID, range, valueRenderOption: "UNFORMATTED_VALUE" })).data.values || [];
// Sheets menyimpan tanggal sebagai nomor seri (hari sejak 1899-12-30)
const toSec = (v) => typeof v === "number" ? Math.round((v - 25569) * 86400)
  : v ? Math.floor(Date.parse(String(v).replace(" ", "T") + "Z") / 1000) || null : null;

function eligibility(row) {
  if (!row) return { status: "UNKNOWN", daysLeft: null, label: "Belum ada data komunitas" };
  const joined = toSec(row[2]);
  if (!joined) return { status: "NOT_MEMBER", daysLeft: null, label: "Belum join komunitas" };
  const daysLeft = Math.max(0, Math.ceil((joined + 14 * 86400 - Date.now() / 1000) / 86400));
  return { status: daysLeft ? "WAITING" : "ELIGIBLE", daysLeft, source: row[5] || "",
    label: daysLeft ? `${daysLeft} hari lagi` : "Eligible" };
}
const memberships = async () => new Map((await raw(`${q("MEMBERSHIP")}!A2:F`)).map((r) => [String(r[0]), r]));

// Dihitung langsung dari TRANSACTIONS (bukan dari rumus di tab CASHBACK).
// Kolom: C=UserId D=Username H=ActualPrice I=Cashback
async function topSpenders(limit) {
  const n = Math.min(Math.max(Number(limit) || 10, 1), 100);
  const players = new Map();
  for (const r of await raw(`${q("TRANSACTIONS")}!A2:I`)) {
    if (!Number(r[2])) continue;
    const p = players.get(String(r[2])) || { userId: Number(r[2]), username: "", totalSpent: 0, totalCashback: 0, purchases: 0 };
    p.username = String(r[3]);
    p.totalSpent += Number(r[7]) || 0;
    p.totalCashback = Math.round((p.totalCashback + (Number(r[8]) || 0)) * 100) / 100;
    p.purchases += 1;
    players.set(String(r[2]), p);
  }
  const top = [...players.values()].sort((a, b) => b.totalSpent - a.totalSpent).slice(0, n)
    .map((p, i) => ({ rank: i + 1, ...p }));
  return { top };
}

async function adminPayouts() {
  const [payouts, members] = await Promise.all([readPayouts(), memberships()]);
  return { payouts: payouts.reverse().map((p) => ({ ...p, membership: eligibility(members.get(String(p.userId))) })) };
}

// Admin: tandai beberapa klaim sekaligus. Tiap klaim tetap satu baris & dikonfirmasi Roblox satu per satu.
async function adminDoneBulk(b) {
  if (!Array.isArray(b.payoutIds) || !b.payoutIds.length || b.payoutIds.length > 500) fail(400, "payoutIds tidak valid");
  const ids = new Set(b.payoutIds);
  const list = (await readPayouts()).filter((p) => ids.has(p.payoutId) && p.status === "PENDING" &&
    Number.isInteger(p.amount) && p.amount > 0 && p.userId);
  const now = iso(Math.floor(Date.now() / 1000));
  if (list.length) await sheets().spreadsheets.values.batchUpdate({
    spreadsheetId: SHEET_ID,
    requestBody: { valueInputOption: "USER_ENTERED", data: list.flatMap((p) => [
      { range: `${q("PAYOUT HISTORY")}!E${p.row}`, values: [["DONE"]] },
      { range: `${q("PAYOUT HISTORY")}!G${p.row}:H${p.row}`, values: [[now, b.via === "payout" ? "admin-group-payout" : "admin"]] },
    ]) },
  });
  return { ok: true, done: list.length, total: list.reduce((t, p) => t + p.amount, 0) };
}

// CSV untuk diunggah di Creator Dashboard > Group > Payouts > Send Robux.
// Digabung per userId (batas bawaan Roblox: 1 baris per userId dalam satu unggahan),
// dan hanya pemain Eligible -- itu syarat dari Roblox sendiri untuk payout grup.
async function preparePayoutCsv(b) {
  const { payouts, members } = { payouts: await readPayouts(), members: await memberships() };
  const pending = payouts.filter((p) => p.status === "PENDING" && Number.isInteger(p.amount) && p.amount > 0 && p.userId);
  const byUser = new Map();
  for (const p of pending) {
    const e = eligibility(members.get(String(p.userId)));
    if (e.status !== "ELIGIBLE") continue;
    const row = byUser.get(p.userId) || { userId: p.userId, username: p.username, amount: 0, payoutIds: [] };
    row.amount += p.amount; row.payoutIds.push(p.payoutId);
    byUser.set(p.userId, row);
  }
  const rows = [...byUser.values()].sort((a, b2) => b2.amount - a.amount);
  const cap = Number(env.MAX_PAYOUT_PER_BATCH || 0);
  if (cap) for (const r of rows) if (r.amount > cap) fail(409, `@${r.username} melebihi batas MAX_PAYOUT_PER_BATCH (${r.amount} > ${cap}); proses manual dulu`);
  const csv = ["userId,payoutInRobux", ...rows.map((r) => `${r.userId},${r.amount}`)].join("\r\n");
  return { csv, rows, total: rows.reduce((t, r) => t + r.amount, 0), skipped: pending.length - rows.reduce((t, r) => t + r.payoutIds.length, 0) };
}

// ---------- handler ----------
async function transaction(b) {
  const ok = typeof b.id === "string" && Number.isInteger(b.userId) && b.userId > 0 &&
    Number.isInteger(b.actualPrice) && b.actualPrice > 0 && Number.isInteger(b.timestamp);
  if (!ok) fail(400, "payload transaksi tidak valid");
  if (b.cashbackCenti !== b.actualPrice * PERCENT) fail(422, "cashback tidak sesuai harga aktual");
  const source = b.priceSource === "CATALOG" ? "CATALOG" : "RECEIPT"; // RECEIPT = harga aktual dari Roblox, CATALOG = harga katalog

  const dup = await findRow("TRANSACTIONS", b.id);
  if (dup !== -1) return { ok: true, duplicate: true };

  // 1) catat transaksi (harga aktual + cashback sebenarnya)
  await append("TRANSACTIONS", [
    b.id, iso(b.timestamp), b.userId, b.username, b.productId, b.productName,
    b.normalPrice ?? "", b.actualPrice, b.cashbackCenti / 100, source,
  ]);
  // 2) baris pemain di CASHBACK (dibuat sekali)
  if ((await findRow("CASHBACK", b.userId)) === -1) await append("CASHBACK", cashbackRow(b.userId, b.username));
  // 3) Discord: hanya harga normal katalog
  await discord(b);
  return { ok: true };
}


// Membership = lama menjadi anggota Community. Tanggal gabung diambil dari Open Cloud (jika ROBLOX_OPEN_CLOUD_KEY ada),
// jika tidak tersedia dipakai waktu pertama kali pemain terdeteksi sebagai anggota (Source = FIRST_SEEN).
async function membership(b) {
  if (!Number.isInteger(b.userId) || b.userId <= 0) fail(400, "payload membership tidak valid");
  let joinedAt = null, source = "";
  if (b.inGroup) {
    if (env.ROBLOX_OPEN_CLOUD_KEY && Number.isInteger(b.groupId)) {
      try {
        const filter = encodeURIComponent(`user == 'users/${b.userId}'`);
        const r = await fetch(`https://apis.roblox.com/cloud/v2/groups/${b.groupId}/memberships?maxPageSize=1&filter=${filter}`,
          { headers: { "x-api-key": env.ROBLOX_OPEN_CLOUD_KEY } });
        if (r.ok) {
          const m = ((await r.json()).groupMemberships || [])[0];
          if (m && m.createTime) { joinedAt = Math.floor(new Date(m.createTime).getTime() / 1000); source = "OPEN_CLOUD"; }
        } else console.error("opencloud", r.status, await r.text());
      } catch (e) { console.error("opencloud", e.message); }
    }
    if (!joinedAt && Number.isInteger(b.firstSeen)) { joinedAt = b.firstSeen; source = "FIRST_SEEN"; }
    if (!joinedAt) fail(400, "tanggal gabung tidak tersedia");
  }
  const joined = joinedAt ? iso(joinedAt) : "";
  const eligible = joinedAt ? iso(joinedAt + 14 * 86400) : "";
  const status = `=IF(INDEX($D:$D,ROW())="","NOT MEMBER",IF(INDEX($D:$D,ROW())<=NOW(),"ACTIVE","WAITING"))`;
  const row = [b.userId, b.username || "", joined, eligible, status, source];
  const r = await findRow("MEMBERSHIP", b.userId);
  if (r === -1) await append("MEMBERSHIP", row);
  else await put(`${q("MEMBERSHIP")}!A${r}:F${r}`, [row]);
  return { ok: true, joinedAt, source };
}


// Diagnostik admin: lihat respons Open Cloud mentah untuk satu pemain (untuk cek izin API key dan tanggal gabung)
async function membershipCheck(userId, groupId) {
  if (!env.ROBLOX_OPEN_CLOUD_KEY) return { configured: false, hint: "ROBLOX_OPEN_CLOUD_KEY belum diisi di Vercel" };
  const filter = encodeURIComponent(`user == 'users/${Number(userId)}'`);
  const r = await fetch(`https://apis.roblox.com/cloud/v2/groups/${Number(groupId)}/memberships?maxPageSize=1&filter=${filter}`,
    { headers: { "x-api-key": env.ROBLOX_OPEN_CLOUD_KEY } });
  return { configured: true, status: r.status, body: await r.json().catch(() => ({})) };
}

async function payoutRequest(b) {
  const ok = typeof b.payoutId === "string" && Number.isInteger(b.userId) && b.userId > 0 &&
    Number.isInteger(b.amount) && b.amount > 0 && Number.isInteger(b.createdAt);
  if (!ok) fail(400, "payload payout tidak valid");
  if ((await findRow("PAYOUT HISTORY", b.payoutId)) !== -1) return { ok: true, duplicate: true };
  await append("PAYOUT HISTORY", [b.payoutId, b.userId, b.username || "", b.amount, "PENDING", iso(b.createdAt), "", "", ""]);
  return { ok: true };
}

const readPayouts = async () =>
  (await get(`${q("PAYOUT HISTORY")}!A2:I`)).map((r, i) => ({
    row: i + 2, payoutId: r[0], userId: Number(r[1]), username: r[2], amount: Number(r[3]),
    status: r[4], requestedAt: r[5], doneAt: r[6] || "", doneBy: r[7] || "", robloxConfirmedAt: r[8] || "",
  }));

// Roblox: payout DONE yang belum dikonfirmasi, hanya untuk pemain yang sedang online di server
async function payoutUpdates(userIdsParam) {
  const ids = new Set(String(userIdsParam || "").split(",").map(Number).filter(Boolean));
  const list = (await readPayouts()).filter((p) => p.status === "DONE" && !p.robloxConfirmedAt && ids.has(p.userId));
  return { payouts: list.map((p) => ({ payoutId: p.payoutId, userId: p.userId, amount: p.amount, status: "DONE" })) };
}

async function payoutAck(b) {
  const p = (await readPayouts()).find((x) => x.payoutId === b.payoutId);
  if (!p || p.userId !== Number(b.userId) || p.status !== "DONE") fail(409, "payout tidak cocok");
  if (!p.robloxConfirmedAt) await put(`${q("PAYOUT HISTORY")}!I${p.row}`, [[iso(Math.floor(Date.now() / 1000))]]);
  return { ok: true };
}

// Admin: validasi lalu ubah PENDING -> DONE
async function adminDone(b) {
  const p = (await readPayouts()).find((x) => x.payoutId === b.payoutId);
  if (!p) fail(404, "payout tidak ditemukan");
  if (p.status === "DONE") return { ok: true, already: true };
  if (p.status !== "PENDING") fail(409, "status payout tidak valid");
  if (!Number.isInteger(p.amount) || p.amount <= 0 || !p.userId) fail(422, "data payout rusak");
  await put(`${q("PAYOUT HISTORY")}!E${p.row}`, [["DONE"]]);
  await put(`${q("PAYOUT HISTORY")}!G${p.row}:H${p.row}`, [[iso(Math.floor(Date.now() / 1000)), "admin"]]);
  return { ok: true };
}

async function cashbackOf(userId) {
  const r = await findRow("CASHBACK", userId);
  if (r === -1) return { userId: Number(userId), found: false, membership: eligibility((await memberships()).get(String(userId))) };
  const v = (await get(`${q("CASHBACK")}!A${r}:I${r}`))[0] || [];
  const member = eligibility((await memberships()).get(String(userId)));
  return { membership: member, found: true, userId: Number(v[0]), username: v[1], totalSpent: Number(v[2]), totalCashback: Number(v[3]),
    balance: Number(v[4]), pending: Number(v[5]), paidOut: Number(v[6]), purchases: Number(v[7]) };
}

async function transactionsOf(userId) {
  const rows = await get(`${q("TRANSACTIONS")}!A2:I`);
  return { transactions: rows.filter((r) => String(r[2]) === String(userId)).slice(-50).map((r) => ({
    id: r[0], time: r[1], product: r[5], normalPrice: r[6], actualPrice: Number(r[7]), cashback: Number(r[8]), priceSource: r[9] || "" })) };
}

module.exports = async (req, res) => {
  try {
    const url = new URL(req.url, "http://x");
    const path = url.pathname.replace(/^\/api/, "").replace(/\/$/, "") || "/";
    const roblox = safeEq(req.headers["x-api-key"], env.ROBLOX_API_KEY);
    const admin = safeEq(req.headers["x-admin-key"], env.ADMIN_PASSWORD);
    const body = req.body && typeof req.body === "object" ? req.body : {};
    const M = req.method;
    const need = (cond) => { if (!cond) fail(401, "unauthorized"); };

    if (M === "GET" && path === "/health") return res.json({ ok: true });
    if (M === "POST" && path === "/setup") { need(admin); return res.json(await setup()); }
    if (M === "POST" && path === "/transaction") { need(roblox); return res.json(await transaction(body)); }
    if (M === "POST" && path === "/membership") { need(roblox); return res.json(await membership(body)); }
    if (M === "POST" && path === "/payout/request") { need(roblox); return res.json(await payoutRequest(body)); }
    if (M === "GET" && path === "/payout/updates") { need(roblox); return res.json(await payoutUpdates(url.searchParams.get("userIds"))); }
    if (M === "POST" && path === "/payout/ack") { need(roblox); return res.json(await payoutAck(body)); }
    if (M === "GET" && path === "/cashback") { need(roblox || admin); return res.json(await cashbackOf(url.searchParams.get("userId"))); }
    if (M === "GET" && path === "/transactions") { need(roblox || admin); return res.json(await transactionsOf(url.searchParams.get("userId"))); }
    if (M === "GET" && path === "/admin/membership-check") { need(admin); return res.json(await membershipCheck(url.searchParams.get("userId"), url.searchParams.get("groupId"))); }
    if (M === "GET" && path === "/admin/payouts") { need(admin); return res.json(await adminPayouts()); }
    if (M === "POST" && path === "/admin/payout/done-bulk") { need(admin); return res.json(await adminDoneBulk(body)); }
    if (M === "GET" && path === "/admin/payout/prepare-csv") { need(admin); return res.json(await preparePayoutCsv()); }
    if (M === "GET" && path === "/top-spenders") { need(roblox || admin); return res.json(await topSpenders(url.searchParams.get("limit"))); }
    if (M === "POST" && path === "/admin/payout/done") { need(admin); return res.json(await adminDone(body)); }
    fail(404, "not found");
  } catch (e) {
    console.error(e);
    res.status(e.status || 500).json({ ok: false, error: e.message });
  }
};
