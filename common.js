// Phần dùng chung của trang nhân viên (index.html) và trang quản trị (admin/index.html).
// Sửa file này hoặc app.css xong thì chạy: node tests/stamp.js
// (đổi số phiên bản trong 2 trang, để máy đang mở không dùng bản cũ trong bộ nhớ đệm)

// Dán URL Web App của Apps Script (kết thúc bằng /exec) vào đây
const API_URL = "https://script.google.com/macros/s/AKfycbxuwQMfw-qKAwutV8hOkDbmUa1zbR3XGbYfS9e-GjAJ9hvkp5Yrg2eWg4ubjQEM2lxh/exec";

// Gửi request tới Apps Script. Dùng text/plain để tránh lỗi CORS preflight.
async function callApi(action, data = {}) {
  const res = await fetch(API_URL, {
    method: "POST",
    headers: { "Content-Type": "text/plain;charset=utf-8" },
    body: JSON.stringify(Object.assign({ action: action }, data))
  });
  if (!res.ok) throw new Error("HTTP " + res.status);
  return res.json();
}

const $ = (id) => document.getElementById(id);
const esc = (s) => String(s == null ? "" : s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const vibrate = (p) => { try { if (navigator.vibrate) navigator.vibrate(p); } catch (e) {} };
const store = {
  get(k) { try { return localStorage.getItem(k); } catch (e) { return null; } },
  set(k, v) { try { localStorage.setItem(k, v); } catch (e) {} }
};
const clock = (t) => { const d = t ? new Date(t) : new Date(); return String(d.getHours()).padStart(2, "0") + ":" + String(d.getMinutes()).padStart(2, "0"); };

// Tên nhân viên viết thống nhất (server cũng theo quy tắc này): in hoa, gộp khoảng trắng, dấu dựng sẵn
const cleanName = (s) => String(s || "").normalize("NFC").replace(/\s+/g, " ").replace(/^[=+\-@\s]+/, "").trim().toUpperCase();

// Khu vực làm việc: tên hiển thị, tiền tố mã kệ, màu chủ đạo
const AREAS = {
  1: { name: "Tầng 1", prefix: "S10", color: "#0b6bcb" },
  2: { name: "Tầng 2", prefix: "S15", color: "#7c3aed" },
  3: { name: "Khu L10", prefix: "L10", color: "#0f766e" }
};

// ---------- DỮ LIỆU THÙNG ----------
function setSync(state, text) {
  $("sync").dataset.s = state;
  $("syncText").textContent = text;
}

// Gom các dòng trên Sheet thành từng thùng
function groupBoxes(rawItems) {
  const map = {};
  for (const item of rawItems) {
    const id = item.boxId;
    if (!map[id]) {
      map[id] = { boxId: id, inboundNo: item.inboundNo, bin: item.bin, operator: item.operator, updatedTime: item.updatedTime, totalQty: 0, skuCount: 0, items: [] };
    }
    map[id].totalQty += item.qty;
    map[id].skuCount += 1;
    map[id].items.push(item);
  }
  // Các dòng của cùng một thùng mà vị trí kệ khác nhau trên Sheet (thường do sửa tay) -> cần kiểm tra
  Object.values(map).forEach((b) => { b.mixed = new Set(b.items.map((it) => String(it.bin || "").trim().toUpperCase())).size > 1; });
  return map;
}

// Tổng số hộp giày của các thùng, và bao nhiêu hộp đã lên kệ
function countPairs(list) {
  const sum = (boxes) => boxes.reduce((n, b) => n + b.totalQty, 0);
  return { total: sum(list), done: sum(list.filter((b) => b.bin)) };
}

// ---------- THÙNG CHƯA LÊN KỆ + CẦN KIỂM TRA ----------
const BIN_RE = new RegExp("^(" + Object.values(AREAS).map((a) => a.prefix).join("|") + ")\\d{6}$", "i");
const byBoxId = (a, b) => a.boxId.localeCompare(b.boxId, undefined, { numeric: true });

// Thùng chưa lên kệ (nhóm theo đơn nhập) và thùng cần kiểm tra.
// extra: [{ b, why }] các thùng cần kiểm tra mà chỉ trang gọi mới biết
function missingSummary(list, extra) {
  const missing = list.filter((b) => !b.bin);
  const check = [];
  const seen = {};
  const add = (b, why) => { if (!seen[b.boxId]) { seen[b.boxId] = 1; check.push({ b: b, why: why }); } };
  list.forEach((b) => {
    if (b.bin && !BIN_RE.test(b.bin)) add(b, `Vị trí kệ "${b.bin}" sai định dạng`);
    else if (b.mixed) add(b, "Các dòng của thùng có vị trí kệ khác nhau trên Sheet");
  });
  (extra || []).forEach((c) => add(c.b, c.why));
  check.sort((x, y) => byBoxId(x.b, y.b));

  const groups = {};
  missing.forEach((b) => { const k = b.inboundNo || "(không có đơn nhập)"; (groups[k] = groups[k] || []).push(b); });
  const grouped = Object.keys(groups).sort().map((k) => [k, groups[k].sort(byBoxId)]);
  return { missing: missing, check: check, groups: grouped };
}

// onPick: chạm vào thùng thì làm gì; không truyền thì chỉ để xem
function renderMissingLists(data, total, onPick) {
  const tag = onPick ? "button" : "div";
  const row = (b, pill, meta) => `
    <${tag} class="row${onPick ? "" : " row-static"}" data-id="${esc(b.boxId)}">
      <span class="row-main">
        <span class="row-id">${esc(b.boxId)}</span>
        <span class="row-meta">${meta}</span>
      </span>
      ${pill}
    </${tag}>`;

  $("missCheck").innerHTML = data.check.length
    ? `<div class="grp-head warn"><span>⚠️ Cần kiểm tra</span><span>${data.check.length} thùng</span></div>
       <div class="results">${data.check.map((c) => row(c.b,
         `<span class="pill pill-warn">${esc(c.b.bin || "Lỗi")}</span>`, esc(c.why))).join("")}</div>`
    : "";

  $("missList").innerHTML = data.missing.length
    ? data.groups.map(([k, list]) => `
        <div class="grp-head"><span>${esc(k)}</span><span>${list.length} thùng</span></div>
        <div class="results">${list.map((b) => row(b,
          `<span class="pill pill-empty">Chưa lên kệ</span>`, `${b.totalQty} hộp · ${b.skuCount} mã`)).join("")}</div>`).join("")
    : (total ? `<div class="all-done">🎉 Tất cả thùng đã lên kệ</div>` : "");

  if (onPick) {
    ["missCheck", "missList"].forEach((id) => $(id).querySelectorAll(".row").forEach((el) => { el.onclick = () => onPick(el.dataset.id); }));
  }
}

function missingReport(data, total, fileName) {
  const d = new Date();
  const lines = [`Thùng chưa lên kệ: ${data.missing.length}/${total} (${clock()} ${d.getDate()}/${d.getMonth() + 1})`];
  if (fileName) lines.unshift(`File: ${fileName}`);
  data.groups.forEach(([k, list]) => lines.push(`${k} (${list.length}): ${list.map((b) => b.boxId).join(", ")}`));
  if (data.check.length) {
    lines.push("", `Cần kiểm tra: ${data.check.length}`);
    data.check.forEach((c) => lines.push(`${c.b.boxId}: ${c.why}`));
  }
  return lines.join("\n");
}

// ---------- CHIA SẺ ----------
// Điện thoại: mở bảng chia sẻ (Zalo, tin nhắn…); máy tính: sao chép vào bộ nhớ tạm
function shareText(text, btn, btnLabel) {
  const done = (label) => {
    btn.textContent = label;
    setTimeout(() => { btn.textContent = btnLabel; }, 1500);
  };
  if (navigator.share) {
    navigator.share({ text: text }).then(() => done("✓ Đã gửi"), () => {});
    return;
  }
  if (navigator.clipboard && navigator.clipboard.writeText) {
    navigator.clipboard.writeText(text).then(() => done("✓ Đã sao chép"), () => copyFallback(text, done));
    return;
  }
  copyFallback(text, done);
}

function copyFallback(text, done) {
  const ta = document.createElement("textarea");
  ta.value = text;
  ta.setAttribute("readonly", "");
  ta.style.position = "fixed";
  ta.style.opacity = "0";
  document.body.appendChild(ta);
  ta.select();
  let ok = false;
  try { ok = document.execCommand("copy"); } catch (e) {}
  ta.remove();
  if (ok) done("✓ Đã sao chép");
  else alertDlg("Nội dung cần gửi", text, "📋");
}

// ---------- HỘP THOẠI ----------
function openDialog(opt) {
  $("dlgIcon").textContent = opt.icon || "";
  $("dlgTitle").textContent = opt.title || "";
  $("dlgBody").innerHTML = esc(opt.body || "").replace(/\n/g, "<br>");
  const inp = $("dlgInput");
  inp.hidden = !opt.input;
  inp.value = "";
  if (opt.input) { inp.type = opt.input.type || "text"; inp.placeholder = opt.input.placeholder || ""; }
  const acts = $("dlgActions");
  acts.innerHTML = "";
  const run = (a) => { const v = inp.value; closeDialog(); if (a.fn) a.fn(v); };
  (opt.actions || []).forEach((a) => {
    const b = document.createElement("button");
    b.className = "btn btn-" + (a.kind || "ghost");
    b.textContent = a.label;
    b.onclick = () => run(a);
    acts.appendChild(b);
  });
  inp.onkeydown = (e) => {
    if (e.key !== "Enter") return;
    const p = (opt.actions || []).find((a) => a.kind === "primary");
    if (p) run(p);
  };
  $("dlg").hidden = false;
  if (opt.input) setTimeout(() => inp.focus(), 80);
}
function closeDialog() {
  $("dlg").hidden = true;
}
function alertDlg(title, body, icon, onOk) {
  openDialog({ icon: icon || "ℹ️", title: title, body: body, actions: [{ label: "Đã hiểu", kind: "primary", fn: onOk }] });
}
function confirmDlg(title, body, icon, okLabel, onOk, onCancel) {
  openDialog({ icon: icon, title: title, body: body, actions: [
    { label: "Huỷ", kind: "ghost", fn: onCancel },
    { label: okLabel, kind: "danger", fn: onOk }
  ] });
}

// Phím Esc: bấm hộ nút Huỷ (hoặc nút duy nhất). Trả về true nếu có hộp thoại đang mở.
function escapeDialog() {
  if ($("dlg").hidden) return false;
  const btn = $("dlgActions").querySelector(".btn-ghost") || $("dlgActions").querySelector(".btn");
  if (btn) btn.click();
  return true;
}
