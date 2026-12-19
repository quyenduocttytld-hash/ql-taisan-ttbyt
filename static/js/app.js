const STATE = {
  stations: [],
  equipment: [],
  disposalTab: "Chờ thanh lý",
  ocrAnalysis: null,
  currentView: "dashboard",
  fiscalYear: 2026,
  fiscalYearsMap: {},
  circular22: null,
  c22SelectedIds: new Set(),
  tieuchi: {
    tc14: { items: [], activeForm: null, saveTimer: null },
    tc16: { items: [], activeForm: null, saveTimer: null },
  },
  qr: {
    networkConfig: null,
    items: [],
    selectedIds: new Set(),
    cacheBust: Date.now(),
  },
};

function getGlobalFiscalYear() {
  const el = document.getElementById("globalYearFilter");
  return el ? Number(el.value || 2026) : (STATE.fiscalYear || 2026);
}

function getDefaultDateForYear(yr) {
  const now = new Date();
  const mm = String(now.getMonth() + 1).padStart(2, "0");
  const dd = String(now.getDate()).padStart(2, "0");
  return `${yr || getGlobalFiscalYear()}-${mm}-${dd}`;
}

function syncAllDatePickersToYear() {
  const defDate = getDefaultDateForYear(STATE.fiscalYear);
  ["ocrNgayThucHien", "vcNgayLap", "reportDocDate", "tc14DocDate", "tc16DocDate"].forEach((id) => {
    const el = document.getElementById(id);
    if (el) el.value = defDate;
  });
}

async function loadFiscalYears() {
  try {
    const res = await apiFetch("/api/fiscal-years");
    const map = {};
    (res.items || []).forEach((it) => { map[Number(it.year)] = it; });
    STATE.fiscalYearsMap = map;
    updateFiscalYearUI();
  } catch (err) {
    console.warn("loadFiscalYears:", err);
  }
}

function updateFiscalYearUI() {
  const fy = STATE.fiscalYear;
  const info = STATE.fiscalYearsMap[fy] || { year: fy, status: "open", closed_at: "", closed_by: "" };
  const isLocked = info.status === "locked";
  const lbl = document.getElementById("fyStatusLabel");
  const badge = document.getElementById("fyStatusBadge");
  const note = document.getElementById("fyStatusNote");
  const btnClose = document.getElementById("btnCloseFiscalYear");
  const btnUnlock = document.getElementById("btnUnlockFiscalYear");

  if (lbl) lbl.textContent = `Kỳ làm việc năm ${fy}`;
  if (badge) {
    badge.textContent = isLocked ? "Đã chốt sổ - Chỉ xem" : "Đang mở";
    badge.className = isLocked ? "badge badge-warning" : "badge badge-success";
  }
  if (note) {
    note.textContent = isLocked
      ? `Kỳ năm ${fy} đã chốt sổ lúc ${info.closed_at || "--"} bởi ${info.closed_by || "admin"}. Dữ liệu gốc được khóa chống chỉnh sửa/xóa nhầm.`
      : `Dữ liệu thống kê, thiết bị, bảo dưỡng và kho biểu mẫu đang lọc hiển thị theo năm ${fy}.`;
  }
  if (btnClose) btnClose.classList.toggle("hidden", fy !== 2026 || isLocked);
  if (btnUnlock) btnUnlock.classList.toggle("hidden", !isLocked);
}

function onGlobalYearChange() {
  STATE.fiscalYear = getGlobalFiscalYear();
  syncAllDatePickersToYear();
  updateFiscalYearUI();
  refreshCurrentView();
}

async function closeFiscalYear2026() {
  if (!confirm("Xác nhận CHỐT SỔ NĂM 2026 & CHUYỂN KỲ 2027?\n\n• Toàn bộ dữ liệu năm 2026 sẽ được khóa (Chỉ xem).\n• Danh sách thiết bị còn sử dụng (cùng giá trị còn lại sau hao mòn) sẽ tự động kết chuyển sang làm số dư đầu kỳ năm 2027.\n• Biểu mẫu năm 2027 được khởi tạo mới sạch sẽ.")) {
    return;
  }
  try {
    const res = await apiFetch("/api/fiscal-years/close-and-rollover", {
      method: "POST",
      body: JSON.stringify({ from_year: 2026, to_year: 2027 }),
    });
    showToast(`Đã chốt sổ 2026 và kết chuyển ${res.carried_count} thiết bị sang kỳ 2027!`);
    await loadFiscalYears();
    const sel = document.getElementById("globalYearFilter");
    if (sel) sel.value = "2027";
    onGlobalYearChange();
  } catch (err) {
    showToast(err.message || "Không thể chốt sổ năm 2026.", true);
  }
}

async function unlockActiveFiscalYear() {
  const fy = STATE.fiscalYear;
  if (!confirm(`Quản trị viên xác nhận MỞ KHÓA kỳ làm việc năm ${fy} để cho phép chỉnh sửa?`)) return;
  try {
    await apiFetch(`/api/fiscal-years/${fy}/unlock`, { method: "POST" });
    showToast(`Đã mở khóa kỳ làm việc năm ${fy}.`);
    await loadFiscalYears();
    refreshCurrentView();
  } catch (err) {
    showToast(err.message || "Không thể mở khóa kỳ.", true);
  }
}

const VIEW_TITLES = {
  dashboard: "Tổng quan & Thống kê toàn trạm",
  equipment: "Quản lý Trang thiết bị Y tế & Tài sản",
  "qr-labels": "Tạo Mã QR Động (LAN) & In Tem Nhãn Hàng Loạt",
  circular22: "Đối chiếu Danh mục Thông tư 22/2026/TT-BYT",
  tc14: "Chỉ tiêu 14 - Trang thiết bị y tế (TTB)",
  tc16: "Chỉ tiêu 16 - Bảo trì, Bảo dưỡng & Sửa chữa",
  stations: "Quản lý 3 Điểm trạm & Điều chuyển",
  maintenance: "Quản lý Bảo trì & Sửa chữa",
  disposal: "Quản lý Thanh lý tài sản",
  ocr: "Nhập nhiều File & OCR Tự động",
  vouchers: "Biểu mẫu Kiểm nhập, Nhập/Xuất, Kiểm kê & Điều chuyển",
  reports: "Báo cáo tổng hợp & Xuất Excel / PDF / Word",
  system: "Nhật ký hệ thống, Tài khoản & Sao lưu",
  guide: "Hướng dẫn sử dụng Hệ thống",
};

function fmtMoney(val) {
  if (val === null || val === undefined || val === "") return "Chưa có dữ liệu";
  const num = Number(val);
  if (Number.isNaN(num)) return String(val);
  return num.toLocaleString("vi-VN");
}

function escapeHtml(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function showToast(msg, isError = false) {
  const box = document.getElementById("toastContainer");
  const el = document.createElement("div");
  el.className = `toast ${isError ? "err" : "ok"}`;
  el.textContent = msg;
  box.appendChild(el);
  setTimeout(() => el.remove(), 4500);
}

async function apiFetch(url, options = {}) {
  const res = await fetch(url, options);
  if (res.status === 401) {
    window.location.href = "/login";
    throw new Error("Hết phiên đăng nhập");
  }
  const contentType = res.headers.get("content-type") || "";
  if (contentType.includes("application/json")) {
    const data = await res.json();
    if (!res.ok) throw new Error(data.detail || "Có lỗi xảy ra khi xử lý yêu cầu.");
    return data;
  }
  if (!res.ok) throw new Error("Có lỗi xảy ra.");
  return res;
}

function applyRolePermissions() {
  const role = window.CURRENT_USER.role;
  if (role === "viewer") {
    document.querySelectorAll(".write-only").forEach((el) => el.classList.add("hidden"));
  }
  if (role !== "admin") {
    document.querySelectorAll(".admin-only").forEach((el) => el.classList.add("hidden"));
  }
}

function toggleSidebar() {
  document.getElementById("sidebar").classList.toggle("open");
}

function closeModal(id) {
  document.getElementById(id).classList.add("hidden");
}

function openModal(id) {
  document.getElementById(id).classList.remove("hidden");
}

function getGlobalStationId() {
  return document.getElementById("globalStationFilter").value;
}

function switchView(view) {
  STATE.currentView = view;
  document.querySelectorAll(".view-section").forEach((s) => s.classList.add("hidden"));
  document.getElementById(`view-${view}`).classList.remove("hidden");
  document.querySelectorAll(".nav-item").forEach((b) => {
    b.classList.toggle("active", b.dataset.view === view);
  });
  document.getElementById("pageHeading").textContent = VIEW_TITLES[view] || "";
  document.getElementById("sidebar").classList.remove("open");
  refreshCurrentView();
}

function onGlobalStationChange() {
  refreshCurrentView();
}

function refreshCurrentView() {
  const v = STATE.currentView;
  if (v === "dashboard") loadDashboard();
  else if (v === "equipment") loadEquipment();
  else if (v === "qr-labels") loadQrLabelsView();
  else if (v === "circular22") loadCircular22();
  else if (v === "tc14") loadTieuChiCatalog("tc14");
  else if (v === "tc16") loadTieuChiCatalog("tc16");
  else if (v === "stations") loadStationsView();
  else if (v === "maintenance") loadMaintenance();
  else if (v === "disposal") loadDisposal();
  else if (v === "ocr") loadDocumentsHistory();
  else if (v === "vouchers") loadVoucherPreview();
  else if (v === "reports") loadReportPreview();
  else if (v === "system") loadSystemView();
}

function statusBadge(st) {
  const map = {
    "Đang sử dụng tốt": "badge-good",
    "Đang sử dụng nhưng cần sửa chữa": "badge-repair",
    "Hư hỏng": "badge-broken",
    "Không còn nhu cầu sử dụng": "badge-unused",
    "Chờ thanh lý": "badge-wait-disp",
    "Đã thanh lý": "badge-disposed",
    "Đang bảo dưỡng": "badge-maint",
  };
  return `<span class="badge ${map[st] || "badge-unused"}">${escapeHtml(st)}</span>`;
}

// ---------------- Stations ----------------
async function loadStations() {
  const data = await apiFetch("/api/stations");
  STATE.stations = data.items || [];

  const globalSel = document.getElementById("globalStationFilter");
  const curGlobal = globalSel.value;
  globalSel.innerHTML = `<option value="">Tất cả 3 điểm trạm (Tổng hợp)</option>` +
    STATE.stations.map((s) => `<option value="${s.id}">${escapeHtml(s.ten_diem_tram)}</option>`).join("");
  globalSel.value = curGlobal;

  ["eqDiemTram", "ocrDefaultStation", "trDestStation"].forEach((id) => {
    const el = document.getElementById(id);
    if (el) {
      el.innerHTML = STATE.stations.map((s) => `<option value="${s.id}">${escapeHtml(s.ten_diem_tram)}</option>`).join("");
    }
  });
}

async function loadStationsView() {
  await loadStations();
  const dash = await apiFetch("/api/dashboard");
  const byId = {};
  (dash.theo_diem_tram || []).forEach((s) => { byId[s.id] = s; });

  document.getElementById("stationTableBody").innerHTML = STATE.stations.map((s) => {
    const st = byId[s.id] || { so_dau_muc: 0, tong_so_luong: 0, tong_nguyen_gia: 0 };
    return `
      <tr>
        <td><code>${escapeHtml(s.ma_diem_tram)}</code></td>
        <td><strong>${escapeHtml(s.ten_diem_tram)}</strong></td>
        <td>${escapeHtml(s.dia_chi)}</td>
        <td>${escapeHtml(s.ghi_chu)}</td>
        <td class="text-right">${st.so_dau_muc}</td>
        <td class="text-right">${st.tong_so_luong}</td>
        <td class="text-right"><strong>${fmtMoney(st.tong_nguyen_gia)}</strong></td>
        <td>
          ${window.CURRENT_USER.role !== "viewer" ? `<button class="btn btn-sm btn-outline" onclick="openStationModal(${s.id})">Sửa tên</button>` : ""}
        </td>
      </tr>
    `;
  }).join("");

  const trData = await apiFetch("/api/transfers");
  document.getElementById("transferHistoryBody").innerHTML = (trData.items || []).map((t) => `
    <tr>
      <td>${escapeHtml(t.thoi_gian)}</td>
      <td><code>${escapeHtml(t.ma_tai_san)}</code></td>
      <td>${escapeHtml(t.ten_thiet_bi)}</td>
      <td>${escapeHtml(t.tu_diem_tram_ten)}</td>
      <td><strong>${escapeHtml(t.den_diem_tram_ten)}</strong></td>
      <td>${escapeHtml(t.vi_tri_moi || "-")} / ${escapeHtml(t.nguoi_phu_trach_moi || "-")}</td>
      <td>${escapeHtml(t.ly_do || "-")}</td>
      <td>${escapeHtml(t.nguoi_thuc_hien)}</td>
    </tr>
  `).join("") || `<tr><td colspan="8" class="text-center text-muted">Chưa có lịch sử điều chuyển.</td></tr>`;
}

function openStationModal(id = null) {
  if (id) {
    const st = STATE.stations.find((x) => x.id === id);
    document.getElementById("stModalTitle").textContent = "Chỉnh sửa tên Điểm trạm";
    document.getElementById("stId").value = st.id;
    document.getElementById("stCode").value = st.ma_diem_tram;
    document.getElementById("stCode").disabled = true;
    document.getElementById("stName").value = st.ten_diem_tram;
    document.getElementById("stAddr").value = st.dia_chi || "";
    document.getElementById("stNote").value = st.ghi_chu || "";
  } else {
    document.getElementById("stModalTitle").textContent = "Thêm Điểm trạm mới";
    document.getElementById("stId").value = "";
    document.getElementById("stCode").value = "";
    document.getElementById("stCode").disabled = false;
    document.getElementById("stName").value = "";
    document.getElementById("stAddr").value = "Phường Langbiang – Đà Lạt";
    document.getElementById("stNote").value = "";
  }
  openModal("stationModal");
}

async function saveStation() {
  const id = document.getElementById("stId").value;
  const payload = {
    ma_diem_tram: document.getElementById("stCode").value.trim(),
    ten_diem_tram: document.getElementById("stName").value.trim(),
    dia_chi: document.getElementById("stAddr").value.trim(),
    ghi_chu: document.getElementById("stNote").value.trim(),
  };
  try {
    if (id) {
      await apiFetch(`/api/stations/${id}`, {
        method: "PUT",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload),
      });
      showToast("Đã cập nhật tên điểm trạm.");
    } else {
      await apiFetch("/api/stations", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload),
      });
      showToast("Đã thêm điểm trạm mới.");
    }
    closeModal("stationModal");
    await loadStations();
    loadStationsView();
  } catch (err) {
    showToast(err.message, true);
  }
}

// ---------------- Dashboard ----------------
async function loadDashboard() {
  const tramId = getGlobalStationId();
  const params = new URLSearchParams({ fiscal_year: String(STATE.fiscalYear) });
  if (tramId) params.set("diem_tram_id", tramId);
  try {
    const data = await apiFetch(`/api/dashboard?${params.toString()}`);
    if (data.fiscal_year) {
      STATE.fiscalYearsMap[Number(data.fiscal_year.year)] = data.fiscal_year;
      updateFiscalYearUI();
    }
    const tq = data.tong_quan;
    const remStr = tq.tong_gia_tri_con_lai !== null
      ? `${fmtMoney(tq.tong_gia_tri_con_lai)} đ (${tq.so_thiet_bi_co_khau_hao} TB có dữ liệu)`
      : "Chưa có dữ liệu hao mòn";

    document.getElementById("kpiGrid").innerHTML = `
      <div class="kpi-card">
        <div class="kpi-label">Tổng thiết bị (Đầu mục / SL)</div>
        <div class="kpi-value">${tq.so_dau_muc} / ${tq.tong_so_luong}</div>
        <div class="kpi-sub">Đang sử dụng: ${tq.so_con_su_dung}</div>
      </div>
      <div class="kpi-card teal">
        <div class="kpi-label">Tổng nguyên giá thiết bị</div>
        <div class="kpi-value">${fmtMoney(tq.tong_nguyen_gia)} đ</div>
        <div class="kpi-sub">Giá trị còn lại: ${remStr}</div>
      </div>
      <div class="kpi-card green">
        <div class="kpi-label">Thiết bị còn sử dụng</div>
        <div class="kpi-value">${tq.so_con_su_dung}</div>
        <div class="kpi-sub">${tq.dau_muc_con_su_dung} đầu mục</div>
      </div>
      <div class="kpi-card red">
        <div class="kpi-label">Thiết bị hư hỏng</div>
        <div class="kpi-value">${tq.so_hu_hong}</div>
        <div class="kpi-sub">${tq.dau_muc_hu_hong} đầu mục</div>
      </div>
      <div class="kpi-card amber">
        <div class="kpi-label">Chờ thanh lý / Đã thanh lý</div>
        <div class="kpi-value">${tq.so_cho_thanh_ly} / ${tq.so_da_thanh_ly}</div>
        <div class="kpi-sub">${tq.dau_muc_cho_thanh_ly} chờ • ${tq.dau_muc_da_thanh_ly} đã TL</div>
      </div>
    `;

    const maxStationVal = Math.max(1, ...(data.theo_diem_tram || []).map((x) => x.tong_nguyen_gia));
    document.getElementById("stationChart").innerHTML = (data.theo_diem_tram || []).map((s) => {
      const pct = Math.round((s.tong_nguyen_gia / maxStationVal) * 100);
      return `
        <div class="chart-bar-row">
          <div class="chart-bar-meta">
            <span><strong>${escapeHtml(s.ten_diem_tram)}</strong> (${s.so_dau_muc} mục • ${s.tong_so_luong} SL)</span>
            <strong>${fmtMoney(s.tong_nguyen_gia)} đ</strong>
          </div>
          <div class="chart-bar-track"><div class="chart-bar-fill" style="width:${pct}%"></div></div>
        </div>
      `;
    }).join("");

    const maxStQty = Math.max(1, ...(data.theo_tinh_trang || []).map((x) => x.so_luong));
    document.getElementById("statusChart").innerHTML = (data.theo_tinh_trang || []).map((s) => {
      const pct = Math.round((s.so_luong / maxStQty) * 100);
      return `
        <div class="chart-bar-row">
          <div class="chart-bar-meta">
            <span>${statusBadge(s.tinh_trang)}</span>
            <strong>${s.so_luong} SL (${s.so_dau_muc} mục)</strong>
          </div>
          <div class="chart-bar-track"><div class="chart-bar-fill" style="width:${pct}%; background:var(--accent);"></div></div>
        </div>
      `;
    }).join("");

    document.getElementById("groupSummaryBody").innerHTML = (data.theo_nhom_tai_san || []).map((g) => `
      <tr>
        <td>${escapeHtml(g.nhom_thiet_bi)}</td>
        <td class="text-right">${g.so_dau_muc}</td>
        <td class="text-right">${g.tong_so_luong}</td>
        <td class="text-right"><strong>${fmtMoney(g.tong_nguyen_gia)}</strong></td>
      </tr>
    `).join("") || `<tr><td colspan="4" class="text-center text-muted">Chưa có thiết bị nào trong CSDL.</td></tr>`;

    document.getElementById("maintAlertBody").innerHTML = (data.canh_bao_bao_duong || []).map((a) => `
      <tr>
        <td><code>${escapeHtml(a.ma_tai_san)}</code></td>
        <td>${escapeHtml(a.ten_thiet_bi)}</td>
        <td>${escapeHtml(a.ten_diem_tram)}</td>
        <td><span class="badge badge-repair">${escapeHtml(a.lich_bao_duong_tiep_theo)}</span></td>
      </tr>
    `).join("") || `<tr><td colspan="4" class="text-center text-muted">Không có lịch bảo dưỡng sắp đến hạn.</td></tr>`;
  } catch (err) {
    showToast(err.message, true);
  }
}

// ---------------- Equipment ----------------
async function loadEquipment() {
  const params = new URLSearchParams({ fiscal_year: String(STATE.fiscalYear) });
  const tramId = getGlobalStationId();
  if (tramId) params.set("diem_tram_id", tramId);
  const st = document.getElementById("eqStatusFilter").value;
  if (st) params.set("tinh_trang", st);
  const grp = document.getElementById("eqGroupFilter").value;
  if (grp) params.set("nhom_thiet_bi", grp);
  const q = document.getElementById("eqSearch").value.trim();
  if (q) params.set("q", q);

  try {
    const data = await apiFetch(`/api/equipment?${params.toString()}`);
    STATE.equipment = data.items || [];
    const canWrite = window.CURRENT_USER.role !== "viewer";

    document.getElementById("equipmentTableBody").innerHTML = STATE.equipment.map((eq) => {
      const remText = eq.co_du_lieu_khau_hao ? `${fmtMoney(eq.gia_tri_con_lai)} đ` : `<span class="text-muted">Chưa có căn cứ</span>`;
      return `
        <tr>
          <td><code>${escapeHtml(eq.ma_tai_san)}</code></td>
          <td><strong>${escapeHtml(eq.ten_thiet_bi)}</strong><div class="text-muted">${escapeHtml(eq.hang_san_xuat)}</div></td>
          <td>${escapeHtml(eq.nhom_thiet_bi)}<div class="text-muted">${escapeHtml(eq.model || "-")} / ${escapeHtml(eq.so_serial || "-")}</div></td>
          <td>${escapeHtml(eq.ten_diem_tram)}<div class="text-muted">${escapeHtml(eq.vi_tri_su_dung || "-")}</div></td>
          <td class="text-right">${eq.so_luong} ${escapeHtml(eq.don_vi_tinh)}</td>
          <td class="text-right">${fmtMoney(eq.don_gia)}</td>
          <td class="text-right"><strong>${fmtMoney(eq.thanh_tien)}</strong></td>
          <td>${remText}</td>
          <td>${statusBadge(eq.tinh_trang)}</td>
          <td class="no-print" style="white-space:nowrap;">
            <a class="btn btn-sm btn-outline" href="/thiet-bi/${eq.id}" target="_blank" title="Mở trang hồ sơ trọn bộ (quét QR)">📱 Hồ sơ</a>
            <button class="btn btn-sm btn-outline" onclick="viewEquipmentDetail(${eq.id})">Xem</button>
            ${canWrite ? `
              <button class="btn btn-sm btn-primary" onclick="openEquipmentModal(${eq.id})">Sửa</button>
              <button class="btn btn-sm btn-teal" onclick="openTransferModal(${eq.id})">Chuyển trạm</button>
            ` : ""}
          </td>
        </tr>
      `;
    }).join("") || `<tr><td colspan="10" class="text-center text-muted">Không có thiết bị phù hợp.</td></tr>`;
  } catch (err) {
    showToast(err.message, true);
  }
}

function recalcThanhTien() {
  const sl = parseFloat(document.getElementById("eqSoLuong").value || "0");
  const dg = parseFloat(document.getElementById("eqDonGia").value || "0");
  document.getElementById("eqThanhTienPreview").value = `${fmtMoney(Math.round(sl * dg))} VNĐ`;
}

function toggleDepFields() {
  const checked = document.getElementById("eqHasDep").checked;
  document.getElementById("depFieldsBox").classList.toggle("hidden", !checked);
}

function openEquipmentModal(id = null) {
  document.getElementById("equipmentForm").reset();
  document.getElementById("eqId").value = "";
  document.getElementById("eqHasDep").checked = false;
  toggleDepFields();

  if (id) {
    const eq = STATE.equipment.find((x) => x.id === id);
    if (!eq) return;
    document.getElementById("eqModalTitle").textContent = `Cập nhật thiết bị: ${eq.ma_tai_san}`;
    document.getElementById("eqId").value = eq.id;
    document.getElementById("eqMa").value = eq.ma_tai_san;
    document.getElementById("eqTen").value = eq.ten_thiet_bi;
    document.getElementById("eqNhom").value = eq.nhom_thiet_bi;
    document.getElementById("eqChungLoai").value = eq.chung_loai || "";
    document.getElementById("eqHang").value = eq.hang_san_xuat || "";
    document.getElementById("eqModel").value = eq.model || "";
    document.getElementById("eqSerial").value = eq.so_serial || "";
    document.getElementById("eqNuoc").value = eq.nuoc_san_xuat || "";
    document.getElementById("eqDvt").value = eq.don_vi_tinh || "Cái";
    document.getElementById("eqSoLuong").value = eq.so_luong;
    document.getElementById("eqDonGia").value = eq.don_gia;
    document.getElementById("eqNguon").value = eq.nguon_kinh_phi || "";
    document.getElementById("eqChungTu").value = eq.so_chung_tu || "";
    document.getElementById("eqNgayTiepNhan").value = eq.ngay_tiep_nhan || "";
    document.getElementById("eqNamSuDung").value = eq.nam_su_dung || "";
    document.getElementById("eqDiemTram").value = eq.diem_tram_id;
    document.getElementById("eqViTri").value = eq.vi_tri_su_dung || "";
    document.getElementById("eqPhuTrach").value = eq.nguoi_phu_trach || "";
    document.getElementById("eqBaoHanh").value = eq.thoi_gian_bao_hanh || "";
    document.getElementById("eqTinhTrang").value = eq.tinh_trang;
    document.getElementById("eqGhiChu").value = eq.ghi_chu || "";
    document.getElementById("eqHasDep").checked = !!eq.co_du_lieu_khau_hao;
    document.getElementById("eqTyLeHaoMon").value = eq.ty_le_hao_mon ?? "";
    document.getElementById("eqGiaTriConLai").value = eq.gia_tri_con_lai_nhap ?? "";
    toggleDepFields();
  } else {
    document.getElementById("eqModalTitle").textContent = "Thêm trang thiết bị mới";
    const gTram = getGlobalStationId();
    if (gTram) document.getElementById("eqDiemTram").value = gTram;
  }
  recalcThanhTien();
  openModal("equipmentModal");
}

async function saveEquipment() {
  const id = document.getElementById("eqId").value;
  const hasDep = document.getElementById("eqHasDep").checked;
  const tyLe = document.getElementById("eqTyLeHaoMon").value;
  const gtcl = document.getElementById("eqGiaTriConLai").value;
  const namSd = document.getElementById("eqNamSuDung").value;

  const payload = {
    ma_tai_san: document.getElementById("eqMa").value.trim(),
    ten_thiet_bi: document.getElementById("eqTen").value.trim(),
    nhom_thiet_bi: document.getElementById("eqNhom").value,
    chung_loai: document.getElementById("eqChungLoai").value.trim(),
    hang_san_xuat: document.getElementById("eqHang").value.trim(),
    model: document.getElementById("eqModel").value.trim(),
    so_serial: document.getElementById("eqSerial").value.trim(),
    nuoc_san_xuat: document.getElementById("eqNuoc").value.trim(),
    don_vi_tinh: document.getElementById("eqDvt").value.trim() || "Cái",
    so_luong: parseFloat(document.getElementById("eqSoLuong").value || "1"),
    don_gia: parseFloat(document.getElementById("eqDonGia").value || "0"),
    nguon_kinh_phi: document.getElementById("eqNguon").value,
    so_chung_tu: document.getElementById("eqChungTu").value.trim(),
    ngay_tiep_nhan: document.getElementById("eqNgayTiepNhan").value,
    nam_su_dung: namSd ? parseInt(namSd, 10) : null,
    diem_tram_id: parseInt(document.getElementById("eqDiemTram").value, 10),
    vi_tri_su_dung: document.getElementById("eqViTri").value.trim(),
    nguoi_phu_trach: document.getElementById("eqPhuTrach").value.trim(),
    thoi_gian_bao_hanh: document.getElementById("eqBaoHanh").value.trim(),
    tinh_trang: document.getElementById("eqTinhTrang").value,
    co_du_lieu_khau_hao: hasDep,
    ty_le_hao_mon: hasDep && tyLe !== "" ? parseFloat(tyLe) : null,
    gia_tri_con_lai_nhap: hasDep && gtcl !== "" ? parseFloat(gtcl) : null,
    ghi_chu: document.getElementById("eqGhiChu").value.trim(),
    da_xac_nhan: true,
    fiscal_year: STATE.fiscalYear,
  };

  try {
    let savedId = id;
    if (id) {
      await apiFetch(`/api/equipment/${id}`, {
        method: "PUT",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload),
      });
    } else {
      const res = await apiFetch("/api/equipment", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload),
      });
      savedId = res.id;
    }

    const imgFile = document.getElementById("eqImageFile").files[0];
    const attachFiles = document.getElementById("eqAttachFiles").files;
    if (imgFile || attachFiles.length > 0) {
      const fd = new FormData();
      if (imgFile) fd.append("hinh_anh", imgFile);
      for (const f of attachFiles) fd.append("ho_so", f);
      await apiFetch(`/api/equipment/${savedId}/upload-files`, { method: "POST", body: fd });
    }

    showToast(id ? "Đã cập nhật thiết bị." : "Đã thêm thiết bị mới.");
    closeModal("equipmentModal");
    loadEquipment();
  } catch (err) {
    showToast(err.message, true);
  }
}

async function viewEquipmentDetail(id) {
  try {
    const eq = await apiFetch(`/api/equipment/${id}`);
    const imgHtml = eq.hinh_anh_path
      ? `<img src="${eq.hinh_anh_path}" alt="Ảnh thiết bị" style="max-width:220px; border-radius:8px; border:1px solid var(--border);" />`
      : `<div class="text-muted">Chưa có hình ảnh thiết bị</div>`;
    const docsHtml = (eq.ho_so_dinh_kem || []).map((d) => `<li><a href="${d.url}" target="_blank">${escapeHtml(d.ten_file)}</a></li>`).join("") || "<li class='text-muted'>Chưa có hồ sơ đính kèm</li>";
    const trHtml = (eq.lich_su_chuyen_tram || []).map((t) => `<li>${t.thoi_gian}: <strong>${escapeHtml(t.tu_diem_tram_ten)}</strong> → <strong>${escapeHtml(t.den_diem_tram_ten)}</strong> (${escapeHtml(t.ly_do || "-")})</li>`).join("") || "<li class='text-muted'>Chưa có lịch sử điều chuyển</li>";

    document.getElementById("detailModalBody").innerHTML = `
      <div class="grid-2">
        <div>
          <p><strong>Mã tài sản:</strong> ${escapeHtml(eq.ma_tai_san)}</p>
          <p><strong>Tên thiết bị:</strong> ${escapeHtml(eq.ten_thiet_bi)}</p>
          <p><strong>Nhóm / Chủng loại:</strong> ${escapeHtml(eq.nhom_thiet_bi)} / ${escapeHtml(eq.chung_loai || "-")}</p>
          <p><strong>Hãng / Model / Serial:</strong> ${escapeHtml(eq.hang_san_xuat || "-")} / ${escapeHtml(eq.model || "-")} / ${escapeHtml(eq.so_serial || "-")}</p>
          <p><strong>Nước SX / Năm SD:</strong> ${escapeHtml(eq.nuoc_san_xuat || "-")} / ${eq.nam_su_dung || "-"}</p>
          <p><strong>Số lượng / Đơn giá / Thành tiền:</strong> ${eq.so_luong} ${escapeHtml(eq.don_vi_tinh)} × ${fmtMoney(eq.don_gia)} = <strong>${fmtMoney(eq.thanh_tien)} VNĐ</strong></p>
          <p><strong>Giá trị còn lại:</strong> ${eq.co_du_lieu_khau_hao ? fmtMoney(eq.gia_tri_con_lai) + " VNĐ (" + escapeHtml(eq.can_cu) + ")" : "Chưa có dữ liệu hao mòn/khấu hao"}</p>
          <p><strong>Điểm trạm / Vị trí / Phụ trách:</strong> ${escapeHtml(eq.ten_diem_tram)} / ${escapeHtml(eq.vi_tri_su_dung || "-")} / ${escapeHtml(eq.nguoi_phu_trach || "-")}</p>
          <p><strong>Nguồn KP / Số chứng từ / Bảo hành:</strong> ${escapeHtml(eq.nguon_kinh_phi || "-")} / ${escapeHtml(eq.so_chung_tu || "-")} / ${escapeHtml(eq.thoi_gian_bao_hanh || "-")}</p>
          <p><strong>Tình trạng:</strong> ${statusBadge(eq.tinh_trang)}</p>
        </div>
        <div>
          <div style="display:flex; gap:14px; align-items:flex-start; flex-wrap:wrap; background:#f8fafc; border:1px solid var(--border); border-radius:10px; padding:10px; margin-bottom:12px;">
            <img src="/api/equipment/${eq.id}/qr.svg?t=${Date.now()}" alt="Mã QR thiết bị" style="width:110px; height:110px; border:1px solid var(--border); border-radius:8px; background:#fff; padding:4px;" />
            <div style="flex:1; min-width:160px;">
              <div style="font-weight:700; color:var(--primary); margin-bottom:4px;">📱 Mã QR Hồ sơ Thiết bị</div>
              <div class="text-muted" style="margin-bottom:8px;">Quét bằng điện thoại trên mạng LAN để xem trọn bộ lý lịch, bảo dưỡng, kiểm định &amp; kho tài liệu.</div>
              <div style="display:flex; gap:6px; flex-wrap:wrap;">
                <a class="btn btn-sm btn-primary" href="/thiet-bi/${eq.id}" target="_blank">🔗 Mở trang hồ sơ</a>
                <button class="btn btn-sm btn-teal" onclick="closeModal('detailModal'); openSingleQrLabel(${eq.id})">🖨️ In tem QR</button>
              </div>
            </div>
          </div>
          <h4>Hình ảnh thiết bị</h4>
          ${imgHtml}
          <h4 style="margin-top:12px;">Hồ sơ, hóa đơn đính kèm</h4>
          <ul>${docsHtml}</ul>
          <h4 style="margin-top:12px;">Lịch sử điều chuyển điểm trạm</h4>
          <ul>${trHtml}</ul>
        </div>
      </div>
    `;
    openModal("detailModal");
  } catch (err) {
    showToast(err.message, true);
  }
}

function openTransferModal(id) {
  const eq = STATE.equipment.find((x) => x.id === id);
  if (!eq) return;
  document.getElementById("trEqId").value = eq.id;
  document.getElementById("trEqLabel").textContent = `${eq.ma_tai_san} - ${eq.ten_thiet_bi} (Hiện tại: ${eq.ten_diem_tram})`;
  document.getElementById("trNewLoc").value = eq.vi_tri_su_dung || "";
  document.getElementById("trNewPic").value = eq.nguoi_phu_trach || "";
  document.getElementById("trReason").value = "";
  openModal("transferModal");
}

async function submitTransfer() {
  const id = document.getElementById("trEqId").value;
  try {
    await apiFetch(`/api/equipment/${id}/transfer`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        den_diem_tram_id: parseInt(document.getElementById("trDestStation").value, 10),
        vi_tri_moi: document.getElementById("trNewLoc").value.trim(),
        nguoi_phu_trach_moi: document.getElementById("trNewPic").value.trim(),
        ly_do: document.getElementById("trReason").value.trim(),
      }),
    });
    showToast("Đã điều chuyển thiết bị và lưu lịch sử.");
    closeModal("transferModal");
    loadEquipment();
  } catch (err) {
    showToast(err.message, true);
  }
}

// ---------------- Maintenance ----------------
async function loadMaintenance() {
  const params = new URLSearchParams({ fiscal_year: String(STATE.fiscalYear) });
  const tramId = getGlobalStationId();
  if (tramId) params.set("diem_tram_id", tramId);
  try {
    const data = await apiFetch(`/api/maintenance?${params.toString()}`);
    document.getElementById("maintenanceTableBody").innerHTML = (data.items || []).map((m) => {
      const files = (m.ho_so_dinh_kem || []).map((f) => `<a href="${f.url}" target="_blank">${escapeHtml(f.ten_file)}</a>`).join("<br/>") || "-";
      return `
        <tr>
          <td>${escapeHtml(m.ngay_bao_tri)}</td>
          <td><code>${escapeHtml(m.ma_tai_san)}</code></td>
          <td>${escapeHtml(m.ten_thiet_bi)}</td>
          <td>${escapeHtml(m.ten_diem_tram)}</td>
          <td>
            <span class="badge ${/kiểm định|hiệu chuẩn/i.test(m.loai_cong_viec || "") ? "badge-good" : "badge-maint"}" style="margin-bottom:3px; display:inline-block;">${escapeHtml(m.loai_cong_viec || "Bảo dưỡng / Sửa chữa")}</span>
            <div>${escapeHtml(m.noi_dung_sua_chua)}</div>
            ${m.so_giay_chung_nhan ? `<div class="text-muted">Số GCN/Tem: ${escapeHtml(m.so_giay_chung_nhan)}${m.ket_qua ? " • " + escapeHtml(m.ket_qua) : ""}</div>` : ""}
          </td>
          <td class="text-right">${fmtMoney(m.chi_phi)}</td>
          <td>${escapeHtml(m.don_vi_sua_chua || "-")} / ${escapeHtml(m.nguoi_thuc_hien || "-")}</td>
          <td>${escapeHtml(m.lich_bao_duong_tiep_theo || "-")}</td>
          <td>${files}</td>
        </tr>
      `;
    }).join("") || `<tr><td colspan="9" class="text-center text-muted">Chưa có lịch sử bảo trì.</td></tr>`;
  } catch (err) {
    showToast(err.message, true);
  }
}

async function openMaintenanceModal() {
  const eqData = await apiFetch("/api/equipment");
  document.getElementById("mtEqId").innerHTML = (eqData.items || [])
    .map((e) => `<option value="${e.id}">${escapeHtml(e.ma_tai_san)} - ${escapeHtml(e.ten_thiet_bi)} (${escapeHtml(e.ten_diem_tram)})</option>`).join("");
  document.getElementById("mtDate").value = new Date().toISOString().slice(0, 10);
  document.getElementById("mtCost").value = 0;
  document.getElementById("mtContent").value = "";
  openModal("maintenanceModal");
}

async function saveMaintenance() {
  const fd = new FormData();
  fd.append("thiet_bi_id", document.getElementById("mtEqId").value);
  fd.append("loai_cong_viec", document.getElementById("mtWorkType")?.value || "Bảo dưỡng định kỳ");
  fd.append("ngay_bao_tri", document.getElementById("mtDate").value);
  fd.append("noi_dung_sua_chua", document.getElementById("mtContent").value.trim());
  fd.append("chi_phi", document.getElementById("mtCost").value || "0");
  fd.append("don_vi_sua_chua", document.getElementById("mtVendor").value.trim());
  fd.append("nguoi_thuc_hien", document.getElementById("mtPerson").value.trim());
  fd.append("lich_bao_duong_tiep_theo", document.getElementById("mtNextDate").value);
  fd.append("so_giay_chung_nhan", document.getElementById("mtCertNo")?.value.trim() || "");
  fd.append("ket_qua", document.getElementById("mtResult")?.value || "");
  fd.append("trang_thai_sau_bao_tri", document.getElementById("mtAfterStatus").value);
  for (const f of document.getElementById("mtFiles").files) fd.append("ho_so", f);

  try {
    await apiFetch("/api/maintenance", { method: "POST", body: fd });
    showToast("Đã ghi nhận lịch sử bảo trì.");
    closeModal("maintenanceModal");
    loadMaintenance();
  } catch (err) {
    showToast(err.message, true);
  }
}

// ---------------- Disposal ----------------
function setDisposalTab(tab) {
  STATE.disposalTab = tab;
  document.getElementById("tabWaitDisposal").className = tab === "Chờ thanh lý" ? "btn btn-primary" : "btn btn-outline";
  document.getElementById("tabDoneDisposal").className = tab === "Đã thanh lý" ? "btn btn-primary" : "btn btn-outline";
  loadDisposal();
}

async function loadDisposal() {
  const params = new URLSearchParams({
    trang_thai_ho_so: STATE.disposalTab,
    fiscal_year: String(STATE.fiscalYear),
  });
  const tramId = getGlobalStationId();
  if (tramId) params.set("diem_tram_id", tramId);
  try {
    const data = await apiFetch(`/api/disposal?${params.toString()}`);
    const isAdmin = window.CURRENT_USER.role === "admin";
    document.getElementById("disposalTableBody").innerHTML = (data.items || []).map((d) => {
      const files = (d.ho_so_dinh_kem || []).map((f) => `<a href="${f.url}" target="_blank">${escapeHtml(f.ten_file)}</a>`).join("<br/>") || "-";
      return `
        <tr>
          <td><code>${escapeHtml(d.ma_tai_san)}</code></td>
          <td><strong>${escapeHtml(d.ten_thiet_bi)}</strong></td>
          <td>${escapeHtml(d.ten_diem_tram)}</td>
          <td>${d.nam_su_dung || "-"}</td>
          <td class="text-right">${fmtMoney(d.nguyen_gia)}</td>
          <td>${escapeHtml(d.ly_do_thanh_ly)}<div class="text-muted">${escapeHtml(d.tinh_trang_thuc_te || "")}</div></td>
          <td>${escapeHtml(d.de_xuat_thanh_ly || "-")}<div class="text-muted">${escapeHtml(d.ngay_lap_de_xuat || "")}</div></td>
          <td>${escapeHtml(d.so_quyet_dinh || "-")}<div class="text-muted">${escapeHtml(d.ngay_thanh_ly || "")}</div></td>
          <td>${statusBadge(d.trang_thai_ho_so)}</td>
          <td>${files}</td>
          <td>
            ${d.trang_thai_ho_so === "Chờ thanh lý" && isAdmin ? `<button class="btn btn-sm btn-success" onclick="openApproveDisposal(${d.id})">Duyệt thanh lý</button>` : "-"}
          </td>
        </tr>
      `;
    }).join("") || `<tr><td colspan="11" class="text-center text-muted">Không có hồ sơ ${escapeHtml(STATE.disposalTab)}.</td></tr>`;
  } catch (err) {
    showToast(err.message, true);
  }
}

async function openDisposalModal() {
  const eqData = await apiFetch("/api/equipment");
  document.getElementById("dpEqId").innerHTML = (eqData.items || [])
    .filter((e) => e.tinh_trang !== "Đã thanh lý")
    .map((e) => `<option value="${e.id}">${escapeHtml(e.ma_tai_san)} - ${escapeHtml(e.ten_thiet_bi)} (${escapeHtml(e.ten_diem_tram)})</option>`).join("");
  document.getElementById("dpPropDate").value = new Date().toISOString().slice(0, 10);
  openModal("disposalModal");
}

async function saveDisposal() {
  const fd = new FormData();
  fd.append("thiet_bi_id", document.getElementById("dpEqId").value);
  fd.append("ly_do_thanh_ly", document.getElementById("dpReason").value.trim());
  fd.append("tinh_trang_thuc_te", document.getElementById("dpActualState").value.trim());
  fd.append("de_xuat_thanh_ly", document.getElementById("dpProposal").value.trim());
  fd.append("ngay_lap_de_xuat", document.getElementById("dpPropDate").value);
  fd.append("ngay_phe_duyet", document.getElementById("dpApproveDate").value);
  fd.append("so_quyet_dinh", document.getElementById("dpDecisionNo").value.trim());
  fd.append("ngay_thanh_ly", document.getElementById("dpDoneDate").value);
  for (const f of document.getElementById("dpFiles").files) fd.append("ho_so", f);

  try {
    await apiFetch("/api/disposal", { method: "POST", body: fd });
    showToast("Đã lưu hồ sơ thanh lý.");
    closeModal("disposalModal");
    loadDisposal();
  } catch (err) {
    showToast(err.message, true);
  }
}

function openApproveDisposal(id) {
  document.getElementById("apDispId").value = id;
  const today = new Date().toISOString().slice(0, 10);
  document.getElementById("apApproveDate").value = today;
  document.getElementById("apDoneDate").value = today;
  openModal("approveDisposalModal");
}

async function submitApproveDisposal() {
  const id = document.getElementById("apDispId").value;
  try {
    await apiFetch(`/api/disposal/${id}/approve`, {
      method: "PUT",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        so_quyet_dinh: document.getElementById("apDecisionNo").value.trim(),
        ngay_phe_duyet: document.getElementById("apApproveDate").value,
        ngay_thanh_ly: document.getElementById("apDoneDate").value,
      }),
    });
    showToast("Đã phê duyệt hoàn tất thanh lý.");
    closeModal("approveDisposalModal");
    loadDisposal();
  } catch (err) {
    showToast(err.message, true);
  }
}

// ---------------- OCR & Import ----------------
async function analyzeOcrFiles() {
  const input = document.getElementById("ocrFilesInput");
  if (!input.files || input.files.length === 0) {
    showToast("Vui lòng chọn ít nhất 1 tệp để phân tích.", true);
    return;
  }
  const fd = new FormData();
  fd.append("loai_tai_lieu", document.getElementById("ocrDocType").value);
  for (const f of input.files) fd.append("files", f);

  try {
    const res = await apiFetch("/api/ocr/analyze", { method: "POST", body: fd });
    STATE.ocrAnalysis = res.files || [];
    renderOcrPreview();
  } catch (err) {
    showToast(err.message, true);
  }
}

function renderOcrPreview() {
  const card = document.getElementById("ocrPreviewCard");
  card.classList.remove("hidden");
  const alertsHtml = [];
  const rowsHtml = [];
  let rowIdx = 0;

  STATE.ocrAnalysis.forEach((f) => {
    let alertClass = "alert-info";
    const notes = [`Loại tài liệu nhận diện: <strong>${escapeHtml(f.loai_tai_lieu)}</strong>`];
    if (f.parse_error) {
      alertClass = "alert-error";
      notes.push(escapeHtml(f.parse_error));
    }
    if (f.trung_file) {
      alertClass = "alert-warning";
      notes.push("⚠ Tệp này ĐÃ TỒN TẠI trong hệ thống (trùng SHA-256) — sẽ bỏ qua lưu tệp trùng.");
    }
    if (f.trung_so_chung_tu) {
      alertClass = "alert-warning";
      notes.push(`⚠ Số chứng từ '${escapeHtml(f.metadata?.so_chung_tu)}' đã tồn tại.`);
    }
    if (f.canh_bao_benh_nhan?.has_pii) {
      alertClass = "alert-error";
      notes.push(`🛡️ CẢNH BÁO THÔNG TIN NGƯỜI BỆNH (${escapeHtml(f.canh_bao_benh_nhan.warnings.join(", "))}): Dữ liệu chỉ xử lý nội bộ, không gửi ra ngoài.`);
    }
    alertsHtml.push(`<div class="alert ${alertClass}"><strong>${escapeHtml(f.filename)}:</strong> ${notes.join(" • ")}</div>`);

    (f.items || []).forEach((it) => {
      const dupBadge = it.trung_ma_tai_san
        ? `<span class="badge badge-broken">Trùng mã (${escapeHtml(it.thiet_bi_trung_ten)})</span>`
        : `<span class="badge badge-good">Hợp lệ</span>`;
      rowsHtml.push(`
        <tr data-ocr-row="${rowIdx}">
          <td><input type="checkbox" class="ocr-select" ${it.trung_ma_tai_san ? "" : "checked"} style="width:auto;" /></td>
          <td><input type="text" class="ocr-ma" value="${escapeHtml(it.ma_tai_san)}" /></td>
          <td><input type="text" class="ocr-ten" value="${escapeHtml(it.ten_thiet_bi)}" /></td>
          <td><input type="text" class="ocr-nhom" value="${escapeHtml(it.nhom_thiet_bi)}" /></td>
          <td><input type="text" class="ocr-model" value="${escapeHtml(it.model)}" /></td>
          <td><input type="text" class="ocr-dvt" value="${escapeHtml(it.don_vi_tinh)}" style="width:70px;" /></td>
          <td><input type="number" class="ocr-sl" value="${it.so_luong}" style="width:70px;" /></td>
          <td><input type="number" class="ocr-dg" value="${it.don_gia}" style="width:110px;" /></td>
          <td><input type="text" class="ocr-ct" value="${escapeHtml(it.so_chung_tu)}" /></td>
          <td>${dupBadge}</td>
        </tr>
      `);
      rowIdx += 1;
    });
  });

  document.getElementById("ocrFileAlerts").innerHTML = alertsHtml.join("");
  document.getElementById("ocrPreviewBody").innerHTML = rowsHtml.join("") ||
    `<tr><td colspan="10" class="text-center text-muted">Không trích xuất được dòng thiết bị có cấu trúc. Chứng từ vẫn có thể lưu vào hồ sơ lưu trữ.</td></tr>`;
}

async function confirmOcrImport() {
  if (!STATE.ocrAnalysis) return;
  const documents = STATE.ocrAnalysis
    .filter((f) => !f.parse_error && !f.trung_file)
    .map((f) => ({
      filename: f.filename,
      file_hash: f.file_hash,
      loai_tai_lieu: f.loai_tai_lieu,
      so_chung_tu: f.metadata?.so_chung_tu || "",
      co_du_lieu_benh_nhan: !!f.canh_bao_benh_nhan?.has_pii,
      raw_text_preview: f.raw_text_preview || "",
    }));

  const items = [];
  document.querySelectorAll("#ocrPreviewBody tr[data-ocr-row]").forEach((tr) => {
    if (!tr.querySelector(".ocr-select").checked) return;
    items.push({
      ma_tai_san: tr.querySelector(".ocr-ma").value.trim(),
      ten_thiet_bi: tr.querySelector(".ocr-ten").value.trim(),
      nhom_thiet_bi: tr.querySelector(".ocr-nhom").value.trim(),
      model: tr.querySelector(".ocr-model").value.trim(),
      don_vi_tinh: tr.querySelector(".ocr-dvt").value.trim(),
      so_luong: parseFloat(tr.querySelector(".ocr-sl").value || "1"),
      don_gia: parseFloat(tr.querySelector(".ocr-dg").value || "0"),
      so_chung_tu: tr.querySelector(".ocr-ct").value.trim(),
    });
  });

  try {
    const res = await apiFetch("/api/ocr/confirm", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        diem_tram_id: parseInt(document.getElementById("ocrDefaultStation").value, 10),
        documents,
        items,
        bo_qua_trung_ma: true,
        fiscal_year: STATE.fiscalYear,
        ngay_thuc_hien: document.getElementById("ocrNgayThucHien")?.value || getDefaultDateForYear(STATE.fiscalYear),
      }),
    });
    showToast(`Đã lưu ${res.saved_items} thiết bị và ${res.saved_docs} chứng từ.`);
    document.getElementById("ocrPreviewCard").classList.add("hidden");
    loadDocumentsHistory();
  } catch (err) {
    showToast(err.message, true);
  }
}

async function loadDocumentsHistory() {
  try {
    const data = await apiFetch("/api/documents");
    document.getElementById("documentsHistoryBody").innerHTML = (data.items || []).map((d) => `
      <tr>
        <td>${escapeHtml(d.thoi_gian_tai)}</td>
        <td><a href="${d.duong_dan}" target="_blank">${escapeHtml(d.ten_file_goc)}</a></td>
        <td>${escapeHtml(d.loai_tai_lieu)}</td>
        <td>${escapeHtml(d.so_chung_tu || "-")}</td>
        <td>${d.co_du_lieu_benh_nhan ? `<span class="badge badge-broken">Có cảnh báo TT bệnh nhân</span>` : `<span class="badge badge-good">An toàn</span>`}</td>
        <td>${escapeHtml(d.nguoi_tai)}</td>
      </tr>
    `).join("") || `<tr><td colspan="6" class="text-center text-muted">Chưa có chứng từ nào.</td></tr>`;
  } catch (err) {
    showToast(err.message, true);
  }
}

// ---------------- Vouchers (Biểu mẫu & Chứng từ) ----------------
function openVoucherPreset(voucherType) {
  document.getElementById("voucherTypeSelect").value = voucherType;
  switchView("vouchers");
}

function _buildVoucherParams(extra = {}) {
  const params = new URLSearchParams({
    voucher_type: document.getElementById("voucherTypeSelect").value,
    so_phieu: document.getElementById("vcSoPhieu").value.trim(),
    ngay_lap: document.getElementById("vcNgayLap").value.trim(),
    nguoi_lap: document.getElementById("vcNguoiLap").value.trim(),
    ben_giao: document.getElementById("vcBenGiao").value.trim(),
    ben_nhan: document.getElementById("vcBenNhan").value.trim(),
    ly_do: document.getElementById("vcLyDo").value.trim(),
    ...extra,
  });
  const tramId = getGlobalStationId();
  if (tramId) params.set("diem_tram_id", tramId);
  params.set("fiscal_year", String(STATE.fiscalYear));
  return params.toString();
}

function buildDecree30HeaderHtml({ gov, org, meta = "", quocHieu, tieuNgu, placeDate = "" }) {
  const govText = gov || "UBND PHƯỜNG LANG BIANG - ĐÀ LẠT";
  const orgText = org || "TRẠM Y TẾ PHƯỜNG LANG BIANG";
  const qhText = quocHieu || "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM";
  const tnText = tieuNgu || "Độc lập - Tự do - Hạnh phúc";
  return `
    <table class="doc-header-table">
      <colgroup><col style="width:45%;"><col style="width:55%;"></colgroup>
      <tbody>
        <tr>
          <td class="doc-hdr-left">
            <div class="doc-hdr-gov">${escapeHtml(govText)}</div>
            <div class="doc-hdr-org">${escapeHtml(orgText)}</div>
            <div class="doc-hdr-org-line"></div>
            ${meta ? `<div class="doc-hdr-meta">${escapeHtml(meta)}</div>` : ""}
          </td>
          <td class="doc-hdr-right">
            <div class="doc-hdr-quochieu">${escapeHtml(qhText)}</div>
            <div class="doc-hdr-tieungu">${escapeHtml(tnText)}</div>
            ${placeDate ? `<div class="doc-hdr-date">${escapeHtml(placeDate)}</div>` : ""}
          </td>
        </tr>
      </tbody>
    </table>
  `;
}

function applyPrintOrientation(orientation = "portrait") {
  let styleEl = document.getElementById("dynamicPrintPageStyle");
  if (!styleEl) {
    styleEl = document.createElement("style");
    styleEl.id = "dynamicPrintPageStyle";
    document.head.appendChild(styleEl);
  }
  const sizeVal = orientation === "landscape" ? "A4 landscape" : "A4 portrait";
  styleEl.textContent = `@media print { @page { size: ${sizeVal}; margin: 20mm 15mm 20mm 25mm; } }`;
}

function printVoucherForm() {
  const colCount = document.querySelectorAll("#voucherPreviewHead th").length;
  applyPrintOrientation(colCount >= 6 ? "landscape" : "portrait");
  window.print();
}

function printReportForm() {
  const colCount = document.querySelectorAll("#reportPreviewHead th").length;
  applyPrintOrientation(colCount >= 6 ? "landscape" : "portrait");
  window.print();
}

async function loadVoucherPreview() {
  try {
    const data = await apiFetch(`/api/vouchers/preview?${_buildVoucherParams()}`);
    document.getElementById("voucherHeaderBox").innerHTML = `
      ${buildDecree30HeaderHtml({
        gov: "UBND PHƯỜNG LANG BIANG - ĐÀ LẠT",
        org: "TRẠM Y TẾ PHƯỜNG LANG BIANG",
        meta: `${data.mau_so} • Số: ${data.so_phieu}`,
        quocHieu: data.quoc_hieu,
        tieuNgu: data.tieu_ngu,
        placeDate: data.place_date || "",
      })}
      <h3 class="doc-title" style="text-align:center; margin:12px 0 4px; color:var(--primary);">${escapeHtml(data.title)}</h3>
      <div style="text-align:center;" class="text-muted">Ngày lập: ${escapeHtml(data.ngay_lap)} • Phạm vi: ${escapeHtml(data.station_label)}</div>
      <div style="margin-top:8px; font-size:13px;">
        <strong>Người lập:</strong> ${escapeHtml(data.nguoi_lap)} &nbsp;|&nbsp;
        <strong>Bên giao:</strong> ${escapeHtml(data.ben_giao)} &nbsp;|&nbsp;
        <strong>Bên nhận:</strong> ${escapeHtml(data.ben_nhan)} &nbsp;|&nbsp;
        <strong>Lý do:</strong> ${escapeHtml(data.ly_do)}
      </div>
    `;
    document.getElementById("voucherPreviewHead").innerHTML = `<tr>${data.columns.map((c) => `<th>${escapeHtml(c)}</th>`).join("")}</tr>`;
    document.getElementById("voucherPreviewBody").innerHTML = data.rows.length
      ? data.rows.map((r) => `<tr>${r.map((c) => `<td>${escapeHtml(c)}</td>`).join("")}</tr>`).join("")
      : `<tr><td colspan="${data.columns.length}" class="text-center text-muted">Không có dữ liệu phù hợp.</td></tr>`;

    const sigCols = (data.signatures || []).map((s) => `
      <div class="doc-signature-col">
        <strong>${escapeHtml(s.role)}</strong><br/><span class="text-muted">(Ký, ghi rõ họ tên)</span>
        <div style="height:48px;"></div>
        <strong>${escapeHtml(s.name || "")}</strong>
      </div>
    `).join("");
    document.getElementById("voucherFooterBox").innerHTML = `
      ${data.total_val > 0 ? `<div style="font-weight:700; margin-bottom:14px;">Tổng số mục: ${data.total_items} • Tổng SL: ${data.total_qty} • Tổng thành tiền: ${fmtMoney(data.total_val)} VNĐ</div>` : ""}
      <div class="doc-signature-block"><div class="doc-signature-grid">${sigCols}</div></div>
    `;
  } catch (err) {
    showToast(err.message, true);
  }
}

function exportVoucher(fmt) {
  window.location.href = `/api/vouchers/export?${_buildVoucherParams({ fmt })}`;
}

// ---------------- Reports ----------------
async function loadReportPreview() {
  const params = new URLSearchParams({
    report_type: document.getElementById("reportTypeSelect").value,
    fiscal_year: String(STATE.fiscalYear),
  });
  const docDate = document.getElementById("reportDocDate")?.value || "";
  if (docDate) params.set("doc_date", docDate);
  const tramId = getGlobalStationId();
  if (tramId) params.set("diem_tram_id", tramId);
  const st = document.getElementById("reportStatusFilter").value;
  if (st) params.set("tinh_trang", st);

  try {
    const data = await apiFetch(`/api/reports/preview?${params.toString()}`);
    document.getElementById("reportHeaderBox").innerHTML = `
      ${buildDecree30HeaderHtml({
        gov: "UBND PHƯỜNG LANG BIANG - ĐÀ LẠT",
        org: "TRẠM Y TẾ PHƯỜNG LANG BIANG",
        quocHieu: data.quoc_hieu,
        tieuNgu: data.tieu_ngu,
        placeDate: data.place_date || "",
      })}
      <h3 class="doc-title" style="text-align:center; margin:4px 0; color:var(--primary);">${escapeHtml(data.title)}</h3>
      <div style="text-align:center;" class="text-muted">Ngày xuất: ${escapeHtml(data.generated_at)}</div>
    `;
    document.getElementById("reportPreviewHead").innerHTML = `<tr>${data.columns.map((c) => `<th>${escapeHtml(c)}</th>`).join("")}</tr>`;
    document.getElementById("reportPreviewBody").innerHTML = data.rows.length
      ? data.rows.map((r) => `<tr>${r.map((c) => `<td>${escapeHtml(c)}</td>`).join("")}</tr>`).join("")
      : `<tr><td colspan="${data.columns.length}" class="text-center text-muted">Không có dữ liệu báo cáo.</td></tr>`;
    const rptSigs = (data.signatures || []).map((s) => `
      <div class="doc-signature-col" style="font-weight:normal;">
        <strong>${escapeHtml(s.role)}</strong><br/><span class="text-muted">(Ký, ghi rõ họ tên)</span>
        <div style="height:48px;"></div>
        <strong>${escapeHtml(s.name || "")}</strong>
      </div>
    `).join("");
    document.getElementById("reportSummaryBox").innerHTML =
      (data.summary_lines || []).map((l) => `<div>• ${escapeHtml(l)}</div>`).join("") +
      (rptSigs ? `<div class="doc-signature-block"><div class="doc-signature-grid">${rptSigs}</div></div>` : "");
  } catch (err) {
    showToast(err.message, true);
  }
}

function exportReport(fmt) {
  const params = new URLSearchParams({
    report_type: document.getElementById("reportTypeSelect").value,
    fmt,
    fiscal_year: String(STATE.fiscalYear),
  });
  const docDate = document.getElementById("reportDocDate")?.value || "";
  if (docDate) params.set("doc_date", docDate);
  const tramId = getGlobalStationId();
  if (tramId) params.set("diem_tram_id", tramId);
  const st = document.getElementById("reportStatusFilter").value;
  if (st) params.set("tinh_trang", st);
  window.location.href = `/api/reports/export?${params.toString()}`;
}

// ---------------- System, Users & Backup ----------------
async function loadSystemView() {
  try {
    const logs = await apiFetch("/api/audit-logs");
    document.getElementById("auditLogBody").innerHTML = (logs.items || []).map((l) => `
      <tr>
        <td>${escapeHtml(l.thoi_gian)}</td>
        <td><strong>${escapeHtml(l.nguoi_thuc_hien)}</strong></td>
        <td><span class="badge badge-maint">${escapeHtml(l.hanh_dong)}</span></td>
        <td>${escapeHtml(l.doi_tuong)} #${escapeHtml(l.doi_tuong_id)}</td>
        <td>${escapeHtml(l.chi_tiet)}</td>
      </tr>
    `).join("");

    if (window.CURRENT_USER.role === "admin") {
      const users = await apiFetch("/api/users");
      document.getElementById("usersTableBody").innerHTML = (users.items || []).map((u) => `
        <tr>
          <td><code>${escapeHtml(u.username)}</code></td>
          <td>${escapeHtml(u.full_name)}</td>
          <td>${escapeHtml(u.role)}</td>
          <td>${u.is_active ? `<span class="badge badge-good">Hoạt động</span>` : `<span class="badge badge-broken">Đã khóa</span>`}</td>
          <td>
            <button class="btn btn-sm btn-outline" onclick="toggleUserActive(${u.id}, ${!u.is_active})">${u.is_active ? "Khóa" : "Mở"}</button>
          </td>
        </tr>
      `).join("");
    }
  } catch (err) {
    showToast(err.message, true);
  }
}

function openUserModal() { openModal("userModal"); }

async function saveUser() {
  try {
    await apiFetch("/api/users", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        username: document.getElementById("usrUsername").value.trim(),
        full_name: document.getElementById("usrFullName").value.trim(),
        password: document.getElementById("usrPassword").value,
        role: document.getElementById("usrRole").value,
      }),
    });
    showToast("Đã tạo tài khoản mới.");
    closeModal("userModal");
    loadSystemView();
  } catch (err) {
    showToast(err.message, true);
  }
}

async function toggleUserActive(id, isActive) {
  try {
    await apiFetch(`/api/users/${id}`, {
      method: "PUT",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ is_active: isActive }),
    });
    showToast("Đã cập nhật trạng thái tài khoản.");
    loadSystemView();
  } catch (err) {
    showToast(err.message, true);
  }
}

async function restoreBackup() {
  const file = document.getElementById("restoreFileInput").files[0];
  if (!file) {
    showToast("Vui lòng chọn tệp sao lưu (.zip).", true);
    return;
  }
  const fd = new FormData();
  fd.append("file", file);
  try {
    const res = await apiFetch("/api/backup/restore", { method: "POST", body: fd });
    showToast(`Khôi phục thành công (${res.restored_uploads} tệp đính kèm).`);
    loadStations();
    loadSystemView();
  } catch (err) {
    showToast(err.message, true);
  }
}

function openChangePasswordModal() { openModal("changePwdModal"); }

// ---------------------- THÔNG TƯ 22/2026/TT-BYT ----------------------
async function loadCircular22() {
  try {
    const sid = getGlobalStationId();
    const qs = sid ? `?diem_tram_id=${encodeURIComponent(sid)}` : "";
    const data = await apiFetch(`/api/circular22/summary${qs}`);
    STATE.circular22 = data;

    const kpi = data.kpi;
    document.getElementById("c22KpiGrid").innerHTML = `
      <div class="kpi-card">
        <div class="kpi-label">Tổng danh mục theo TT 22/2026</div>
        <div class="kpi-value">${kpi.total_types} loại</div>
        <div class="kpi-sub">Chia làm 10 nhóm chuyên môn</div>
      </div>
      <div class="kpi-card green">
        <div class="kpi-label">Số loại Trạm đã có</div>
        <div class="kpi-value">${kpi.matched_types} / ${kpi.total_types}</div>
        <div class="kpi-sub">Đạt <strong>${kpi.percent}%</strong> danh mục quy định</div>
      </div>
      <div class="kpi-card red">
        <div class="kpi-label">Số loại chưa có / còn thiếu</div>
        <div class="kpi-value">${kpi.missing_types} loại</div>
        <div class="kpi-sub">Căn cứ tham mưu mua sắm, bổ sung</div>
      </div>
      <div class="kpi-card teal">
        <div class="kpi-label">Thiết bị tại trạm đã đối chiếu</div>
        <div class="kpi-value">${kpi.total_matched_equipment}</div>
        <div class="kpi-sub">Trên tổng số ${kpi.total_station_equipment} đầu mục đang quản lý</div>
      </div>
    `;

    document.getElementById("c22ProgressBar").style.width = `${kpi.percent}%`;
    document.getElementById("c22ProgressLabel").innerHTML =
      `Mức độ đáp ứng danh mục Thông tư 22/2026/TT-BYT: <strong>${kpi.matched_types}/${kpi.total_types} loại (${kpi.percent}%)</strong>`;

    const grpBody = document.getElementById("c22GroupTableBody");
    const activeGroup = document.getElementById("c22GroupFilter").value;
    grpBody.innerHTML = data.groups
      .map(
        (g) => `
      <tr style="cursor:pointer; ${activeGroup === g.nhom_stt ? "background:#e0f2fe;" : ""}" onclick="filterCircular22Group('${g.nhom_stt}')">
        <td class="text-center"><strong>${escapeHtml(g.nhom_stt)}</strong></td>
        <td><strong>${escapeHtml(g.nhom_ten)}</strong></td>
        <td class="text-right">${g.total_types}</td>
        <td class="text-right" style="color:var(--success); font-weight:700;">${g.matched_types}</td>
        <td class="text-right" style="color:${g.missing_types > 0 ? "var(--danger)" : "var(--text-muted)"}; font-weight:600;">${g.missing_types}</td>
        <td class="text-right"><strong>${g.percent}%</strong></td>
      </tr>`
      )
      .join("");

    renderCircular22Items();
  } catch (err) {
    showToast(err.message, true);
  }
}

function filterCircular22Group(nhomStt) {
  document.getElementById("c22GroupFilter").value = nhomStt;
  renderCircular22Items();
  if (STATE.circular22) {
    const grpBody = document.getElementById("c22GroupTableBody");
    grpBody.querySelectorAll("tr").forEach((tr, idx) => {
      const g = STATE.circular22.groups[idx];
      tr.style.background = g && g.nhom_stt === nhomStt ? "#e0f2fe" : "";
    });
  }
}

function renderCircular22Items() {
  if (!STATE.circular22) return;
  const search = (document.getElementById("c22Search").value || "").trim().toLowerCase();
  const nhom = document.getElementById("c22GroupFilter").value;
  const st = document.getElementById("c22StatusFilter").value;

  const items = STATE.circular22.items.filter((it) => {
    if (nhom && it.nhom_stt !== nhom) return false;
    if (st === "Đã có" && !it.da_co) return false;
    if (st === "Chưa có" && it.da_co) return false;
    if (search) {
      const hay = [
        String(it.stt),
        it.ten_thiet_bi,
        it.ghi_chu || "",
        ...it.matched_equipment.map((e) => `${e.ma_tai_san} ${e.ten_thiet_bi} ${e.ten_diem_tram}`),
      ]
        .join(" ")
        .toLowerCase();
      if (!hay.includes(search)) return false;
    }
    return true;
  });

  const canWrite = window.CURRENT_USER.role !== "viewer";
  const tbody = document.getElementById("c22ItemsTableBody");
  if (items.length === 0) {
    tbody.innerHTML = `<tr><td colspan="8" class="text-center text-muted" style="padding:18px;">Không tìm thấy danh mục phù hợp với bộ lọc.</td></tr>`;
    return;
  }

  tbody.innerHTML = items
    .map((it) => {
      const badge = it.da_co
        ? `<span class="badge badge-good">✓ Đã có</span>`
        : `<span class="badge badge-broken">Chưa có</span>`;
      const modeTag =
        it.trang_thai_danh_gia === "auto"
          ? `<div class="text-muted" style="font-size:11px; margin-top:2px;">Tự động</div>`
          : `<div class="text-muted" style="font-size:11px; margin-top:2px;">Đã chỉnh tay</div>`;

      const eqHtml = it.matched_equipment.length
        ? it.matched_equipment
            .map(
              (eq) =>
                `<div style="margin-bottom:3px;"><strong>${escapeHtml(eq.ten_thiet_bi)}</strong> <span class="text-muted">(${escapeHtml(eq.ma_tai_san)} · ${escapeHtml(eq.ten_diem_tram)} · SL: ${eq.so_luong})</span></div>`
            )
            .join("")
        : `<span class="text-muted">—</span>`;
      const extraHtml =
        it.so_luong_ngoai > 0
          ? `<div class="text-muted" style="font-size:11.5px;">+ Ghi nhận ngoài PM: <strong>${it.so_luong_ngoai}</strong></div>`
          : "";
      const noteHtml = it.ghi_chu
        ? `<div class="text-muted" style="font-size:11.5px; font-style:italic;">Ghi chú: ${escapeHtml(it.ghi_chu)}</div>`
        : "";

      return `
        <tr>
          <td class="text-center"><strong>${it.stt}</strong></td>
          <td class="text-center"><span class="badge" style="background:#e0f2fe; color:#0f4c81;">${escapeHtml(it.nhom_stt)}</span></td>
          <td><strong>${escapeHtml(it.ten_thiet_bi)}</strong>${noteHtml}</td>
          <td class="text-center">${escapeHtml(it.don_vi_tinh)}</td>
          <td class="text-center">${badge}${modeTag}</td>
          <td>${eqHtml}${extraHtml}</td>
          <td class="text-right"><strong>${it.total_qty > 0 ? it.total_qty : 0}</strong></td>
          <td class="no-print">
            ${canWrite ? `<button class="btn btn-sm btn-outline" onclick="openCircular22MapModal(${it.stt})">🔗 Ghép / Sửa</button>` : `<span class="text-muted">Chỉ xem</span>`}
          </td>
        </tr>`;
    })
    .join("");
}

function openCircular22MapModal(stt) {
  if (!STATE.circular22) return;
  const item = STATE.circular22.items.find((x) => x.stt === stt);
  if (!item) return;

  document.getElementById("c22MapStt").value = String(stt);
  document.getElementById("c22MapItemInfo").innerHTML = `
    <div><strong>STT ${item.stt} · Nhóm ${escapeHtml(item.nhom_stt)}:</strong> ${escapeHtml(item.ten_thiet_bi)} (${escapeHtml(item.don_vi_tinh)})</div>
    <div class="text-muted" style="margin-top:3px;">${escapeHtml(item.nhom_ten)}</div>
  `;

  document.getElementById("c22MapMode").value = item.trang_thai_danh_gia || "auto";
  document.getElementById("c22MapExtraQty").value = item.so_luong_ngoai || 0;
  document.getElementById("c22MapNote").value = item.ghi_chu || "";
  document.getElementById("c22MapEqSearch").value = "";

  STATE.c22SelectedIds = new Set(item.matched_equipment.map((e) => e.id));
  onC22ModeChange();
  renderC22EqPicker();
  openModal("circular22MapModal");
}

function onC22ModeChange() {
  const mode = document.getElementById("c22MapMode").value;
  document.getElementById("c22MapEqPickerWrap").classList.toggle("hidden", mode !== "da_co");
}

function renderC22EqPicker() {
  if (!STATE.circular22) return;
  const q = (document.getElementById("c22MapEqSearch").value || "").trim().toLowerCase();
  const list = STATE.circular22.all_equipment.filter((eq) => {
    if (!q) return true;
    return `${eq.ma_tai_san} ${eq.ten_thiet_bi} ${eq.ten_diem_tram}`.toLowerCase().includes(q);
  });

  const box = document.getElementById("c22MapEqList");
  if (list.length === 0) {
    box.innerHTML = `<div class="text-muted text-center" style="padding:12px;">Không có thiết bị phù hợp.</div>`;
    return;
  }

  box.innerHTML = list
    .map((eq) => {
      const checked = STATE.c22SelectedIds.has(eq.id) ? "checked" : "";
      return `
        <label style="display:flex; align-items:flex-start; gap:8px; padding:6px 4px; border-bottom:1px solid #f1f5f9; cursor:pointer;">
          <input type="checkbox" ${checked} onchange="toggleC22EqId(${eq.id})" style="width:auto; margin-top:3px;" />
          <div>
            <div><strong>${escapeHtml(eq.ten_thiet_bi)}</strong></div>
            <div class="text-muted" style="font-size:11.5px;">Mã: ${escapeHtml(eq.ma_tai_san)} · ${escapeHtml(eq.ten_diem_tram)} · SL: ${eq.so_luong} · ${escapeHtml(eq.tinh_trang)}</div>
          </div>
        </label>`;
    })
    .join("");
}

function toggleC22EqId(id) {
  if (STATE.c22SelectedIds.has(id)) STATE.c22SelectedIds.delete(id);
  else STATE.c22SelectedIds.add(id);
}

async function saveCircular22Mapping() {
  const stt = Number(document.getElementById("c22MapStt").value);
  const mode = document.getElementById("c22MapMode").value;
  const extraQty = Number(document.getElementById("c22MapExtraQty").value || 0);
  const note = document.getElementById("c22MapNote").value || "";
  const ids = mode === "da_co" ? Array.from(STATE.c22SelectedIds) : [];

  try {
    await apiFetch(`/api/circular22/items/${stt}`, {
      method: "PUT",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        trang_thai_danh_gia: mode,
        thiet_bi_ids: ids,
        so_luong_ngoai: extraQty,
        ghi_chu: note,
      }),
    });
    showToast(`Đã cập nhật đối chiếu STT ${stt} theo Thông tư 22/2026/TT-BYT.`);
    closeModal("circular22MapModal");
    loadCircular22();
  } catch (err) {
    showToast(err.message, true);
  }
}

function openCircular22TextModal() {
  if (!STATE.circular22) return;
  const info = STATE.circular22.info;
  const clausesHtml = info.dieu_khoan
    .map(
      (c) => `
      <div style="margin-bottom:12px;">
        <div style="font-weight:700; color:var(--primary); margin-bottom:4px;">${escapeHtml(c.dieu)}</div>
        <div style="white-space:pre-line;">${escapeHtml(c.noi_dung)}</div>
      </div>`
    )
    .join("");

  document.getElementById("c22TextBody").innerHTML = `
    <div style="background:#f0f9ff; border:1px solid #bae6fd; border-radius:8px; padding:12px; margin-bottom:14px;">
      <div><strong>Số hiệu:</strong> ${escapeHtml(info.so_hieu)} · <strong>Ngày ban hành:</strong> ${escapeHtml(info.ngay_ban_hanh)} · <strong>Hiệu lực:</strong> ${escapeHtml(info.ngay_hieu_luc)}</div>
      <div style="margin-top:4px;"><strong>Trích yếu:</strong> ${escapeHtml(info.trich_yeu)}</div>
      <div style="margin-top:4px; color:var(--danger);"><strong>Thay thế:</strong> ${escapeHtml(info.thay_the)}</div>
    </div>
    ${clausesHtml}
    <div style="background:#fffbeb; border:1px solid #fde68a; border-radius:8px; padding:10px 12px; margin-top:10px;">
      <strong>* Ghi chú Phụ lục:</strong> ${escapeHtml(info.ghi_chu_phu_luc)}
    </div>
  `;
  openModal("circular22TextModal");
}

function exportCircular22Excel() {
  const sid = getGlobalStationId();
  const qs = sid ? `?diem_tram_id=${encodeURIComponent(sid)}` : "";
  window.location.href = `/api/circular22/export${qs}`;
}

async function submitChangePassword() {
  try {
    await apiFetch("/api/auth/change-password", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        old_password: document.getElementById("oldPwd").value,
        new_password: document.getElementById("newPwd").value,
      }),
    });
    showToast("Đổi mật khẩu thành công.");
    closeModal("changePwdModal");
  } catch (err) {
    showToast(err.message, true);
  }
}

async function logout() {
  await fetch("/api/auth/logout", { method: "POST" });
  window.location.href = "/login";
}

// Init
document.querySelectorAll(".nav-item").forEach((btn) => {
  btn.addEventListener("click", () => switchView(btn.dataset.view));
});

(async () => {
  applyRolePermissions();
  syncAllDatePickersToYear();
  await loadStations();
  await loadFiscalYears();
  loadDashboard();
})();


// ==================== CHỈ TIÊU 14 (TTB) & CHỈ TIÊU 16 (BẢO DƯỠNG) ====================
function _tcCanWrite() {
  const fyInfo = STATE.fiscalYearsMap[STATE.fiscalYear];
  if (fyInfo && fyInfo.status === "locked") return false;
  return window.CURRENT_USER && window.CURRENT_USER.role !== "viewer";
}

function _tcAutoResize(el) {
  if (!el) return;
  el.style.height = "auto";
  el.style.height = el.scrollHeight + "px";
}

function _tcSetSaveStatus(criterion, text, stateClass = "") {
  const el = document.getElementById(`${criterion}SaveStatus`);
  if (!el) return;
  el.textContent = text;
  el.className = `tc-save-status ${stateClass}`.trim();
}

async function loadTieuChiCatalog(criterion) {
  try {
    const res = await apiFetch(`/api/tieuchi/${criterion}/forms?fiscal_year=${STATE.fiscalYear}`);
    const slot = STATE.tieuchi[criterion];
    slot.items = res.items || [];

    const badge = document.getElementById(`${criterion}CountBadge`);
    if (badge) badge.textContent = `${slot.items.length} biểu mẫu`;

    // Populate group filter for TC14
    const groupSel = document.getElementById(`${criterion}GroupFilter`);
    if (groupSel) {
      const prevVal = groupSel.value;
      const seen = new Map();
      slot.items.forEach((it) => {
        if (!seen.has(it.group_key)) seen.set(it.group_key, it.group_label);
      });
      groupSel.innerHTML = `<option value="">-- Tất cả nhóm biểu mẫu (${slot.items.length}) --</option>`;
      seen.forEach((label, key) => {
        const count = slot.items.filter((x) => x.group_key === key).length;
        const opt = document.createElement("option");
        opt.value = key;
        opt.textContent = `${label} (${count})`;
        groupSel.appendChild(opt);
      });
      if (prevVal && seen.has(prevVal)) groupSel.value = prevVal;
    }

    renderTieuChiList(criterion);

    // Auto-open first form or reload active form for the selected fiscal year
    if (slot.items.length > 0) {
      const targetId = slot.activeForm ? slot.activeForm.form_id : slot.items[0].form_id;
      await openTieuChiForm(criterion, targetId);
    }
  } catch (err) {
    showToast(err.message || "Không tải được danh sách biểu mẫu.", true);
  }
}

function renderTieuChiList(criterion) {
  const slot = STATE.tieuchi[criterion];
  const listEl = document.getElementById(`${criterion}FormList`);
  if (!listEl) return;

  const q = (document.getElementById(`${criterion}Search`)?.value || "").trim().toLowerCase();
  const grpFilter = document.getElementById(`${criterion}GroupFilter`)?.value || "";

  const filtered = slot.items.filter((it) => {
    if (grpFilter && it.group_key !== grpFilter) return false;
    if (q) {
      const hay = `${it.code} ${it.title} ${it.filename} ${it.group_label}`.toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });

  if (filtered.length === 0) {
    listEl.innerHTML = `<div class="text-muted" style="padding:14px; text-align:center;">Không tìm thấy biểu mẫu phù hợp.</div>`;
    return;
  }

  // Group items by group_label
  const groups = new Map();
  filtered.forEach((it) => {
    if (!groups.has(it.group_label)) groups.set(it.group_label, []);
    groups.get(it.group_label).push(it);
  });

  const activeId = slot.activeForm ? slot.activeForm.form_id : null;
  let html = "";
  groups.forEach((items, label) => {
    html += `<div class="tc-group-header">${escapeHtml(label)} (${items.length})</div>`;
    items.forEach((it) => {
      const isActive = it.form_id === activeId;
      const savedTag = it.has_saved ? `<span class="tc-saved-dot">● Đã lưu</span>` : "";
      html += `
        <button type="button" class="tc-form-item ${isActive ? "active" : ""}" onclick="openTieuChiForm('${criterion}', '${escapeHtml(it.form_id)}')">
          <div class="tc-form-item-top">
            <span class="tc-form-code">${escapeHtml(it.code)}</span>
            ${savedTag}
          </div>
          <div class="tc-form-title">${escapeHtml(it.title)}</div>
        </button>
      `;
    });
  });
  listEl.innerHTML = html;
}

async function openTieuChiForm(criterion, formId) {
  const paper = document.getElementById(`${criterion}EditorPaper`);
  if (paper) paper.innerHTML = `<div class="tc-empty-state">Đang tải biểu mẫu...</div>`;
  try {
    const res = await apiFetch(`/api/tieuchi/forms/${encodeURIComponent(formId)}?fiscal_year=${STATE.fiscalYear}`);
    STATE.tieuchi[criterion].activeForm = res;

    document.getElementById(`${criterion}ActiveCode`).textContent = res.code;
    document.getElementById(`${criterion}ActiveTitle`).textContent = res.data?.doc_title || res.title;
    const exportBtn = document.getElementById(`${criterion}ExportBtn`);
    exportBtn.disabled = false;
    if (res.file_type === "pdf") exportBtn.textContent = "📥 Tải PDF gốc";
    else if (res.file_type === "xlsx") exportBtn.textContent = "📥 Xuất Excel (.xlsx)";
    else exportBtn.textContent = "📥 Xuất Word (.docx)";

    document.getElementById(`${criterion}PrintBtn`).disabled = false;
    const resetBtn = document.getElementById(`${criterion}ResetBtn`);
    if (resetBtn) resetBtn.disabled = res.file_type === "pdf";

    if (res.file_type === "pdf") {
      _tcSetSaveStatus(criterion, "Tài liệu PDF gốc", "saved");
    } else if (res.has_saved && res.updated_at) {
      _tcSetSaveStatus(criterion, `Đã đồng bộ: ${res.updated_at}`, "saved");
    } else {
      _tcSetSaveStatus(criterion, "Bản gốc mẫu", "");
    }

    renderTieuChiList(criterion);
    renderTieuChiEditor(criterion);
  } catch (err) {
    showToast(err.message || "Không mở được biểu mẫu.", true);
  }
}

function renderTieuChiEditor(criterion) {
  const form = STATE.tieuchi[criterion].activeForm;
  const paper = document.getElementById(`${criterion}EditorPaper`);
  if (!form || !paper) return;

  if (form.file_type === "pdf") {
    const pdfUrl = `/api/tieuchi/forms/${encodeURIComponent(form.form_id)}/file`;
    paper.innerHTML = `
      <div style="width:100%; height:78vh; min-height:560px;">
        <iframe src="${pdfUrl}" style="width:100%; height:100%; border:1px solid #cbd5e1; border-radius:6px;" title="${escapeHtml(form.title)}"></iframe>
      </div>
    `;
    return;
  }

  const blocks = form.data?.blocks || [];
  const canWrite = _tcCanWrite();
  const roAttr = canWrite ? "" : "readonly";

  let html = "";
  blocks.forEach((blk, bIdx) => {
    if (blk.type === "paragraph") {
      const styleParts = [
        `text-align:${blk.align || "left"}`,
        blk.bold ? "font-weight:700" : "",
        blk.italic ? "font-style:italic" : "",
      ].filter(Boolean).join(";");
      html += `
        <textarea class="tc-para-input" rows="1" style="${styleParts}" ${roAttr}
          oninput="onTieuChiParaInput('${criterion}', ${bIdx}, this)">${escapeHtml(blk.text || "")}</textarea>
      `;
    } else if (blk.type === "table") {
      const rows = blk.rows || [];
      if (blk.role === "header") {
        html += `<table class="tc-doc-header-table"><colgroup><col style="width:45%;"><col style="width:55%;"></colgroup><tbody>`;
        rows.forEach((row, rIdx) => {
          html += "<tr>";
          row.forEach((cell, cIdx) => {
            const isRight = cIdx === 1;
            const lines = String(cell || "").split("\n");
            let cellHtml = "";
            lines.forEach((ln, lIdx) => {
              const trimmed = ln.trim();
              if (!trimmed) return;
              if (/^[—–\-_─━=]{3,}$/.test(trimmed)) {
                cellHtml += `<div class="tc-header-underline ${isRight ? "tc-header-underline-right" : ""}"></div>`;
                return;
              }
              const upper = trimmed.toUpperCase();
              let lineCls = "tc-header-line-input";
              if (!isRight) {
                if (upper.startsWith("UBND")) lineCls += " tc-hdr-parent";
                else if (upper.includes("TRẠM Y TẾ") || upper.startsWith("TYT ")) lineCls += " tc-hdr-org";
                else if (upper.startsWith("MÃ HIỆU")) lineCls += " tc-hdr-meta";
                else lineCls += " tc-hdr-num";
              } else {
                if (upper.includes("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM")) lineCls += " tc-hdr-motto-top";
                else if (upper.includes("ĐỘC LẬP") && upper.includes("HẠNH PHÚC")) lineCls += " tc-hdr-motto-sub";
                else lineCls += " tc-hdr-date";
              }
              cellHtml += `<input type="text" class="${lineCls}" value="${escapeHtml(trimmed)}" ${roAttr} oninput="onTieuChiHeaderLineInput('${criterion}', ${bIdx}, ${rIdx}, ${cIdx}, ${lIdx}, this)" />`;
            });
            html += `<td class="${isRight ? "tc-hdr-col-right" : "tc-hdr-col-left"}">${cellHtml}</td>`;
          });
          html += "</tr>";
        });
        html += "</tbody></table>";
      } else if (blk.role === "signature") {
        html += `<table class="tc-doc-sig-table"><tbody>`;
        rows.forEach((row, rIdx) => {
          html += "<tr>";
          row.forEach((cell, cIdx) => {
            html += `
              <td>
                <textarea class="tc-cell-input" rows="2" style="text-align:center; font-weight:600;" ${roAttr}
                  oninput="onTieuChiCellInput('${criterion}', ${bIdx}, ${rIdx}, ${cIdx}, this)">${escapeHtml(cell)}</textarea>
              </td>
            `;
          });
          html += "</tr>";
        });
        html += "</tbody></table>";
      } else {
        const headerRows = Number(blk.header_rows ?? 1);
        const isKv = Boolean(blk.is_key_value);
        html += `<div class="tc-table-block">`;
        if (canWrite && !isKv) {
          html += `
            <div class="tc-table-actions no-print">
              <button type="button" class="btn btn-sm btn-outline" onclick="addTieuChiTableRow('${criterion}', ${bIdx})">+ Thêm dòng</button>
            </div>
          `;
        }
        html += `<table class="tc-data-table">`;
        if (!isKv && headerRows > 0 && rows.length > 0) {
          html += "<thead>";
          for (let rIdx = 0; rIdx < Math.min(headerRows, rows.length); rIdx++) {
            const row = rows[rIdx];
            // Check if merged banner row (all identical)
            const uniqueVals = new Set(row);
            if (rIdx === 0 && headerRows === 2 && uniqueVals.size === 1) {
              html += `<tr><th colspan="${row.length + (canWrite ? 1 : 0)}">
                <textarea class="tc-cell-input" rows="1" style="text-align:left; font-weight:700;" ${roAttr}
                  oninput="onTieuChiBannerInput('${criterion}', ${bIdx}, ${rIdx}, this)">${escapeHtml(row[0])}</textarea>
              </th></tr>`;
            } else {
              html += "<tr>";
              row.forEach((cell, cIdx) => {
                html += `<th>
                  <textarea class="tc-cell-input" rows="1" style="text-align:center; font-weight:700;" ${roAttr}
                    oninput="onTieuChiCellInput('${criterion}', ${bIdx}, ${rIdx}, ${cIdx}, this)">${escapeHtml(cell)}</textarea>
                </th>`;
              });
              if (canWrite) html += `<th class="no-print" style="width:42px;">Xóa</th>`;
              html += "</tr>";
            }
          }
          html += "</thead>";
        }
        html += "<tbody>";
        const startRow = isKv ? 0 : Math.min(headerRows, rows.length);
        for (let rIdx = startRow; rIdx < rows.length; rIdx++) {
          const row = rows[rIdx];
          html += "<tr>";
          row.forEach((cell, cIdx) => {
            const colStyle = isKv && cIdx === 0 ? "font-weight:700; width:34%; background:#f8fafc;" : "";
            html += `<td style="${colStyle}">
              <textarea class="tc-cell-input" rows="1" ${roAttr}
                oninput="onTieuChiCellInput('${criterion}', ${bIdx}, ${rIdx}, ${cIdx}, this)">${escapeHtml(cell)}</textarea>
            </td>`;
          });
          if (canWrite && !isKv) {
            html += `<td class="no-print" style="text-align:center; vertical-align:middle;">
              <button type="button" class="tc-row-del-btn" title="Xóa dòng" onclick="deleteTieuChiTableRow('${criterion}', ${bIdx}, ${rIdx})">✕</button>
            </td>`;
          }
          html += "</tr>";
        }
        html += "</tbody></table></div>";
      }
    }
  });

  paper.innerHTML = html || `<div class="tc-empty-state">Biểu mẫu trống.</div>`;
  paper.querySelectorAll("textarea").forEach(_tcAutoResize);
}

function onTieuChiParaInput(criterion, bIdx, el) {
  _tcAutoResize(el);
  const form = STATE.tieuchi[criterion].activeForm;
  if (!form) return;
  form.data.blocks[bIdx].text = el.value;
  scheduleTieuChiAutoSave(criterion);
}

function onTieuChiCellInput(criterion, bIdx, rIdx, cIdx, el) {
  _tcAutoResize(el);
  const form = STATE.tieuchi[criterion].activeForm;
  if (!form) return;
  form.data.blocks[bIdx].rows[rIdx][cIdx] = el.value;
  scheduleTieuChiAutoSave(criterion);
}

function onTieuChiHeaderLineInput(criterion, bIdx, rIdx, cIdx, lineIdx, el) {
  const form = STATE.tieuchi[criterion].activeForm;
  if (!form) return;
  const raw = String(form.data.blocks[bIdx].rows[rIdx][cIdx] || "");
  const lines = raw.split("\n");
  while (lines.length <= lineIdx) lines.push("");
  lines[lineIdx] = el.value;
  form.data.blocks[bIdx].rows[rIdx][cIdx] = lines.join("\n");
  scheduleTieuChiAutoSave(criterion);
}

function onTieuChiBannerInput(criterion, bIdx, rIdx, el) {
  _tcAutoResize(el);
  const form = STATE.tieuchi[criterion].activeForm;
  if (!form) return;
  const row = form.data.blocks[bIdx].rows[rIdx];
  for (let i = 0; i < row.length; i++) row[i] = el.value;
  scheduleTieuChiAutoSave(criterion);
}

function addTieuChiTableRow(criterion, bIdx) {
  const form = STATE.tieuchi[criterion].activeForm;
  if (!form) return;
  const blk = form.data.blocks[bIdx];
  const colCount = blk.rows.length > 0 ? blk.rows[0].length : 1;
  const newRow = new Array(colCount).fill("");
  // Auto-increment STT if first column is STT
  const headerRows = Number(blk.header_rows ?? 1);
  if (blk.rows.length > 0 && /^stt$/i.test((blk.rows[Math.max(0, headerRows - 1)][0] || "").trim())) {
    newRow[0] = String(blk.rows.length - headerRows + 1);
  }
  blk.rows.push(newRow);
  renderTieuChiEditor(criterion);
  scheduleTieuChiAutoSave(criterion);
}

function deleteTieuChiTableRow(criterion, bIdx, rIdx) {
  const form = STATE.tieuchi[criterion].activeForm;
  if (!form) return;
  const blk = form.data.blocks[bIdx];
  if (blk.rows.length <= Number(blk.header_rows ?? 1) + 1) {
    showToast("Cần giữ lại ít nhất 1 dòng dữ liệu trong bảng.", true);
    return;
  }
  blk.rows.splice(rIdx, 1);
  renderTieuChiEditor(criterion);
  scheduleTieuChiAutoSave(criterion);
}

function scheduleTieuChiAutoSave(criterion) {
  if (!_tcCanWrite()) return;
  const slot = STATE.tieuchi[criterion];
  if (!slot.activeForm) return;
  _tcSetSaveStatus(criterion, "Đang lưu...", "saving");
  if (slot.saveTimer) clearTimeout(slot.saveTimer);
  slot.saveTimer = setTimeout(() => performTieuChiSave(criterion), 600);
}

async function performTieuChiSave(criterion) {
  const slot = STATE.tieuchi[criterion];
  const form = slot.activeForm;
  if (!form) return;
  try {
    const res = await apiFetch(`/api/tieuchi/forms/${encodeURIComponent(form.form_id)}?fiscal_year=${STATE.fiscalYear}`, {
      method: "PUT",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ data: form.data, fiscal_year: STATE.fiscalYear }),
    });
    const timePart = (res.updated_at || "").split(" ")[1] || res.updated_at;
    _tcSetSaveStatus(criterion, `Đã tự động lưu lúc ${timePart}`, "saved");
    // Update sidebar saved indicator
    const item = slot.items.find((x) => x.form_id === form.form_id);
    if (item && !item.has_saved) {
      item.has_saved = true;
      item.updated_at = res.updated_at;
      renderTieuChiList(criterion);
    }
  } catch (err) {
    _tcSetSaveStatus(criterion, "Lỗi lưu tự động!", "error");
    showToast(err.message || "Không thể tự động lưu biểu mẫu.", true);
  }
}

async function resetTieuChiForm(criterion) {
  const form = STATE.tieuchi[criterion].activeForm;
  if (!form) return;
  if (!confirm(`Khôi phục biểu mẫu "${form.code}" về dữ liệu gốc ban đầu? Các chỉnh sửa đã lưu sẽ bị xóa.`)) return;
  try {
    const res = await apiFetch(`/api/tieuchi/forms/${encodeURIComponent(form.form_id)}/reset?fiscal_year=${STATE.fiscalYear}`, {
      method: "POST",
    });
    form.data = res.data;
    form.has_saved = false;
    const item = STATE.tieuchi[criterion].items.find((x) => x.form_id === form.form_id);
    if (item) item.has_saved = false;
    _tcSetSaveStatus(criterion, "Đã khôi phục bản gốc", "");
    renderTieuChiList(criterion);
    renderTieuChiEditor(criterion);
    showToast("Đã khôi phục biểu mẫu về dữ liệu gốc.");
  } catch (err) {
    showToast(err.message || "Không thể khôi phục biểu mẫu.", true);
  }
}

function onTieuChiDocDateChange(criterion, dateStr) {
  const form = STATE.tieuchi[criterion].activeForm;
  if (!form || !dateStr) return;
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(dateStr.trim());
  if (!m) return;
  const formatted = `Lang Biang – Đà Lạt, ngày ${m[3]} tháng ${m[2]} năm ${m[1]}`;
  const blocks = form.data?.blocks || [];
  let updated = false;
  blocks.forEach((blk) => {
    if (blk.type === "table" && blk.role === "header" && blk.rows?.[0]?.length >= 2) {
      const lines = String(blk.rows[0][1] || "").split("\n");
      const newLines = lines.map((ln) => {
        if (ln.toLowerCase().includes("ngày") && ln.toLowerCase().includes("tháng") && ln.toLowerCase().includes("năm")) {
          updated = true;
          return formatted;
        }
        return ln;
      });
      blk.rows[0][1] = newLines.join("\n");
    }
  });
  if (updated) {
    renderTieuChiEditor(criterion);
    if (_tcCanWrite()) scheduleTieuChiAutoSave(criterion);
  }
}

function exportTieuChiDocx(criterion) {
  const form = STATE.tieuchi[criterion].activeForm;
  if (!form) return;
  const params = new URLSearchParams({ fiscal_year: String(STATE.fiscalYear) });
  const docDate = document.getElementById(`${criterion}DocDate`)?.value || "";
  if (docDate) params.set("doc_date", docDate);
  window.location.href = `/api/tieuchi/forms/${encodeURIComponent(form.form_id)}/export-docx?${params.toString()}`;
}

function printTieuChiForm(criterion) {
  const form = STATE.tieuchi[criterion].activeForm;
  if (!form) return;
  const blocks = form.data?.blocks || [];
  let maxCols = 0;
  blocks.forEach((blk) => {
    if (blk.type === "table" && blk.role !== "header" && blk.role !== "signature") {
      (blk.rows || []).forEach((r) => {
        if (r.length > maxCols) maxCols = r.length;
      });
    }
  });
  applyPrintOrientation(maxCols >= 6 ? "landscape" : "portrait");
  document.body.classList.add("printing-tieuchi");
  window.print();
  setTimeout(() => document.body.classList.remove("printing-tieuchi"), 500);
}

// ---------------- QR Code (LAN) & Batch Label Printing ----------------
const QR_LABEL_PRESETS_UI = {
  a4_3x7: { cols: 3, widthMm: 63.5, heightMm: 38.1 },
  a4_2x5: { cols: 2, widthMm: 95.0, heightMm: 52.0 },
  a4_3x8: { cols: 3, widthMm: 64.0, heightMm: 33.8 },
  a4_2x4: { cols: 2, widthMm: 95.0, heightMm: 66.0 },
};

async function loadQrLabelsView() {
  await loadLanNetworkConfig();
  await loadQrEquipmentList();
}

async function loadLanNetworkConfig() {
  try {
    const cfg = await apiFetch("/api/system/network-config");
    STATE.qr.networkConfig = cfg;
    const schemeEl = document.getElementById("lanScheme");
    const ipEl = document.getElementById("lanIpInput");
    const portEl = document.getElementById("lanPortInput");
    if (schemeEl) schemeEl.value = cfg.lan_scheme || "http";
    if (ipEl) ipEl.value = cfg.lan_ip || "";
    if (portEl) portEl.value = cfg.lan_port || "8000";

    const ipsBox = document.getElementById("detectedIpsBox");
    if (ipsBox) {
      const ips = cfg.detected_ips || [];
      ipsBox.innerHTML = ips.length
        ? ips.map((ip) => `<button type="button" class="ip-chip ${ip === cfg.lan_ip ? "active" : ""}" onclick="applyDetectedIp('${escapeHtml(ip)}')">📡 ${escapeHtml(ip)}</button>`).join("")
        : `<span class="text-muted">Chưa dò thấy IP LAN (kiểm tra kết nối Wi-Fi/LAN)</span>`;
    }
    updateLanPreviewUrl();
  } catch (err) {
    showToast(err.message || "Không tải được cấu hình mạng LAN.", true);
  }
}

function applyDetectedIp(ip) {
  const ipEl = document.getElementById("lanIpInput");
  if (ipEl) ipEl.value = ip;
  updateLanPreviewUrl();
}

function _computeDraftLanBaseUrl() {
  const scheme = document.getElementById("lanScheme")?.value || "http";
  const ip = (document.getElementById("lanIpInput")?.value || "").trim() || "127.0.0.1";
  const port = (document.getElementById("lanPortInput")?.value || "").trim();
  const omitPort = !port || (scheme === "http" && port === "80") || (scheme === "https" && port === "443");
  return omitPort ? `${scheme}://${ip}` : `${scheme}://${ip}:${port}`;
}

function updateLanPreviewUrl() {
  const baseUrl = _computeDraftLanBaseUrl();
  const ip = (document.getElementById("lanIpInput")?.value || "").trim().toLowerCase();
  const isLocal = ["localhost", "127.0.0.1", "0.0.0.0", "::1", ""].includes(ip);

  const previewEl = document.getElementById("lanPreviewUrl");
  if (previewEl) previewEl.textContent = `${baseUrl}/thiet-bi/1`;

  const warnEl = document.getElementById("lanLocalhostWarn");
  if (warnEl) warnEl.classList.toggle("hidden", !isLocal);

  const badgeEl = document.getElementById("lanStatusBadge");
  if (badgeEl) {
    badgeEl.textContent = isLocal ? "⚠️ Đang là Localhost" : `✅ LAN: ${baseUrl}`;
    badgeEl.className = isLocal ? "badge badge-repair" : "badge badge-good";
  }
}

async function saveLanNetworkConfig() {
  const payload = {
    lan_scheme: document.getElementById("lanScheme").value,
    lan_ip: document.getElementById("lanIpInput").value.trim(),
    lan_port: document.getElementById("lanPortInput").value.trim(),
  };
  try {
    const res = await apiFetch("/api/system/network-config", {
      method: "PUT",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    });
    STATE.qr.networkConfig = res;
    STATE.qr.cacheBust = Date.now();
    showToast(`Đã lưu địa chỉ LAN cho mã QR: ${res.base_url}`);
    await loadLanNetworkConfig();
    await loadQrEquipmentList();
  } catch (err) {
    showToast(err.message || "Không thể lưu cấu hình LAN.", true);
  }
}

async function loadQrEquipmentList() {
  const params = new URLSearchParams({ fiscal_year: String(STATE.fiscalYear) });
  const tramId = getGlobalStationId();
  if (tramId) params.set("diem_tram_id", tramId);
  const st = document.getElementById("qrStatusFilter")?.value || "";
  if (st) params.set("tinh_trang", st);
  const grp = document.getElementById("qrGroupFilter")?.value || "";
  if (grp) params.set("nhom_thiet_bi", grp);
  const q = document.getElementById("qrSearch")?.value.trim() || "";
  if (q) params.set("q", q);

  try {
    const data = await apiFetch(`/api/equipment?${params.toString()}`);
    const baseUrl = STATE.qr.networkConfig?.base_url || _computeDraftLanBaseUrl();
    STATE.qr.items = (data.items || []).map((eq) => ({
      ...eq,
      profile_url: `${baseUrl.replace(/\/$/, "")}/thiet-bi/${eq.id}`,
      qr_svg_url: `/api/equipment/${eq.id}/qr.svg?t=${STATE.qr.cacheBust}`,
    }));
    renderQrEquipmentTable();
    renderQrLabelPreview();
  } catch (err) {
    showToast(err.message || "Không tải được danh sách thiết bị.", true);
  }
}

function renderQrEquipmentTable() {
  const tbody = document.getElementById("qrEquipmentTableBody");
  if (!tbody) return;
  const items = STATE.qr.items || [];
  const canWrite = window.CURRENT_USER.role !== "viewer";
  tbody.innerHTML = items.map((eq) => {
    const checked = STATE.qr.selectedIds.has(eq.id);
    const dept = eq.vi_tri_su_dung ? `${eq.ten_diem_tram} — ${eq.vi_tri_su_dung}` : eq.ten_diem_tram;
    const rec = eq.reconcile_info || {};
    const checks = (rec.checks || []).slice(0, 4);
    const chipsHtml = checks.map((c) => `
      <span class="rec-mini-chip ${c.ok ? "ok" : "miss"}" title="${escapeHtml(c.label)}">${escapeHtml(c.short)}${c.ok ? "✓" : "✗"}</span>
    `).join("");
    return `
      <tr>
        <td class="text-center">
          <input type="checkbox" ${checked ? "checked" : ""} onchange="toggleQrItem(${eq.id}, this.checked)" />
        </td>
        <td class="qr-thumb-cell">
          <img src="${eq.qr_svg_url}" alt="QR ${escapeHtml(eq.ma_tai_san)}" loading="lazy" />
        </td>
        <td><code>${escapeHtml(eq.ma_tai_san)}</code></td>
        <td>
          <strong>${escapeHtml(eq.ten_thiet_bi)}</strong>
          ${rec.subsystem ? `<div style="margin-top:2px;"><span class="badge badge-info" style="font-size:10.5px; padding:1px 6px;">📂 ${escapeHtml(rec.subsystem)}</span></div>` : ""}
        </td>
        <td>
          <div>${escapeHtml(eq.so_serial || "—")}</div>
          <div class="text-muted">${escapeHtml(eq.model || "")}</div>
        </td>
        <td>${escapeHtml(dept)}</td>
        <td>
          <div style="display:flex; gap:3px; flex-wrap:wrap; margin-bottom:4px;">${chipsHtml}</div>
          <div style="display:flex; align-items:center; gap:6px; flex-wrap:wrap;">
            <span class="text-muted" style="font-size:11.5px; font-weight:600;">${escapeHtml(rec.reconcile_code || "Chưa đồng bộ")}</span>
            ${canWrite ? `<button type="button" class="btn btn-sm btn-outline" style="padding:2px 7px; font-size:11.5px;" onclick="openEquipmentDossierModal(${eq.id})">🔗 Ghép hồ sơ</button>` : ""}
          </div>
        </td>
        <td>${statusBadge(eq.tinh_trang)}</td>
        <td style="white-space:nowrap;">
          <a class="btn btn-sm btn-outline" href="/thiet-bi/${eq.id}" target="_blank">📱 Mở hồ sơ</a>
          <div class="text-muted" style="font-size:11px; margin-top:2px;">${escapeHtml(eq.profile_url)}</div>
        </td>
      </tr>
    `;
  }).join("") || `<tr><td colspan="9" class="text-center text-muted">Không có thiết bị phù hợp trong kỳ làm việc này.</td></tr>`;

  updateQrSelectedCounter();
}

function updateQrSelectedCounter() {
  const cnt = STATE.qr.selectedIds.size;
  const el = document.getElementById("qrSelectedCounter");
  if (el) el.textContent = `Đã chọn: ${cnt} thiết bị`;
  const hdr = document.getElementById("qrCheckAllHeader");
  if (hdr) {
    const items = STATE.qr.items || [];
    hdr.checked = items.length > 0 && items.every((it) => STATE.qr.selectedIds.has(it.id));
  }
}

function toggleQrItem(id, checked) {
  if (checked) STATE.qr.selectedIds.add(id);
  else STATE.qr.selectedIds.delete(id);
  updateQrSelectedCounter();
  renderQrLabelPreview();
}

function toggleQrSelectAll(checked) {
  (STATE.qr.items || []).forEach((it) => {
    if (checked) STATE.qr.selectedIds.add(it.id);
    else STATE.qr.selectedIds.delete(it.id);
  });
  renderQrEquipmentTable();
  renderQrLabelPreview();
}

async function batchGenerateQrAll() {
  const tramId = getGlobalStationId();
  const payload = {
    fiscal_year: STATE.fiscalYear,
    diem_tram_id: tramId ? Number(tramId) : null,
    tinh_trang: document.getElementById("qrStatusFilter")?.value || null,
    nhom_thiet_bi: document.getElementById("qrGroupFilter")?.value || null,
    q: document.getElementById("qrSearch")?.value.trim() || null,
  };
  try {
    const res = await apiFetch("/api/qr/batch-generate", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    });
    STATE.qr.networkConfig = res.network_config;
    STATE.qr.cacheBust = Date.now();
    STATE.qr.items = res.items || [];
    STATE.qr.selectedIds = new Set(STATE.qr.items.map((it) => it.id));
    renderQrEquipmentTable();
    renderQrLabelPreview();
    showToast(`Đã tạo mã QR hàng loạt cho ${res.count} thiết bị theo địa chỉ ${res.network_config.base_url}!`);
  } catch (err) {
    showToast(err.message || "Không thể tạo mã QR hàng loạt.", true);
  }
}

async function openSingleQrLabel(equipId) {
  STATE.qr.selectedIds = new Set([equipId]);
  switchView("qr-labels");
}

function onQrPresetChange() {
  const preset = document.getElementById("qrLabelPreset")?.value || "a4_3x7";
  const customWrap = document.getElementById("qrCustomDimsWrap");
  if (customWrap) customWrap.classList.toggle("hidden", preset !== "custom");
  renderQrLabelPreview();
}

function _getActiveLabelLayout() {
  const preset = document.getElementById("qrLabelPreset")?.value || "a4_3x7";
  if (preset === "custom") {
    const widthMm = Math.max(35, Math.min(195, parseFloat(document.getElementById("qrCustomW")?.value || "70")));
    const heightMm = Math.max(22, Math.min(140, parseFloat(document.getElementById("qrCustomH")?.value || "42")));
    const cols = Math.max(1, Math.min(4, parseInt(document.getElementById("qrCustomCols")?.value || "2", 10)));
    return { preset, cols, widthMm, heightMm };
  }
  const cfg = QR_LABEL_PRESETS_UI[preset] || QR_LABEL_PRESETS_UI.a4_3x7;
  return { preset, ...cfg };
}

function renderQrLabelPreview() {
  const sheet = document.getElementById("qrPrintSheet");
  if (!sheet) return;
  const selected = (STATE.qr.items || []).filter((it) => STATE.qr.selectedIds.has(it.id));
  if (!selected.length) {
    sheet.style.gridTemplateColumns = "1fr";
    sheet.innerHTML = `<div class="text-center text-muted" style="padding:28px 16px;">Hãy tích chọn thiết bị ở bảng trên hoặc bấm <strong>"⚡ Tạo mã QR hàng loạt (Tất cả)"</strong> để xem trước và in tem nhãn QR.</div>`;
    return;
  }

  const layout = _getActiveLabelLayout();
  sheet.style.gridTemplateColumns = `repeat(${layout.cols}, ${layout.widthMm}mm)`;
  const isCompact = layout.heightMm <= 39;

  sheet.innerHTML = selected.map((eq) => {
    const dept = eq.vi_tri_su_dung ? `${eq.ten_diem_tram} - ${eq.vi_tri_su_dung}` : (eq.ten_diem_tram || "-");
    const rec = eq.reconcile_info || {};
    const recSummary = rec.label_summary || "ĐS: 0HS";
    const recCode = rec.reconcile_code || "";
    return `
      <div class="qr-label-card ${isCompact ? "compact" : ""}" style="width:${layout.widthMm}mm; height:${layout.heightMm}mm;">
        <div class="qr-label-head">TYT P. LANGBIANG - ĐÀ LẠT • TEM QR ĐỐI SOÁT TTBYT</div>
        <div class="qr-label-body">
          <div class="qr-label-qr">
            <img src="${eq.qr_svg_url}" alt="QR ${escapeHtml(eq.ma_tai_san)}" />
          </div>
          <div class="qr-label-meta">
            <div class="qr-label-name">${escapeHtml(eq.ten_thiet_bi)}</div>
            <div class="qr-label-line"><span>Mã TS:</span> <strong class="qr-code-txt">${escapeHtml(eq.ma_tai_san)}</strong></div>
            <div class="qr-label-line"><span>Serial:</span> ${escapeHtml(eq.so_serial || "—")}</div>
            <div class="qr-label-line"><span>Khoa/Phòng:</span> <strong class="qr-dept-txt">${escapeHtml(dept)}</strong></div>
            <div class="qr-label-line qr-rec-line ${rec.is_complete ? "ok" : "warn"}"><span>Hồ sơ:</span> <strong>${escapeHtml(recSummary)}</strong></div>
            ${!isCompact && recCode ? `<div class="qr-label-line"><span>Mã ĐS:</span> ${escapeHtml(recCode)}</div>` : ""}
          </div>
        </div>
      </div>
    `;
  }).join("");
}

// ---------------- Đồng bộ & Ghép hồ sơ vào đúng từng máy ----------------
let _QR_DS_CATALOG = [];
let _QR_DS_SELECTED = new Set();

async function syncAllDossiersToQr() {
  const tramId = getGlobalStationId();
  const payload = {
    fiscal_year: STATE.fiscalYear,
    diem_tram_id: tramId ? Number(tramId) : null,
  };
  try {
    const res = await apiFetch("/api/qr/sync-dossiers", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    });
    STATE.qr.cacheBust = Date.now();
    showToast(`Đồng bộ phân hệ TC14 & TC16 thành công! Khớp ${res.matched_equipment}/${res.equipment_count} máy với ${res.total_links} hồ sơ (TC14: ${res.tc14_links || 0}, TC16: ${res.tc16_links || 0}).`);
    await loadQrEquipmentList();
  } catch (err) {
    showToast(err.message || "Không thể đồng bộ hồ sơ.", true);
  }
}

async function openEquipmentDossierModal(equipId) {
  try {
    const data = await apiFetch(`/api/equipment/${equipId}/synced-dossiers`);
    const eq = data.equipment;
    const rec = data.reconcile_info || {};
    _QR_DS_CATALOG = data.catalog || [];
    _QR_DS_SELECTED = new Set((data.synced || []).map((s) => `${s.source_type}::${s.source_key}`));

    document.getElementById("qrDsEquipId").value = eq.id;
    document.getElementById("qrDsModalTitle").textContent = `🔗 Ghép & Đối soát hồ sơ: ${eq.ma_tai_san}`;
    document.getElementById("qrDsEquipInfo").innerHTML = `
      <div style="font-weight:700; color:var(--primary); font-size:14.5px;">${escapeHtml(eq.ten_thiet_bi)}</div>
      <div class="text-muted" style="margin-top:3px;">
        Mã TS: <code>${escapeHtml(eq.ma_tai_san)}</code> • Model: <strong>${escapeHtml(eq.model || "—")}</strong> • Serial: <strong>${escapeHtml(eq.so_serial || "—")}</strong> • ${escapeHtml(eq.ten_diem_tram)}
      </div>
      <div style="margin-top:6px; font-size:12.5px;">
        Trạng thái đối soát: <strong style="color:var(--primary);">${escapeHtml(rec.label_summary || "")}</strong> (<code>${escapeHtml(rec.reconcile_code || "")}</code>)
      </div>
    `;
    document.getElementById("qrDsSearch").value = "";
    document.getElementById("qrDsCatFilter").value = "";
    renderDossierCatalogPicker();
    openModal("qrDossierSyncModal");
  } catch (err) {
    showToast(err.message || "Không tải được danh mục hồ sơ của thiết bị.", true);
  }
}

function renderDossierCatalogPicker() {
  const q = (document.getElementById("qrDsSearch")?.value || "").trim().toLowerCase();
  const cat = document.getElementById("qrDsCatFilter")?.value || "";
  const list = _QR_DS_CATALOG.filter((c) => {
    if (cat === "chung_tu" && c.source_type !== "chung_tu") return false;
    if (cat === "tc16" && c.criterion !== "tc16") return false;
    if (cat && cat !== "chung_tu" && cat !== "tc16" && c.doc_category !== cat) return false;
    if (q) {
      const hay = `${c.doc_title} ${c.filename} ${c.doc_code} ${c.doc_category}`.toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });

  // Sort already-selected items to top for effortless review
  list.sort((a, b) => {
    const ka = _QR_DS_SELECTED.has(`${a.source_type}::${a.source_key}`) ? 0 : 1;
    const kb = _QR_DS_SELECTED.has(`${b.source_type}::${b.source_key}`) ? 0 : 1;
    return ka - kb;
  });

  const box = document.getElementById("qrDsCatalogList");
  if (!box) return;
  box.innerHTML = list.map((c) => {
    const key = `${c.source_type}::${c.source_key}`;
    const checked = _QR_DS_SELECTED.has(key);
    return `
      <label style="display:flex; align-items:flex-start; gap:8px; padding:7px 8px; border-bottom:1px solid #f1f5f9; cursor:pointer; background:${checked ? "#f0fdfa" : "#fff"};">
        <input type="checkbox" ${checked ? "checked" : ""} onchange="toggleDossierCatalogKey('${escapeHtml(key)}', this.checked)" style="margin-top:3px;" />
        <div style="flex:1; min-width:0;">
          <div style="font-weight:600; font-size:13px; color:#0f172a;">${escapeHtml(c.doc_title)}</div>
          <div class="text-muted" style="font-size:11.5px;">
            <span class="badge badge-maint" style="font-size:10.5px; padding:1px 6px;">${escapeHtml(c.doc_category)}</span>
            ${c.doc_code ? `<code>${escapeHtml(c.doc_code)}</code> • ` : ""}${escapeHtml(c.filename)}
          </div>
        </div>
        ${c.preview_url ? `<a href="${escapeHtml(c.preview_url)}" target="_blank" class="btn btn-sm btn-outline" style="padding:2px 7px; font-size:11.5px;" onclick="event.stopPropagation()">Xem</a>` : ""}
      </label>
    `;
  }).join("") || `<div class="text-center text-muted" style="padding:20px;">Không tìm thấy hồ sơ phù hợp.</div>`;
}

function toggleDossierCatalogKey(key, checked) {
  if (checked) _QR_DS_SELECTED.add(key);
  else _QR_DS_SELECTED.delete(key);
}

async function saveEquipmentDossierLinks() {
  const equipId = document.getElementById("qrDsEquipId").value;
  const links = Array.from(_QR_DS_SELECTED).map((k) => {
    const idx = k.indexOf("::");
    return { source_type: k.slice(0, idx), source_key: k.slice(idx + 2) };
  });
  try {
    const res = await apiFetch(`/api/equipment/${equipId}/synced-dossiers`, {
      method: "PUT",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ links }),
    });
    showToast(`Đã cập nhật ${links.length} hồ sơ đồng bộ (${res.reconcile_info?.label_summary || ""}) vào mã QR thiết bị!`);
    closeModal("qrDossierSyncModal");
    await loadQrEquipmentList();
  } catch (err) {
    showToast(err.message || "Không thể lưu đồng bộ hồ sơ.", true);
  }
}

function printQrLabelsBrowser() {
  if (!STATE.qr.selectedIds.size) {
    showToast("Vui lòng chọn ít nhất 1 thiết bị để in tem nhãn QR.", true);
    return;
  }
  applyPrintOrientation("portrait");
  document.body.classList.add("printing-qr-labels");
  window.print();
  setTimeout(() => document.body.classList.remove("printing-qr-labels"), 500);
}

async function downloadQrLabelsPdf() {
  const ids = (STATE.qr.items || []).filter((it) => STATE.qr.selectedIds.has(it.id)).map((it) => it.id);
  if (!ids.length) {
    showToast("Vui lòng chọn ít nhất 1 thiết bị để tải PDF tem nhãn QR.", true);
    return;
  }
  const layout = _getActiveLabelLayout();
  try {
    const res = await fetch("/api/qr/labels/pdf", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        equipment_ids: ids,
        preset: layout.preset,
        custom_width_mm: layout.preset === "custom" ? layout.widthMm : null,
        custom_height_mm: layout.preset === "custom" ? layout.heightMm : null,
        custom_cols: layout.preset === "custom" ? layout.cols : null,
      }),
    });
    if (!res.ok) {
      const err = await res.json().catch(() => ({}));
      throw new Error(err.detail || "Không thể tạo file PDF tem nhãn.");
    }
    const blob = await res.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `tem_nhan_qr_ttbyt_${ids.length}_tem.pdf`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
    showToast(`Đã xuất file PDF gồm ${ids.length} tem nhãn QR!`);
  } catch (err) {
    showToast(err.message || "Lỗi xuất PDF tem nhãn.", true);
  }
}
