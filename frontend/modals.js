/* ============================================================
   modals.js — Settings Modal, Workload Drawer, Export NV Modal,
               and Export Báo Cáo BC Right Sidebar
   ============================================================ */
(function (global) {
  "use strict";

  const ISATS = (global.ISATS = global.ISATS || {});

  function escapeHtml(str) {
    return String(str == null ? "" : str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function isoToDmy(iso) {
    if (!iso || !/^\d{4}-\d{2}-\d{2}$/.test(iso)) return "";
    const [y, m, d] = iso.split("-");
    return `${d}/${m}/${y}`;
  }

  function dmyToIso(dmy) {
    if (!dmy) return "";
    const m = dmy.trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (!m) return "";
    return `${m[3]}-${m[2].padStart(2, "0")}-${m[1].padStart(2, "0")}`;
  }

  /* ==========================================================
     1. SETTINGS MODAL
     ========================================================== */
  class SettingsModal {
    constructor(app) {
      this.app = app;
      this.backdrop = document.getElementById("settings-modal");
      this.mode = "google_sheets";

      this.sheetUrlEl = document.getElementById("cfg-sheet-url");
      this.lookerUrlEl = document.getElementById("cfg-looker-url");

      this.credStatusEl = document.getElementById("cfg-cred-status");
      this.emailWrapEl = document.getElementById("cfg-email-wrap");
      this.saEmailEl = document.getElementById("cfg-sa-email");
      this.copyEmailBtn = document.getElementById("btn-copy-sa-email");
      this.credFileEl = document.getElementById("cfg-cred-file");
      this.togglePasteBtn = document.getElementById("btn-toggle-paste-json");
      this.pasteWrapEl = document.getElementById("cfg-cred-paste-wrap");
      this.credTextEl = document.getElementById("cfg-cred-text");
      this.uploadPasteBtn = document.getElementById("btn-upload-paste-json");

      this.testResultEl = document.getElementById("cfg-test-result");
      this.testBtn = document.getElementById("btn-test-conn");
      this.saveBtn = document.getElementById("btn-save-config");

      this._bind();
    }

    _bind() {
      this.copyEmailBtn.addEventListener("click", () => {
        const email = this.saEmailEl.textContent.trim();
        if (!email) return;
        if (navigator.clipboard) {
          navigator.clipboard.writeText(email).catch(() => {});
        }
        this.app.toast("Đã sao chép email Service Account", "success");
      });

      this.credFileEl.addEventListener("change", async () => {
        const file = this.credFileEl.files && this.credFileEl.files[0];
        if (!file) return;
        try {
          const res = await ISATS.api.uploadCredentialsFile(file);
          this._showCredEmail(res.service_account_email);
          this.app.toast("Đã tải lên credentials.json thành công", "success");
        } catch (err) {
          this.app.toast("Lỗi tải credentials: " + err.message, "error");
        } finally {
          this.credFileEl.value = "";
        }
      });

      this.togglePasteBtn.addEventListener("click", () => {
        this.pasteWrapEl.classList.toggle("hidden");
      });

      this.uploadPasteBtn.addEventListener("click", async () => {
        const raw = this.credTextEl.value.trim();
        if (!raw) {
          this.app.toast("Vui lòng dán nội dung JSON credentials", "warn");
          return;
        }
        try {
          const res = await ISATS.api.uploadCredentialsJson(raw);
          this._showCredEmail(res.service_account_email);
          this.pasteWrapEl.classList.add("hidden");
          this.credTextEl.value = "";
          this.app.toast("Đã lưu JSON credentials thành công", "success");
        } catch (err) {
          this.app.toast("JSON không hợp lệ: " + err.message, "error");
        }
      });

      this.testBtn.addEventListener("click", () => this.testConnection());
      this.saveBtn.addEventListener("click", () => this.save());
    }

    _showCredEmail(email) {
      if (email) {
        this.credStatusEl.textContent = "✅ Đã cấu hình Service Account:";
        this.saEmailEl.textContent = email;
        this.emailWrapEl.classList.remove("hidden");
      } else {
        this.credStatusEl.textContent = "⚠️ Chưa cấu hình credentials.json";
        this.saEmailEl.textContent = "";
        this.emailWrapEl.classList.add("hidden");
      }
    }

    async open() {
      this.testResultEl.classList.add("hidden");
      this.backdrop.classList.remove("hidden");
      try {
        const cfg = await ISATS.api.getConfig();
        this.sheetUrlEl.value = cfg.sheet_url || cfg.spreadsheet_id || "";
        this.lookerUrlEl.value = cfg.looker_studio_url || "";
        this._showCredEmail(cfg.has_credentials ? cfg.service_account_email : "");
      } catch (err) {
        this.app.toast("Không thể đọc cấu hình: " + err.message, "error");
      }
    }

    close() {
      this.backdrop.classList.add("hidden");
    }

    async testConnection() {
      this.testBtn.disabled = true;
      this.testResultEl.className = "test-result";
      this.testResultEl.textContent = "Đang kiểm tra kết nối...";
      this.testResultEl.classList.remove("hidden");
      try {
        // Save current fields before testing so backend tests latest URL/mode
        await ISATS.api.saveConfig({
          sheet_url: this.sheetUrlEl.value.trim(),
          data_source_mode: "google_sheets",
          looker_studio_url: this.lookerUrlEl.value.trim(),
        });
        const res = await ISATS.api.testConnection();
        if (res.ok) {
          const tabsCount = Array.isArray(res.tabs) ? res.tabs.length : 0;
          this.testResultEl.className = "test-result ok";
          this.testResultEl.innerHTML =
            `✅ Kết nối thành công! File: <b>${escapeHtml(res.sheet_title || "ISATS")}</b> (${tabsCount} sheet tabs).`;
        } else {
          this.testResultEl.className = "test-result err";
          this.testResultEl.textContent = "❌ Kết nối thất bại: " + (res.error || "Không rõ lỗi");
        }
      } catch (err) {
        this.testResultEl.className = "test-result err";
        this.testResultEl.textContent = "❌ Lỗi: " + err.message;
      } finally {
        this.testBtn.disabled = false;
      }
    }

    async save() {
      this.saveBtn.disabled = true;
      try {
        await ISATS.api.saveConfig({
          sheet_url: this.sheetUrlEl.value.trim(),
          data_source_mode: "google_sheets",
          looker_studio_url: this.lookerUrlEl.value.trim(),
        });
        this.app.toast("Đã lưu cấu hình nguồn dữ liệu", "success");
        this.close();
        await this.app.reloadAllAfterConfigChange();
      } catch (err) {
        this.app.toast("Lỗi lưu cấu hình: " + err.message, "error");
      } finally {
        this.saveBtn.disabled = false;
      }
    }
  }

  /* ==========================================================
     2. WORKLOAD RIGHT DRAWER (BÁO TẢI KETQUA)
     ========================================================== */
  class WorkloadDrawer {
    constructor(app) {
      this.app = app;
      this.el = document.getElementById("workload-drawer");
      this.totalEl = document.getElementById("wl-total-count");
      this.redEl = document.getElementById("wl-red-count");
      this.yellowEl = document.getElementById("wl-yellow-count");
      this.listEl = document.getElementById("wl-list");
      this.badgeEl = document.getElementById("workload-badge");
      this.fromDateEl = document.getElementById("wl-from-date");
      this.toDateEl = document.getElementById("wl-to-date");
      this.presetMonthBtn = document.getElementById("wl-preset-month");
      this.presetKyBcBtn = document.getElementById("wl-preset-kybc");
      this.clearDateBtn = document.getElementById("wl-date-clear");

      this.data = null;
      this.filter = "all";
      this.fromDate = "";
      this.toDate = "";

      this._bind();
    }

    _bind() {
      document.getElementById("btn-close-workload").addEventListener("click", () => this.close());
      document.getElementById("wl-btn-reanalyze").addEventListener("click", () => this.analyze(true));
      document.getElementById("wl-btn-highlight").addEventListener("click", () => this.applyMode("highlight"));
      document.getElementById("wl-btn-temp").addEventListener("click", () => this.applyMode("temp_table"));
      document.getElementById("wl-btn-violations").addEventListener("click", () => this.applyMode("violations"));
      document.getElementById("wl-btn-clear").addEventListener("click", () => this.applyMode("clear"));

      const onDateChange = () => {
        this.fromDate = (this.fromDateEl && this.fromDateEl.value) || "";
        this.toDate = (this.toDateEl && this.toDateEl.value) || "";
        this._renderList();
      };
      if (this.fromDateEl) this.fromDateEl.addEventListener("change", onDateChange);
      if (this.toDateEl) this.toDateEl.addEventListener("change", onDateChange);

      const fmtIso = (d) =>
        `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;

      if (this.presetMonthBtn) {
        this.presetMonthBtn.addEventListener("click", () => {
          const now = new Date();
          const start = new Date(now.getFullYear(), now.getMonth(), 1);
          const end = new Date(now.getFullYear(), now.getMonth() + 1, 0);
          this.fromDateEl.value = fmtIso(start);
          this.toDateEl.value = fmtIso(end);
          onDateChange();
        });
      }
      if (this.presetKyBcBtn) {
        this.presetKyBcBtn.addEventListener("click", () => {
          const now = new Date();
          const start = new Date(now.getFullYear(), now.getMonth() - 1, 21);
          const end = new Date(now.getFullYear(), now.getMonth(), 20);
          this.fromDateEl.value = fmtIso(start);
          this.toDateEl.value = fmtIso(end);
          onDateChange();
        });
      }
      if (this.clearDateBtn) {
        this.clearDateBtn.addEventListener("click", () => {
          if (this.fromDateEl) this.fromDateEl.value = "";
          if (this.toDateEl) this.toDateEl.value = "";
          onDateChange();
        });
      }

      this.el.querySelectorAll(".wl-chip").forEach((chip) => {
        chip.addEventListener("click", () => {
          this.filter = chip.dataset.wlFilter;
          this.el.querySelectorAll(".wl-chip").forEach((c) =>
            c.classList.toggle("active", c === chip)
          );
          this._renderList();
        });
      });
    }

    open() {
      document.getElementById("bc-sidebar").classList.add("hidden");
      this.el.classList.remove("hidden");
      if (!this.data) {
        this.analyze(false);
      }
    }

    close() {
      this.el.classList.add("hidden");
    }

    toggle() {
      if (this.el.classList.contains("hidden")) this.open();
      else this.close();
    }

    async analyze(showToast) {
      this.listEl.innerHTML = `<div class="wl-empty">Đang phân tích dữ liệu báo tải trên KetQua...</div>`;
      try {
        const res = await ISATS.api.analyzeWorkload();
        this.data = res;
        this._renderList();

        if (showToast) {
          const total = res.warning_count || 0;
          this.app.toast(
            `Phân tích xong: ${total} cảnh báo (${res.cross_province_count || 0} khác tỉnh, ${res.overload_count || 0} quá tải)`,
            total > 0 ? "warn" : "success"
          );
        }
      } catch (err) {
        this.listEl.innerHTML = `<div class="wl-empty">Lỗi phân tích: ${escapeHtml(err.message)}</div>`;
        this.app.toast("Lỗi phân tích báo tải: " + err.message, "error");
      }
    }

    async applyMode(mode) {
      try {
        this.app.setSyncStatus("Đang xử lý báo tải...", true);
        const res = await ISATS.api.applyWorkloadMode(mode);
        if (mode === "clear") {
          this.app.applyWorkloadHighlights({});
        } else if (mode === "highlight") {
          await this.analyze(false);
        }
        this.app.toast(res.message || "Đã thực hiện thành công", "success");
        if (mode === "temp_table" || mode === "violations") {
          await this.app.refreshSheetTabs();
        }
      } catch (err) {
        this.app.toast("Lỗi thao tác báo tải: " + err.message, "error");
      } finally {
        this.app.setSyncStatus("Sẵn sàng", false);
      }
    }

    _getViolationIsoDate(v) {
      if (v.date_key && /^\d{4}-\d{2}-\d{2}$/.test(v.date_key)) return v.date_key;
      return dmyToIso(v.date || v.ngay || "");
    }

    _isCrossViolation(v) {
      const t = String(v.type || v.level || v.violation_type || v.alert_type || "").toLowerCase();
      return (
        v.is_cross_province === true ||
        t.includes("cross") ||
        t.includes("province") ||
        t.includes("red") ||
        t.includes("tỉnh")
      );
    }

    _syncHighlightsForViolations(dateFiltered) {
      const allHighlights = (this.data && this.data.cell_highlights) || {};
      if (!this.fromDate && !this.toDate) {
        this.app.applyWorkloadHighlights(allHighlights);
        return;
      }
      const allowedKeys = new Set();
      for (let i = 0; i < dateFiltered.length; i++) {
        const v = dateFiltered[i];
        const rawItems = Array.isArray(v.items) ? v.items : Array.isArray(v.cells) ? v.cells : [];
        rawItems.forEach((c) => {
          const evenRow = Number(c.row);
          const empRow = Number(c.employee_row || c.row);
          const col = Number(c.col || c.column);
          if (empRow && col) allowedKeys.add(`${empRow}_${col}`);
          if (evenRow && col) {
            allowedKeys.add(`${evenRow}_${col}`);
            allowedKeys.add(`${evenRow}_9`);
          }
        });
      }
      const filteredHighlights = {};
      Object.keys(allHighlights).forEach((k) => {
        if (allowedKeys.has(k)) filteredHighlights[k] = allHighlights[k];
      });
      this.app.applyWorkloadHighlights(filteredHighlights);
    }

    _renderList() {
      const violations = (this.data && this.data.violations) || [];
      const dateFiltered = violations.filter((v) => {
        if (!this.fromDate && !this.toDate) return true;
        const iso = this._getViolationIsoDate(v);
        if (!iso) return false;
        if (this.fromDate && iso < this.fromDate) return false;
        if (this.toDate && iso > this.toDate) return false;
        return true;
      });

      // Update summary counts & highlights for active date range
      let redCount = 0;
      let yellowCount = 0;
      for (let i = 0; i < dateFiltered.length; i++) {
        const v = dateFiltered[i];
        const isCross = this._isCrossViolation(v);
        if (isCross) redCount++;
        if (v.is_overload === true || !isCross) yellowCount++;
      }
      const total = dateFiltered.length;
      this.totalEl.textContent = total;
      this.redEl.textContent = redCount;
      this.yellowEl.textContent = yellowCount;
      this.badgeEl.textContent = total;
      this.badgeEl.classList.toggle("hidden", total === 0);

      this._syncHighlightsForViolations(dateFiltered);

      const filtered = dateFiltered.filter((v) => {
        if (this.filter === "all") return true;
        const isCross = this._isCrossViolation(v);
        return this.filter === "cross_province" ? isCross : !isCross || v.is_overload === true;
      });

      if (filtered.length === 0) {
        this.listEl.innerHTML = `<div class="wl-empty">✅ Không có cảnh báo nào trong mục này.</div>`;
        return;
      }

      let html = "";
      for (let i = 0; i < filtered.length; i++) {
        const v = filtered[i];
        const t = String(v.type || v.level || v.violation_type || v.alert_type || "").toLowerCase();
        const isCross =
          v.is_cross_province === true ||
          t.includes("cross") ||
          t.includes("province") ||
          t.includes("red") ||
          t.includes("tỉnh");
        const isOverload = v.is_overload === true || !isCross;
        const badgeText =
          isCross && v.is_overload === true
            ? "Khác tỉnh & Quá tải"
            : isCross
              ? "Khác tỉnh"
              : "Quá tải";

        const nvName = v.nvkt || v.technician || v.name || v.employee || "NVKT";
        const dateStr = v.date || v.ngay || "";
        const countStr = v.count != null ? `${v.count} KN` : "";
        const provinces = Array.isArray(v.provinces)
          ? v.provinces.join(", ")
          : v.provinces || v.province || "";
        const detail =
          v.detail ||
          v.reason ||
          v.message ||
          [dateStr, countStr, provinces].filter(Boolean).join(" • ");

        // Extract clickable cell refs (support both `v.items` and `v.cells`)
        const cells = [];
        const rawItems = Array.isArray(v.items) ? v.items : Array.isArray(v.cells) ? v.cells : [];
        if (rawItems.length > 0) {
          rawItems.forEach((c) => {
            const targetRow = Number(c.employee_row || c.row);
            const targetCol = Number(c.col || c.column);
            if (targetRow && targetCol) {
              cells.push({
                row: targetRow,
                col: targetCol,
                label: c.a1 || c.address || `${ISATS.colIndexToLetter(targetCol)}${targetRow}`,
              });
            }
          });
        } else if (v.row && v.col) {
          cells.push({
            row: Number(v.row),
            col: Number(v.col),
            label: v.a1 || v.address || `${ISATS.colIndexToLetter(Number(v.col))}${v.row}`,
          });
        }

        const firstCell = cells[0] || null;
        const dataAttrs = firstCell
          ? `data-jump-row="${firstCell.row}" data-jump-col="${firstCell.col}"`
          : "";

        let badgesHtml = "";
        if (cells.length > 0) {
          badgesHtml = `<div class="wl-item-cells">`;
          cells.slice(0, 8).forEach((c) => {
            badgesHtml += `<span class="wl-cell-badge" data-jump-row="${c.row}" data-jump-col="${c.col}">${escapeHtml(c.label)}</span>`;
          });
          badgesHtml += `</div>`;
        }

        html +=
          `<div class="wl-item${isCross ? "" : " overload"}" ${dataAttrs}>` +
          `<div class="wl-item-top">` +
          `<span class="wl-item-nv">${escapeHtml(nvName)}</span>` +
          `<span class="wl-item-tag ${isCross ? "red" : "yellow"}">${badgeText}</span>` +
          `</div>` +
          `<div class="wl-item-detail">${escapeHtml(detail)}</div>` +
          badgesHtml +
          `</div>`;
      }
      this.listEl.innerHTML = html;

      this.listEl.querySelectorAll("[data-jump-row]").forEach((node) => {
        node.addEventListener("click", (e) => {
          e.stopPropagation();
          const row = parseInt(node.dataset.jumpRow, 10);
          const col = parseInt(node.dataset.jumpCol, 10);
          if (row && col) {
            this.app.jumpToKetQuaCell(row, col);
          }
        });
      });
    }
  }

  /* ==========================================================
     3. EXPORT NV TIẾP NHẬN MODAL
     ========================================================== */
  class NvExportModal {
    constructor(app) {
      this.app = app;
      this.backdrop = document.getElementById("nv-modal");
      this.fileNameEl = document.getElementById("nv-file-name");
      this.includeBlankEl = document.getElementById("nv-include-blank");
      this.groupsEl = document.getElementById("nv-groups");
      this.scalesEl = document.getElementById("nv-scales");
      this.regionsEl = document.getElementById("nv-regions");
      this.statusesEl = document.getElementById("nv-statuses");
      this.previewMetaEl = document.getElementById("nv-preview-meta");
      this.previewWrapEl = document.getElementById("nv-preview-wrap");
      this.previewBtn = document.getElementById("nv-btn-preview");
      this.downloadBtn = document.getElementById("nv-btn-download");

      this._bind();
    }

    _bind() {
      this.backdrop.querySelectorAll("[data-check-all]").forEach((btn) => {
        btn.addEventListener("click", () => {
          const box = document.getElementById(btn.dataset.checkAll);
          if (box) box.querySelectorAll('input[type="checkbox"]').forEach((c) => (c.checked = true));
        });
      });
      this.backdrop.querySelectorAll("[data-uncheck-all]").forEach((btn) => {
        btn.addEventListener("click", () => {
          const box = document.getElementById(btn.dataset.uncheckAll);
          if (box) box.querySelectorAll('input[type="checkbox"]').forEach((c) => (c.checked = false));
        });
      });

      this.previewBtn.addEventListener("click", () => this.preview());
      this.downloadBtn.addEventListener("click", () => this.download());
    }

    _renderCheckboxes(container, items, checkedList) {
      const checkedSet = new Set(checkedList || []);
      const checkAllByDefault = checkedList == null;
      if (!Array.isArray(items) || items.length === 0) {
        container.innerHTML = `<div class="popover-empty">Không có dữ liệu</div>`;
        return;
      }
      container.innerHTML = items
        .map((val) => {
          const isChecked = checkAllByDefault || checkedSet.has(val);
          return `<label class="checkbox-row"><input type="checkbox" value="${escapeHtml(val)}" ${isChecked ? "checked" : ""} /><span>${escapeHtml(val)}</span></label>`;
        })
        .join("");
    }

    _getChecked(container) {
      return Array.from(container.querySelectorAll('input[type="checkbox"]:checked')).map(
        (c) => c.value
      );
    }

    _getPayload() {
      return {
        groups: this._getChecked(this.groupsEl),
        include_blank_group: this.includeBlankEl.checked,
        scales: this._getChecked(this.scalesEl),
        regions: this._getChecked(this.regionsEl),
        statuses: this._getChecked(this.statusesEl),
        file_name: this.fileNameEl.value.trim() || "NV_Tiep_Nhan.xlsx",
      };
    }

    async open() {
      this.backdrop.classList.remove("hidden");
      this.previewWrapEl.innerHTML = "";
      this.previewMetaEl.innerHTML = `Đang tải danh sách bộ lọc...`;
      try {
        const opts = await ISATS.api.getNvExportOptions();
        this.fileNameEl.value = opts.default_file_name || "NV_Tiep_Nhan.xlsx";
        this._renderCheckboxes(this.groupsEl, opts.groups || [], null);
        this._renderCheckboxes(this.scalesEl, opts.scales || [], null);
        this._renderCheckboxes(this.regionsEl, opts.regions || [], null);
        const defStatuses =
          Array.isArray(opts.default_statuses) && opts.default_statuses.length > 0
            ? opts.default_statuses
            : ["Chưa thực hiện"];
        this._renderCheckboxes(this.statusesEl, opts.statuses || [], defStatuses);
        this.previewMetaEl.innerHTML = `Chọn điều kiện lọc và nhấn <b>Xem trước</b>.`;
      } catch (err) {
        this.previewMetaEl.textContent = "Lỗi tải bộ lọc: " + err.message;
        this.app.toast("Lỗi tải tùy chọn NV Tiếp Nhận: " + err.message, "error");
      }
    }

    close() {
      this.backdrop.classList.add("hidden");
    }

    async preview() {
      this.previewBtn.disabled = true;
      this.previewMetaEl.textContent = "Đang tạo bản xem trước...";
      try {
        const res = await ISATS.api.previewNvExport(this._getPayload());
        const headers = res.headers || [];
        const rows = (res.preview_rows || []).slice(0, 80);
        this.previewMetaEl.innerHTML = `Tìm thấy <b>${res.total_rows || 0}</b> dòng (hiển thị tối đa ${rows.length} dòng đầu tiên).`;

        if (rows.length === 0) {
          this.previewWrapEl.innerHTML = `<div class="popover-empty">Không có dòng nào thỏa điều kiện lọc.</div>`;
          return;
        }

        let html = `<table class="preview-table"><thead><tr>`;
        headers.forEach((h) => (html += `<th>${escapeHtml(h)}</th>`));
        html += `</tr></thead><tbody>`;
        rows.forEach((r) => {
          html += `<tr>`;
          for (let c = 0; c < headers.length; c++) {
            html += `<td>${escapeHtml(r[c] == null ? "" : r[c])}</td>`;
          }
          html += `</tr>`;
        });
        html += `</tbody></table>`;
        this.previewWrapEl.innerHTML = html;
      } catch (err) {
        this.previewMetaEl.textContent = "Lỗi xem trước: " + err.message;
        this.app.toast("Lỗi xem trước: " + err.message, "error");
      } finally {
        this.previewBtn.disabled = false;
      }
    }

    async download() {
      this.downloadBtn.disabled = true;
      try {
        const fname = await ISATS.api.downloadNvExport(this._getPayload());
        this.app.toast(`Đã tải xuống ${fname}`, "success");
      } catch (err) {
        this.app.toast("Lỗi xuất Excel NV Tiếp Nhận: " + err.message, "error");
      } finally {
        this.downloadBtn.disabled = false;
      }
    }
  }

  /* ==========================================================
     4. EXPORT BÁO CÁO BC RIGHT SIDEBAR
     ========================================================== */
  class BcSidebar {
    constructor(app) {
      this.app = app;
      this.el = document.getElementById("bc-sidebar");
      this.fromDateEl = document.getElementById("bc-from-date");
      this.toDateEl = document.getElementById("bc-to-date");
      this.fromPickerEl = document.getElementById("bc-from-picker");
      this.toPickerEl = document.getElementById("bc-to-picker");
      this.fileNameEl = document.getElementById("bc-file-name");
      this.previewBtn = document.getElementById("bc-btn-preview");
      this.downloadBtn = document.getElementById("bc-btn-download");
      this.metaEl = document.getElementById("bc-preview-meta");
      this.wrapEl = document.getElementById("bc-preview-wrap");

      this._bind();
    }

    _bind() {
      document.getElementById("btn-close-bc").addEventListener("click", () => this.close());

      this.fromPickerEl.addEventListener("change", () => {
        const dmy = isoToDmy(this.fromPickerEl.value);
        if (dmy) {
          this.fromDateEl.value = dmy;
          this._autoUpdateFilename();
        }
      });
      this.toPickerEl.addEventListener("change", () => {
        const dmy = isoToDmy(this.toPickerEl.value);
        if (dmy) {
          this.toDateEl.value = dmy;
          this._autoUpdateFilename();
        }
      });

      this.fromDateEl.addEventListener("change", () => {
        const iso = dmyToIso(this.fromDateEl.value);
        if (iso) this.fromPickerEl.value = iso;
        this._autoUpdateFilename();
      });
      this.toDateEl.addEventListener("change", () => {
        const iso = dmyToIso(this.toDateEl.value);
        if (iso) this.toPickerEl.value = iso;
        this._autoUpdateFilename();
      });

      this.previewBtn.addEventListener("click", () => this.preview());
      this.downloadBtn.addEventListener("click", () => this.download());
    }

    _autoUpdateFilename() {
      const f = this.fromDateEl.value.trim().replace(/\//g, "-");
      const t = this.toDateEl.value.trim().replace(/\//g, "-");
      if (f && t) {
        this.fileNameEl.value = `BaoCao_BC_${f}_den_${t}.xlsx`;
      }
    }

    async open() {
      document.getElementById("workload-drawer").classList.add("hidden");
      this.el.classList.remove("hidden");
      try {
        const def = await ISATS.api.getBcDefaults();
        if (def.from_date) {
          this.fromDateEl.value = def.from_date;
          const iso = dmyToIso(def.from_date);
          if (iso) this.fromPickerEl.value = iso;
        }
        if (def.to_date) {
          this.toDateEl.value = def.to_date;
          const iso = dmyToIso(def.to_date);
          if (iso) this.toPickerEl.value = iso;
        }
        if (def.default_file_name) {
          this.fileNameEl.value = def.default_file_name;
        } else {
          this._autoUpdateFilename();
        }
      } catch (err) {
        this.app.toast("Không thể tải mặc định Báo cáo BC: " + err.message, "warn");
      }
    }

    close() {
      this.el.classList.add("hidden");
    }

    async preview() {
      this.previewBtn.disabled = true;
      this.metaEl.textContent = "Đang tổng hợp báo cáo BC...";
      try {
        const res = await ISATS.api.previewBcExport({
          from_date: this.fromDateEl.value.trim(),
          to_date: this.toDateEl.value.trim(),
        });

        const headers = res.headers || [];
        const rows = (res.preview_rows || []).slice(0, 60);
        const title = res.title || "BÁO CÁO KẾT QUẢ KHẢO NGHIỆM";
        const org = res.org_name ? ` — ${res.org_name}` : "";
        this.metaEl.innerHTML =
          `<b>${escapeHtml(title)}</b>${escapeHtml(org)}<br/>Tổng số: <b>${res.total_rows || 0}</b> dòng (hiển thị tối đa ${rows.length} dòng).`;

        if (rows.length === 0) {
          this.wrapEl.innerHTML = `<div class="popover-empty">Không có dữ liệu trong khoảng ngày này.</div>`;
          return;
        }

        // Build rowspan lookup for Column G (0-based index 6) from merge_spans
        const mergeStart = new Map(); // rowIdx -> span
        const mergeSkip = new Set(); // rowIdx to omit td
        const spans = Array.isArray(res.merge_spans) ? res.merge_spans : [];
        spans.forEach((sp) => {
          let start = -1;
          let count = 1;
          if (Array.isArray(sp) && sp.length >= 2) {
            start = Number(sp[0]);
            count = Number(sp[1]);
          } else if (sp && typeof sp === "object") {
            start = Number(sp.start_row != null ? sp.start_row : sp.row);
            if (sp.rowspan != null) count = Number(sp.rowspan);
            else if (sp.span != null) count = Number(sp.span);
            else if (sp.end_row != null) count = Number(sp.end_row) - start + 1;
          }
          if (start >= 0 && count > 1 && start < rows.length) {
            const clamped = Math.min(count, rows.length - start);
            mergeStart.set(start, clamped);
            for (let k = 1; k < clamped; k++) {
              mergeSkip.add(start + k);
            }
          }
        });

        let html = `<table class="preview-table"><thead><tr>`;
        headers.forEach((h) => (html += `<th>${escapeHtml(h)}</th>`));
        html += `</tr></thead><tbody>`;

        for (let r = 0; r < rows.length; r++) {
          html += `<tr>`;
          const rowVals = rows[r] || [];
          for (let c = 0; c < headers.length; c++) {
            if (c === 6 && mergeSkip.has(r)) continue;
            const val = rowVals[c] == null ? "" : rowVals[c];
            if (c === 6 && mergeStart.has(r)) {
              const span = mergeStart.get(r);
              html += `<td rowspan="${span}" class="merged-cell">${escapeHtml(val)}</td>`;
            } else {
              html += `<td>${escapeHtml(val)}</td>`;
            }
          }
          html += `</tr>`;
        }
        html += `</tbody></table>`;
        this.wrapEl.innerHTML = html;
      } catch (err) {
        this.metaEl.textContent = "Lỗi xem trước BC: " + err.message;
        this.app.toast("Lỗi xem trước Báo cáo BC: " + err.message, "error");
      } finally {
        this.previewBtn.disabled = false;
      }
    }

    async download() {
      this.downloadBtn.disabled = true;
      try {
        const fname = await ISATS.api.downloadBcExport({
          from_date: this.fromDateEl.value.trim(),
          to_date: this.toDateEl.value.trim(),
          file_name: this.fileNameEl.value.trim() || "BaoCao_BC.xlsx",
        });
        this.app.toast(`Đã tải xuống ${fname}`, "success");
      } catch (err) {
        this.app.toast("Lỗi tải Báo cáo BC: " + err.message, "error");
      } finally {
        this.downloadBtn.disabled = false;
      }
    }
  }

  ISATS.SettingsModal = SettingsModal;
  ISATS.WorkloadDrawer = WorkloadDrawer;
  ISATS.NvExportModal = NvExportModal;
  ISATS.BcSidebar = BcSidebar;
})(window);
