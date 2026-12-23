/* ============================================================
   app.js — Main Controller wiring menus, tabs, formula bar,
            keyboard shortcuts, live sync, and notifications
   ============================================================ */
(function (global) {
  "use strict";

  const ISATS = (global.ISATS = global.ISATS || {});

  class AppController {
    constructor() {
      this.config = null;
      this.tabs = [];
      this.activeSheet = "";
      this.activeSheetMeta = null;
      this.workloadHighlights = {};

      // DOM refs
      this.statusDot = document.getElementById("status-dot");
      this.statusLabel = document.getElementById("status-label");
      this.tabsEl = document.getElementById("sheet-tabs");
      this.syncIndicator = document.getElementById("sync-indicator");
      this.gridLoading = document.getElementById("grid-loading");
      this.gridLoadingText = document.getElementById("grid-loading-text");
      this.gridEmpty = document.getElementById("grid-empty");
      this.sheetStats = document.getElementById("sheet-stats");

      this.cellAddressEl = document.getElementById("cell-address");
      this.formulaInputEl = document.getElementById("formula-input");
      this.formulaHintEl = document.getElementById("formula-hint");

      this.addRowBtn = document.getElementById("btn-add-row");
      this.addRowLabel = document.getElementById("btn-add-row-label");
      this.deleteRowBtn = document.getElementById("btn-delete-row");
      this.refreshBtn = document.getElementById("btn-refresh");
      this.copyAllBtn = document.getElementById("btn-copy-all");
      this.freezeColsSelect = document.getElementById("freeze-cols-select");
      this.clearColFiltersBtn = document.getElementById("btn-clear-col-filters");
      this.activeFilterCountEl = document.getElementById("active-filter-count");
      this.searchInput = document.getElementById("sheet-search");
      this.searchCount = document.getElementById("search-count");
      this.searchClear = document.getElementById("search-clear");

      this.toastContainer = document.getElementById("toast-container");

      // Grid
      this.grid = new ISATS.SpreadsheetGrid(document.getElementById("grid-scroll"), {
        onSelectCell: (info) => this._onSelectCell(info),
        onCommitCell: (row, col, val) => this._onCommitCell(row, col, val),
        onBatchCommitCells: (edits) => this._onBatchCommitCells(edits),
        onFilterChange: (summary) => this._onFilterChange(summary),
        onToast: (msg, type) => this.toast(msg, type),
      });

      // Modals & Drawers
      this.settingsModal = new ISATS.SettingsModal(this);
      this.workloadDrawer = new ISATS.WorkloadDrawer(this);
      this.nvModal = new ISATS.NvExportModal(this);
      this.bcSidebar = new ISATS.BcSidebar(this);

      this._bindUI();
    }

    _bindUI() {
      // Dropdown Menus
      const menuItems = document.querySelectorAll(".menu-item[data-menu]");
      menuItems.forEach((item) => {
        const trigger = item.querySelector(".menu-trigger");
        trigger.addEventListener("click", (e) => {
          e.stopPropagation();
          const wasOpen = item.classList.contains("open");
          this._closeAllMenus();
          if (!wasOpen) item.classList.add("open");
        });
      });

      document.addEventListener("click", () => this._closeAllMenus());

      document.querySelectorAll(".menu-action").forEach((btn) => {
        btn.addEventListener("click", (e) => {
          e.stopPropagation();
          this._closeAllMenus();
          this._handleMenuAction(btn.dataset.action);
        });
      });

      // Settings triggers
      document.getElementById("btn-open-settings-menu").addEventListener("click", () => {
        this._closeAllMenus();
        this.settingsModal.open();
      });
      document.getElementById("connection-pill").addEventListener("click", () => {
        this.settingsModal.open();
      });

      // Generic modal close buttons & backdrop click
      document.querySelectorAll("[data-close-modal]").forEach((btn) => {
        btn.addEventListener("click", () => {
          const id = btn.dataset.closeModal;
          const el = document.getElementById(id);
          if (el) el.classList.add("hidden");
        });
      });
      document.querySelectorAll(".modal-backdrop").forEach((bd) => {
        bd.addEventListener("mousedown", (e) => {
          if (e.target === bd) bd.classList.add("hidden");
        });
      });

      // Global Escape closes modals
      document.addEventListener("keydown", (e) => {
        if (e.key === "Escape") {
          this._closeAllMenus();
          document.querySelectorAll(".modal-backdrop:not(.hidden)").forEach((m) =>
            m.classList.add("hidden")
          );
        }
      });

      // Toolbar actions
      this.addRowBtn.addEventListener("click", () => this._addRow());
      this.deleteRowBtn.addEventListener("click", () => this._deleteSelectedRow());
      this.refreshBtn.addEventListener("click", () => {
        if (this.activeSheet) this.loadSheet(this.activeSheet, true);
      });
      if (this.copyAllBtn) {
        this.copyAllBtn.addEventListener("click", () => {
          this.grid.copyAllData(true);
        });
      }
      if (this.freezeColsSelect) {
        this.freezeColsSelect.addEventListener("change", () => {
          const n = parseInt(this.freezeColsSelect.value, 10) || 0;
          const actual = this.grid.setFrozenColCount(n);
          this.toast(
            actual > 0
              ? `Đã cố định ${actual} cột đầu bên trái khi cuộn ngang`
              : "Đã tắt cố định cột bên trái",
            "info"
          );
        });
      }
      if (this.clearColFiltersBtn) {
        this.clearColFiltersBtn.addEventListener("click", () => {
          this.grid.clearAllColumnFilters();
          this.toast("Đã xóa toàn bộ bộ lọc cột", "info");
        });
      }
      document.getElementById("btn-workload-toggle").addEventListener("click", () => {
        this.workloadDrawer.toggle();
      });

      // Live search
      let searchTimer = null;
      this.searchInput.addEventListener("input", () => {
        clearTimeout(searchTimer);
        searchTimer = setTimeout(() => this._applySearch(), 120);
      });
      this.searchClear.addEventListener("click", () => {
        this.searchInput.value = "";
        this._applySearch();
        this.searchInput.focus();
      });

      // Formula bar commit on Enter
      this.formulaInputEl.addEventListener("keydown", (e) => {
        if (e.key === "Enter") {
          e.preventDefault();
          this.grid.commitExternalValue(this.formulaInputEl.value);
          this.grid.scrollEl.focus({ preventScroll: true });
        } else if (e.key === "Escape") {
          const info = this.grid.getSelectedCellInfo();
          this.formulaInputEl.value = info ? info.value : "";
          this.grid.scrollEl.focus({ preventScroll: true });
        }
      });
    }

    _closeAllMenus() {
      document.querySelectorAll(".menu-item.open").forEach((m) => m.classList.remove("open"));
    }

    async _handleMenuAction(action) {
      switch (action) {
        case "sync-kq-pc":
          await this._runSyncKqPc();
          break;
        case "fill-ky-bc":
          await this._runFillKyBc();
          break;
        case "open-looker":
          this._openLookerStudio();
          break;
        case "workload-analyze":
          this.workloadDrawer.open();
          await this.workloadDrawer.analyze(true);
          break;
        case "workload-temp-table":
          await this.workloadDrawer.applyMode("temp_table");
          break;
        case "workload-violations":
          await this.workloadDrawer.applyMode("violations");
          break;
        case "workload-clear":
          await this.workloadDrawer.applyMode("clear");
          break;
        case "open-bc-sidebar":
          await this.bcSidebar.open();
          break;
        case "open-nv-modal":
          await this.nvModal.open();
          break;
      }
    }

    async init() {
      await this.loadConfig();
      await this.refreshSheetTabs();
      if (this.tabs.length > 0) {
        const preferred =
          this.tabs.find((t) => t.name === "KetQua") ||
          this.tabs.find((t) => t.name === "PhanCong") ||
          this.tabs[0];
        await this.loadSheet(preferred.name, false);
      } else {
        this.gridEmpty.classList.remove("hidden");
      }
    }

    async reloadAllAfterConfigChange() {
      await this.loadConfig();
      await this.refreshSheetTabs();
      if (this.tabs.length > 0) {
        const target =
          this.tabs.find((t) => t.name === this.activeSheet) ||
          this.tabs.find((t) => t.name === "KetQua") ||
          this.tabs[0];
        await this.loadSheet(target.name, true);
      }
    }

    async loadConfig() {
      try {
        const cfg = await ISATS.api.getConfig();
        this.config = cfg;
        if (cfg.connected) {
          this.statusDot.className = "status-dot online";
          const suffix = cfg.sheet_title ? ` • ${cfg.sheet_title}` : "";
          this.statusLabel.textContent = "🟢 Google Sheet" + suffix;
        } else {
          this.statusDot.className = "status-dot error";
          this.statusLabel.textContent = "🔴 Chưa kết nối Google Sheet";
        }
      } catch (err) {
        this.statusDot.className = "status-dot error";
        this.statusLabel.textContent = "🔴 Mất kết nối máy chủ";
      }
    }

    async refreshSheetTabs() {
      try {
        const res = await ISATS.api.listSheets();
        this.tabs = Array.isArray(res.tabs) ? res.tabs : [];
        this._renderTabs();
        this.statusDot.className = "status-dot online";
        const suffix = this.config && this.config.sheet_title ? ` • ${this.config.sheet_title}` : "";
        this.statusLabel.textContent = "🟢 Google Sheet" + suffix;
      } catch (err) {
        this.tabs = [];
        this._renderTabs();
        this.statusDot.className = "status-dot error";
        this.statusLabel.textContent = "🔴 Lỗi kết nối Google Sheet";
        this.gridEmpty.innerHTML =
          `<div style="max-width:540px;text-align:center;line-height:1.6;">` +
          `<div style="font-size:16px;font-weight:700;color:#b91c1c;margin-bottom:8px;">⚠️ Không thể tải dữ liệu từ Google Sheet trực tuyến</div>` +
          `<div style="font-size:13px;color:#475569;margin-bottom:14px;">${ISATS.escapeHtml(err.message)}</div>` +
          `<button type="button" class="btn btn-primary" id="btn-empty-open-cfg">⚙️ Mở Cấu hình Google Sheet</button>` +
          `</div>`;
        this.gridEmpty.classList.remove("hidden");
        const cfgBtn = document.getElementById("btn-empty-open-cfg");
        if (cfgBtn) cfgBtn.addEventListener("click", () => this.settingsModal.open());
        this.toast("Không thể tải Google Sheet: " + err.message, "error");
      }
    }

    _renderTabs() {
      let html = "";
      for (let i = 0; i < this.tabs.length; i++) {
        const t = this.tabs[i];
        const active = t.name === this.activeSheet ? " active" : "";
        html +=
          `<button type="button" class="sheet-tab${active}" data-sheet="${ISATS.escapeHtml(t.name)}">` +
          `<span>${ISATS.escapeHtml(t.name)}</span>` +
          `<span class="tab-count">(${t.row_count || 0})</span>` +
          `</button>`;
      }
      this.tabsEl.innerHTML = html;

      this.tabsEl.querySelectorAll(".sheet-tab").forEach((btn) => {
        btn.addEventListener("click", () => {
          const name = btn.dataset.sheet;
          if (name && name !== this.activeSheet) {
            this.loadSheet(name, false);
          }
        });
      });
    }

    async loadSheet(sheetName, refresh) {
      this.activeSheet = sheetName;
      this._renderTabs();
      this.gridEmpty.classList.add("hidden");
      this._setLoading(true, `Đang tải sheet "${sheetName}"...`);
      this.setSyncStatus("Đang tải...", true);

      try {
        const [sheetData, ddData] = await Promise.all([
          ISATS.api.getSheet(sheetName, !!refresh),
          ISATS.api.getDropdowns(sheetName).catch(() => ({})),
        ]);

        this.activeSheetMeta = sheetData.meta || {};
        this.searchInput.value = "";
        this.searchCount.textContent = "";
        this.searchClear.classList.add("hidden");

        this.grid.searchQuery = "";
        this.grid.setData(sheetData, ddData);
        if (sheetName === "KetQua" && Object.keys(this.workloadHighlights).length > 0) {
          this.grid.setHighlights(this.workloadHighlights);
        }

        // Update toolbar labels & freeze dropdown
        const paired = !!this.activeSheetMeta.paired_mode;
        this.addRowLabel.textContent = paired ? "Thêm cặp dòng" : "Thêm dòng";
        this.sheetStats.textContent = `${this.activeSheetMeta.total_rows || 0} dòng × ${this.activeSheetMeta.total_cols || 0} cột`;
        if (this.freezeColsSelect) {
          this.freezeColsSelect.value = String(this.grid.frozenColCount || 0);
        }

        if ((sheetData.rows || []).length === 0) {
          this.gridEmpty.classList.remove("hidden");
        }
      } catch (err) {
        this.toast(`Lỗi tải sheet "${sheetName}": ${err.message}`, "error");
      } finally {
        this._setLoading(false);
        this.setSyncStatus("Sẵn sàng", false);
      }
    }

    _applySearch() {
      const q = this.searchInput.value.trim();
      this.searchClear.classList.toggle("hidden", !q);
      this.grid.applyFilter(q);
    }

    _onFilterChange(summary) {
      if (!summary) return;
      const totalCols = this.grid.headers.length;
      const hasAnyFilter =
        (summary.activeColFilters || 0) > 0 || !!this.grid.searchQuery;
      if (this.clearColFiltersBtn && this.activeFilterCountEl) {
        const count = (summary.activeColFilters || 0) + (summary.sortState ? 1 : 0);
        this.activeFilterCountEl.textContent = String(count);
        this.clearColFiltersBtn.classList.toggle("hidden", count === 0);
      }
      this.searchCount.textContent = hasAnyFilter
        ? `${summary.filtered}/${summary.total}`
        : "";
      this.sheetStats.textContent = hasAnyFilter
        ? `${summary.filtered}/${summary.total} dòng × ${totalCols} cột`
        : `${summary.total} dòng × ${totalCols} cột`;
    }

    _onSelectCell(info) {
      if (!info) {
        this.cellAddressEl.textContent = "—";
        this.formulaInputEl.value = "";
        this.formulaHintEl.textContent = "";
        return;
      }
      this.cellAddressEl.textContent = info.address;
      this.formulaInputEl.value = info.value;
      const modeTag = info.hasDropdown
        ? info.isMulti
          ? " • Chọn nhiều"
          : " • Danh sách"
        : "";
      this.formulaHintEl.textContent = `${info.header}${modeTag}`;
    }

    async _onCommitCell(row, col, value) {
      const sheetName = this.activeSheet;
      this.setSyncStatus("Đang lưu...", true);
      try {
        const res = await ISATS.api.updateCell(sheetName, row, col, value);
        this.grid.applyBackendUpdates(res.updated_cells, res.dropdown_updates);
        if (res.message) {
          this.toast(res.message, "success");
        }
        this.setSyncStatus("Đã lưu", false);
      } catch (err) {
        this.toast("Lỗi lưu ô: " + err.message, "error");
        this.setSyncStatus("Lỗi lưu", false);
      }
    }

    async _onBatchCommitCells(edits) {
      const sheetName = this.activeSheet;
      this.setSyncStatus(`Đang dán ${edits.length} ô...`, true);
      try {
        const res = await ISATS.api.batchUpdateCells(sheetName, edits);
        this.grid.applyBackendUpdates(res.updated_cells, res.dropdown_updates);
        this.toast(res.message || `Đã dán ${edits.length} ô thành công`, "success");
        this.setSyncStatus("Đã lưu", false);
      } catch (err) {
        this.toast("Lỗi dán nhiều ô: " + err.message, "error");
        this.setSyncStatus("Lỗi lưu", false);
      }
    }

    async _addRow() {
      if (!this.activeSheet) return;
      const paired = !!(this.activeSheetMeta && this.activeSheetMeta.paired_mode);
      const count = paired ? 2 : 1;
      this.addRowBtn.disabled = true;
      this.setSyncStatus("Đang thêm dòng...", true);
      try {
        const res = await ISATS.api.addRows(this.activeSheet, count);
        this.grid.appendRows(res.added_rows || []);
        this.gridEmpty.classList.add("hidden");
        this.sheetStats.textContent = `${this.grid.allRows.length} dòng × ${this.grid.headers.length} cột`;
        this.toast(
          paired ? "Đã thêm 1 cặp dòng mới vào KetQua" : "Đã thêm 1 dòng mới",
          "success"
        );
      } catch (err) {
        this.toast("Lỗi thêm dòng: " + err.message, "error");
      } finally {
        this.addRowBtn.disabled = false;
        this.setSyncStatus("Sẵn sàng", false);
      }
    }

    async _deleteSelectedRow() {
      const info = this.grid.getSelectedCellInfo();
      if (!info) {
        this.toast("Vui lòng chọn một dòng để xóa", "warn");
        return;
      }
      const paired = !!(this.activeSheetMeta && this.activeSheetMeta.paired_mode);
      const msg = paired
        ? `Xóa cặp dòng chứa dòng ${info.rowIndex} trên sheet "${this.activeSheet}"?`
        : `Xóa dòng ${info.rowIndex} trên sheet "${this.activeSheet}"?`;
      if (!window.confirm(msg)) return;

      this.deleteRowBtn.disabled = true;
      this.setSyncStatus("Đang xóa dòng...", true);
      try {
        await ISATS.api.deleteRow(this.activeSheet, info.rowIndex, paired);
        this.toast(`Đã xóa dòng ${info.rowIndex}`, "success");
        await this.loadSheet(this.activeSheet, true);
      } catch (err) {
        this.toast("Lỗi xóa dòng: " + err.message, "error");
      } finally {
        this.deleteRowBtn.disabled = false;
        this.setSyncStatus("Sẵn sàng", false);
      }
    }

    async _runSyncKqPc() {
      this.setSyncStatus("Đang đồng bộ KetQua → PhanCong...", true);
      try {
        const res = await ISATS.api.syncKqPc();
        const msg =
          res.summary ||
          `Đã đồng bộ KetQua → PhanCong: khớp ${res.matched_count || 0} dòng (${res.timestamp || ""})`;
        this.toast(msg, "success");
        if (this.activeSheet === "PhanCong" || this.activeSheet === "KetQua") {
          await this.loadSheet(this.activeSheet, true);
        }
      } catch (err) {
        this.toast("Lỗi đồng bộ KetQua → PhanCong: " + err.message, "error");
      } finally {
        this.setSyncStatus("Sẵn sàng", false);
      }
    }

    async _runFillKyBc() {
      this.setSyncStatus("Đang điền Kỳ Báo Cáo...", true);
      try {
        const res = await ISATS.api.fillKyBc();
        this.toast(`Đã điền Kỳ Báo Cáo cho ${res.updated_count || 0} dòng trên KetQua!BX`, "success");
        if (this.activeSheet === "KetQua") {
          await this.loadSheet("KetQua", true);
        }
      } catch (err) {
        this.toast("Lỗi điền Kỳ Báo Cáo: " + err.message, "error");
      } finally {
        this.setSyncStatus("Sẵn sàng", false);
      }
    }

    _openLookerStudio() {
      const url = this.config && this.config.looker_studio_url;
      if (url) {
        window.open(url, "_blank", "noopener,noreferrer");
      } else {
        this.toast("Chưa cấu hình link Looker Studio. Mở Cấu hình Sheet để thêm.", "warn");
        this.settingsModal.open();
      }
    }

    applyWorkloadHighlights(highlightsObj) {
      this.workloadHighlights = highlightsObj || {};
      if (this.activeSheet === "KetQua") {
        this.grid.setHighlights(this.workloadHighlights);
      }
    }

    async jumpToKetQuaCell(rowIndex, col1Based) {
      if (this.activeSheet !== "KetQua") {
        await this.loadSheet("KetQua", false);
      }
      const ok = this.grid.scrollToRealCell(rowIndex, col1Based);
      if (!ok) {
        this.toast(`Không tìm thấy ô dòng ${rowIndex} trên KetQua`, "warn");
      }
    }

    _setLoading(show, text) {
      if (text) this.gridLoadingText.textContent = text;
      this.gridLoading.classList.toggle("hidden", !show);
    }

    setSyncStatus(text, busy) {
      this.syncIndicator.textContent = text;
      this.syncIndicator.classList.toggle("busy", !!busy);
    }

    toast(message, type) {
      const el = document.createElement("div");
      el.className = "toast " + (type || "info");
      el.textContent = message;
      this.toastContainer.appendChild(el);
      setTimeout(() => {
        el.style.opacity = "0";
        el.style.transition = "opacity 0.25s";
        setTimeout(() => el.remove(), 260);
      }, 3800);
    }
  }

  document.addEventListener("DOMContentLoaded", () => {
    const app = new AppController();
    ISATS.app = app;
    app.init();
  });
})(window);
