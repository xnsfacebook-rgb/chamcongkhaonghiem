/* ============================================================
   grid.js — High-Performance 2D Virtualized Spreadsheet Grid
   ============================================================ */
(function (global) {
  "use strict";

  const ISATS = (global.ISATS = global.ISATS || {});

  const HEADER_H = 46;
  const ROW_H = 28;
  const ROW_NUM_W = 54;
  const OVERSCAN_ROWS = 10;
  const OVERSCAN_COLS = 4;

  const DEFAULT_STATUS_COLORS = {
    "Chưa thực hiện": "#E0E0E0",
    "Đang điều tra": "#FFF59D",
    "Đang xử lý số liệu": "#FFCC80",
    "Dừng": "#EF9A9A",
    "Hoàn thành": "#C8E6C9",
  };

  function colIndexToLetter(col1Based) {
    let n = col1Based;
    let s = "";
    while (n > 0) {
      const rem = (n - 1) % 26;
      s = String.fromCharCode(65 + rem) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  function escapeHtml(str) {
    return String(str == null ? "" : str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function normalizeText(str) {
    return String(str == null ? "" : str)
      .toLowerCase()
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "");
  }

  class SpreadsheetGrid {
    constructor(scrollEl, callbacks) {
      this.scrollEl = scrollEl;
      this.cb = callbacks || {};

      this.sheetName = "";
      this.headerRow = 1;
      this.headers = [];
      this.colLetters = [];
      this.allRows = [];
      this.filteredRows = [];
      this.rowMap = new Map();
      this.meta = { total_rows: 0, total_cols: 0, paired_mode: false };

      this.dropdowns = {
        columns: {},
        row_specific: {},
        status_colors: Object.assign({}, DEFAULT_STATUS_COLORS),
        multi_select_cols: [],
        odd_only_cols: [],
        even_only_cols: [],
      };
      this.highlights = {};
      this.flashedCells = new Map();

      this.colWidths = [];
      this.colLefts = [];
      this.totalColsWidth = 0;
      this.frozenColCount = 0;
      this.frozenWidth = 0;

      this.searchQuery = "";
      this.columnFilters = new Map(); // colIdx -> Set<string>
      this.sortState = null; // { colIdx, dir: 'asc' | 'desc' }
      this.allSelected = false;

      this.selectedFilteredIdx = -1;
      this.selectedColIdx = -1; // 0-based
      this.selEndRow = -1;
      this.selEndCol = -1;
      this._dragMode = null; // null | 'cell' | 'row' | 'col'

      this.editing = null; // { filteredIdx, colIdx, rowIndex, col1Based, inputEl, origVal }
      this.popoverState = null;
      this.colFilterState = null;

      this._rafPending = false;
      this._resizing = null;

      this._buildShell();
      this._bindEvents();
      this._bindPopoverEvents();
      this._bindColFilterEvents();
    }

    _buildShell() {
      this.scrollEl.innerHTML = "";
      this.sizerEl = document.createElement("div");
      this.sizerEl.className = "grid-sizer";

      this.headerBarEl = document.createElement("div");
      this.headerBarEl.className = "grid-header-bar";
      this.headerBarEl.style.height = HEADER_H + "px";

      this.headerStickyLeftEl = document.createElement("div");
      this.headerStickyLeftEl.className = "grid-header-sticky-left";
      this.headerStickyLeftEl.style.width = ROW_NUM_W + "px";

      this.cornerEl = document.createElement("div");
      this.cornerEl.className = "grid-corner";
      this.cornerEl.style.width = ROW_NUM_W + "px";
      this.cornerEl.style.height = HEADER_H + "px";
      this.cornerEl.textContent = "#";
      this.cornerEl.title = "Nhấn để chọn toàn bộ bảng (Ctrl+A rồi Ctrl+C để copy tất cả)";

      this.headerFrozenCellsEl = document.createElement("div");
      this.headerFrozenCellsEl.style.position = "absolute";
      this.headerFrozenCellsEl.style.top = "0";
      this.headerFrozenCellsEl.style.left = ROW_NUM_W + "px";
      this.headerFrozenCellsEl.style.height = HEADER_H + "px";

      this.headerStickyLeftEl.appendChild(this.cornerEl);
      this.headerStickyLeftEl.appendChild(this.headerFrozenCellsEl);

      this.headerCellsEl = document.createElement("div");
      this.headerCellsEl.style.position = "absolute";
      this.headerCellsEl.style.top = "0";
      this.headerCellsEl.style.left = ROW_NUM_W + "px";
      this.headerCellsEl.style.height = HEADER_H + "px";

      this.headerBarEl.appendChild(this.headerStickyLeftEl);
      this.headerBarEl.appendChild(this.headerCellsEl);

      this.bodyLayerEl = document.createElement("div");
      this.bodyLayerEl.className = "grid-body-layer";
      this.bodyLayerEl.style.top = HEADER_H + "px";

      this.sizerEl.appendChild(this.headerBarEl);
      this.sizerEl.appendChild(this.bodyLayerEl);
      this.scrollEl.appendChild(this.sizerEl);
    }

    _bindEvents() {
      this.scrollEl.addEventListener("scroll", () => this._scheduleRender(), { passive: true });
      window.addEventListener("resize", () => this._scheduleRender());

      // Mouse down on grid cells / resizers / filter buttons / corner
      this.scrollEl.addEventListener("mousedown", (e) => {
        const filterBtn = e.target.closest(".col-filter-btn");
        if (filterBtn) {
          e.preventDefault();
          e.stopPropagation();
          const colIdx = parseInt(filterBtn.dataset.col, 10);
          this.openColFilterPopover(colIdx, filterBtn);
          return;
        }

        const corner = e.target.closest(".grid-corner");
        if (corner) {
          e.preventDefault();
          this.closePopover();
          this.closeColFilterPopover();
          if (this.editing) this.commitInlineEdit();
          this.toggleSelectAllGrid();
          this.scrollEl.focus({ preventScroll: true });
          return;
        }

        const resizer = e.target.closest(".col-resizer");
        if (resizer) {
          e.preventDefault();
          e.stopPropagation();
          const colIdx = parseInt(resizer.dataset.col, 10);
          this._startResize(colIdx, e.clientX, resizer);
          return;
        }

        const caret = e.target.closest(".cell-caret");
        if (caret) {
          e.preventDefault();
          e.stopPropagation();
          this.setAllSelected(false);
          const cellEl = caret.closest(".grid-cell");
          if (cellEl) {
            const fIdx = parseInt(cellEl.dataset.fidx, 10);
            const cIdx = parseInt(cellEl.dataset.col, 10);
            this.selectCell(fIdx, cIdx, { scrollIntoView: false });
            this.openCellPopover(fIdx, cIdx, cellEl);
          }
          return;
        }

        const cellEl = e.target.closest(".grid-cell");
        if (cellEl) {
          this.closePopover();
          this.closeColFilterPopover();
          this.setAllSelected(false);
          if (this.editing) this.commitInlineEdit();
          const fIdx = parseInt(cellEl.dataset.fidx, 10);
          const cIdx = parseInt(cellEl.dataset.col, 10);
          if (e.shiftKey && this.selectedFilteredIdx >= 0 && this.selectedColIdx >= 0) {
            e.preventDefault();
            this.extendSelection(fIdx, cIdx, { scrollIntoView: false });
          } else {
            this.selectCell(fIdx, cIdx, { scrollIntoView: false });
          }
          this._dragMode = "cell";
          this.scrollEl.focus({ preventScroll: true });
          return;
        }

        const rowNumEl = e.target.closest(".grid-row-num");
        if (rowNumEl) {
          e.preventDefault();
          this.closePopover();
          this.closeColFilterPopover();
          this.setAllSelected(false);
          if (this.editing) this.commitInlineEdit();
          const fIdx = parseInt(rowNumEl.dataset.fidx, 10);
          const lastCol = Math.max(0, this.headers.length - 1);
          if (e.shiftKey && this.selectedFilteredIdx >= 0) {
            this.selectedColIdx = 0;
            this.extendSelection(fIdx, lastCol, { scrollIntoView: false });
          } else {
            this.selectRange(fIdx, 0, fIdx, lastCol, { scrollIntoView: false });
          }
          this._dragMode = "row";
          this.scrollEl.focus({ preventScroll: true });
          return;
        }

        const colHdrEl = e.target.closest(".grid-col-header");
        if (colHdrEl) {
          e.preventDefault();
          this.closePopover();
          this.closeColFilterPopover();
          this.setAllSelected(false);
          if (this.editing) this.commitInlineEdit();
          const resizerEl = colHdrEl.querySelector(".col-resizer");
          const cIdx = resizerEl ? parseInt(resizerEl.dataset.col, 10) : -1;
          const lastRow = Math.max(0, this.filteredRows.length - 1);
          if (cIdx >= 0 && this.filteredRows.length > 0) {
            if (e.shiftKey && this.selectedColIdx >= 0) {
              this.selectedFilteredIdx = 0;
              this.extendSelection(lastRow, cIdx, { scrollIntoView: false });
            } else {
              this.selectRange(0, cIdx, lastRow, cIdx, { scrollIntoView: false });
            }
            this._dragMode = "col";
            this.scrollEl.focus({ preventScroll: true });
          }
        }
      });

      // Drag-to-select rectangular range (like Excel / Google Sheets)
      window.addEventListener("mousemove", (e) => {
        if (!this._dragMode) return;
        const pos = this._pointToCell(e.clientX, e.clientY);
        if (!pos) return;
        if (this._dragMode === "cell") {
          if (pos.fIdx !== this.selEndRow || pos.cIdx !== this.selEndCol) {
            this.extendSelection(pos.fIdx, pos.cIdx, { scrollIntoView: false });
          }
        } else if (this._dragMode === "row") {
          const lastCol = Math.max(0, this.headers.length - 1);
          if (pos.fIdx !== this.selEndRow || lastCol !== this.selEndCol) {
            this.extendSelection(pos.fIdx, lastCol, { scrollIntoView: false });
          }
        } else if (this._dragMode === "col") {
          const lastRow = Math.max(0, this.filteredRows.length - 1);
          if (lastRow !== this.selEndRow || pos.cIdx !== this.selEndCol) {
            this.extendSelection(lastRow, pos.cIdx, { scrollIntoView: false });
          }
        }
      });

      window.addEventListener("mouseup", () => {
        this._dragMode = null;
      });

      // Double-click to edit or open dropdown
      this.scrollEl.addEventListener("dblclick", (e) => {
        const cellEl = e.target.closest(".grid-cell");
        if (!cellEl) return;
        const fIdx = parseInt(cellEl.dataset.fidx, 10);
        const cIdx = parseInt(cellEl.dataset.col, 10);
        this.selectCell(fIdx, cIdx, { scrollIntoView: false });
        const rowObj = this.filteredRows[fIdx];
        if (!rowObj) return;
        const ddInfo = this.getDropdownInfo(rowObj.row_index, cIdx + 1);
        if (ddInfo) {
          this.openCellPopover(fIdx, cIdx, cellEl);
        } else {
          this.startInlineEdit(fIdx, cIdx);
        }
      });

      // Keyboard navigation & direct typing
      this.scrollEl.addEventListener("keydown", (e) => {
        if (this.editing) return;

        // Ctrl+A: select entire grid
        if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "a") {
          e.preventDefault();
          this.setAllSelected(true);
          if (this.cb.onToast) {
            this.cb.onToast(
              `Đã chọn toàn bộ ${this.filteredRows.length} dòng × ${this.headers.length} cột — nhấn Ctrl+C để sao chép`,
              "info"
            );
          }
          return;
        }

        // Copy / Paste
        if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "c") {
          e.preventDefault();
          if (this.allSelected) {
            this.copyAllData(true);
          } else {
            this._copySelectedCell();
          }
          return;
        }
        if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "v") {
          // handled by paste event below
          return;
        }

        if (this.selectedFilteredIdx < 0 || this.selectedColIdx < 0) return;

        if (e.key === "Escape") {
          this.setAllSelected(false);
          this.closePopover();
          this.closeColFilterPopover();
          return;
        }

        const maxRow = this.filteredRows.length - 1;
        const maxCol = this.headers.length - 1;

        if (e.key === "ArrowUp") {
          e.preventDefault();
          this.setAllSelected(false);
          if (e.shiftKey) {
            const curR = this.selEndRow >= 0 ? this.selEndRow : this.selectedFilteredIdx;
            const curC = this.selEndCol >= 0 ? this.selEndCol : this.selectedColIdx;
            this.extendSelection(Math.max(0, curR - 1), curC);
          } else {
            this.selectCell(Math.max(0, this.selectedFilteredIdx - 1), this.selectedColIdx);
          }
        } else if (e.key === "ArrowDown") {
          e.preventDefault();
          this.setAllSelected(false);
          if (e.shiftKey) {
            const curR = this.selEndRow >= 0 ? this.selEndRow : this.selectedFilteredIdx;
            const curC = this.selEndCol >= 0 ? this.selEndCol : this.selectedColIdx;
            this.extendSelection(Math.min(maxRow, curR + 1), curC);
          } else {
            this.selectCell(Math.min(maxRow, this.selectedFilteredIdx + 1), this.selectedColIdx);
          }
        } else if (e.key === "ArrowLeft") {
          e.preventDefault();
          this.setAllSelected(false);
          if (e.shiftKey) {
            const curR = this.selEndRow >= 0 ? this.selEndRow : this.selectedFilteredIdx;
            const curC = this.selEndCol >= 0 ? this.selEndCol : this.selectedColIdx;
            this.extendSelection(curR, Math.max(0, curC - 1));
          } else {
            this.selectCell(this.selectedFilteredIdx, Math.max(0, this.selectedColIdx - 1));
          }
        } else if (e.key === "ArrowRight") {
          e.preventDefault();
          this.setAllSelected(false);
          if (e.shiftKey) {
            const curR = this.selEndRow >= 0 ? this.selEndRow : this.selectedFilteredIdx;
            const curC = this.selEndCol >= 0 ? this.selEndCol : this.selectedColIdx;
            this.extendSelection(curR, Math.min(maxCol, curC + 1));
          } else {
            this.selectCell(this.selectedFilteredIdx, Math.min(maxCol, this.selectedColIdx + 1));
          }
        } else if (e.key === "Tab") {
          e.preventDefault();
          this.setAllSelected(false);
          const nextCol = e.shiftKey
            ? Math.max(0, this.selectedColIdx - 1)
            : Math.min(maxCol, this.selectedColIdx + 1);
          this.selectCell(this.selectedFilteredIdx, nextCol);
        } else if (e.key === "Enter") {
          e.preventDefault();
          this.setAllSelected(false);
          this.selectCell(Math.min(maxRow, this.selectedFilteredIdx + 1), this.selectedColIdx);
        } else if (e.key === "F2") {
          e.preventDefault();
          this.setAllSelected(false);
          const rowObj = this.filteredRows[this.selectedFilteredIdx];
          if (rowObj && this.getDropdownInfo(rowObj.row_index, this.selectedColIdx + 1)) {
            this.openCellPopover(this.selectedFilteredIdx, this.selectedColIdx);
          } else {
            this.startInlineEdit(this.selectedFilteredIdx, this.selectedColIdx);
          }
        } else if (e.key === "Delete" || e.key === "Backspace") {
          e.preventDefault();
          this.setAllSelected(false);
          this._clearSelectedCell();
        } else if (
          e.key.length === 1 &&
          !e.ctrlKey &&
          !e.metaKey &&
          !e.altKey
        ) {
          e.preventDefault();
          this.setAllSelected(false);
          this.startInlineEdit(this.selectedFilteredIdx, this.selectedColIdx, e.key);
        }
      });

      // Paste (supports single cell or multi-cell TSV)
      this.scrollEl.addEventListener("paste", (e) => {
        if (this.editing) return;
        if (this.selectedFilteredIdx < 0 || this.selectedColIdx < 0) return;
        const text = (e.clipboardData || window.clipboardData).getData("text");
        if (text == null) return;
        e.preventDefault();
        this._handlePasteText(text);
      });
    }

    _bindPopoverEvents() {
      this.popoverEl = document.getElementById("cell-popover");
      this.popoverSearchEl = document.getElementById("popover-search");
      this.popoverListEl = document.getElementById("popover-list");
      this.popoverFooterEl = document.getElementById("popover-footer");
      this.popoverClearBtn = document.getElementById("popover-clear");
      this.popoverCancelBtn = document.getElementById("popover-cancel");
      this.popoverApplyBtn = document.getElementById("popover-apply");

      this.popoverSearchEl.addEventListener("input", () => {
        if (this.popoverState) this._renderPopoverOptions();
      });

      this.popoverSearchEl.addEventListener("keydown", (e) => {
        if (e.key === "Escape") {
          e.preventDefault();
          this.closePopover();
          this.scrollEl.focus({ preventScroll: true });
        } else if (e.key === "Enter" && this.popoverState && !this.popoverState.isMulti) {
          const firstBtn = this.popoverListEl.querySelector(".popover-opt");
          if (firstBtn) firstBtn.click();
        }
      });

      this.popoverClearBtn.addEventListener("click", () => {
        if (!this.popoverState) return;
        this.popoverState.selectedSet.clear();
        this._renderPopoverOptions();
      });

      this.popoverCancelBtn.addEventListener("click", () => {
        this.closePopover();
        this.scrollEl.focus({ preventScroll: true });
      });

      this.popoverApplyBtn.addEventListener("click", () => {
        if (!this.popoverState) return;
        const { rowIndex, col1Based, selectedSet } = this.popoverState;
        const joined = Array.from(selectedSet).join(", ");
        this.closePopover();
        this._commitValue(rowIndex, col1Based, joined);
        this.scrollEl.focus({ preventScroll: true });
      });

      document.addEventListener("mousedown", (e) => {
        if (
          this.popoverState &&
          !this.popoverEl.contains(e.target) &&
          !e.target.closest(".cell-caret")
        ) {
          this.closePopover();
        }
      });
    }

    setData(sheetData, dropdownData) {
      this.closePopover();
      this.closeColFilterPopover();
      this.cancelInlineEdit();
      this.setAllSelected(false);

      this.sheetName = sheetData.sheet_name || "";
      this.headerRow = sheetData.header_row || 1;
      this.headers = Array.isArray(sheetData.headers) ? sheetData.headers : [];
      this.colLetters =
        Array.isArray(sheetData.col_letters) && sheetData.col_letters.length === this.headers.length
          ? sheetData.col_letters
          : this.headers.map((_, i) => colIndexToLetter(i + 1));

      this.allRows = Array.isArray(sheetData.rows) ? sheetData.rows : [];
      this.meta = Object.assign(
        { total_rows: this.allRows.length, total_cols: this.headers.length, paired_mode: false },
        sheetData.meta || {}
      );

      this.columnFilters.clear();
      this.sortState = null;

      // Default frozen left columns: 6 core identifying columns (A-F) on KetQua, 0 on others
      this.frozenColCount =
        this.sheetName === "KetQua" ? Math.min(6, this.headers.length) : 0;

      this.rowMap.clear();
      for (let i = 0; i < this.allRows.length; i++) {
        this.rowMap.set(this.allRows[i].row_index, this.allRows[i]);
      }

      this.setDropdowns(dropdownData);
      this._initColumnWidths();
      this.applyFilter(this.searchQuery);

      this.scrollEl.scrollTop = 0;
      this.scrollEl.scrollLeft = 0;

      if (this.filteredRows.length > 0 && this.headers.length > 0) {
        this.selectCell(0, 0, { scrollIntoView: false });
      } else {
        this.selectedFilteredIdx = -1;
        this.selectedColIdx = -1;
        if (this.cb.onSelectCell) this.cb.onSelectCell(null);
      }

      this.renderViewport();
    }

    setFrozenColCount(count) {
      const n = Math.max(0, Math.min(this.headers.length, parseInt(count, 10) || 0));
      this.frozenColCount = n;
      this._recomputeColMetrics();
      this.renderViewport();
      return this.frozenColCount;
    }

    setAllSelected(flag) {
      this.allSelected = !!flag;
      this.scrollEl.classList.toggle("grid-all-selected", this.allSelected);
    }

    toggleSelectAllGrid() {
      this.setAllSelected(!this.allSelected);
      if (this.allSelected && this.cb.onToast) {
        this.cb.onToast(
          `Đã chọn toàn bộ ${this.filteredRows.length} dòng × ${this.headers.length} cột — nhấn Ctrl+C để sao chép`,
          "info"
        );
      }
    }

    setDropdowns(dd) {
      const src = dd || {};
      this.dropdowns = {
        columns: src.columns || {},
        row_specific: src.row_specific || {},
        status_colors: Object.assign({}, DEFAULT_STATUS_COLORS, src.status_colors || {}),
        multi_select_cols: (src.multi_select_cols || []).map(Number),
        odd_only_cols: (src.odd_only_cols || []).map(Number),
        even_only_cols: (src.even_only_cols || []).map(Number),
      };
    }

    setHighlights(highlightsObj) {
      this.highlights = highlightsObj || {};
      this.renderViewport();
    }

    _initColumnWidths() {
      const count = this.headers.length;
      this.colWidths = new Array(count);
      const ketQuaLeadWidths = [56, 122, 134, 140, 88, 112, 138, 145, 110, 66, 108];
      for (let i = 0; i < count; i++) {
        const h = String(this.headers[i] || "");
        let w = 132;
        if (h.length <= 4) w = 86;
        else if (h.length <= 10) w = 120;
        else if (h.length <= 18) w = 156;
        else w = 196;
        if (this.meta.paired_mode) {
          if (i < ketQuaLeadWidths.length) {
            w = ketQuaLeadWidths[i];
          } else if (i >= 11 && i <= 70) {
            w = 112;
          }
        }
        this.colWidths[i] = w;
      }
      this._recomputeColMetrics();
    }

    _recomputeColMetrics() {
      let x = 0;
      this.colLefts = new Array(this.colWidths.length);
      for (let i = 0; i < this.colWidths.length; i++) {
        this.colLefts[i] = x;
        x += this.colWidths[i];
      }
      this.totalColsWidth = x;

      const freezeN = Math.max(0, Math.min(this.frozenColCount, this.colWidths.length));
      let fw = 0;
      for (let i = 0; i < freezeN; i++) fw += this.colWidths[i];
      this.frozenWidth = fw;

      this._updateSizerDimensions();
    }

    _updateSizerDimensions() {
      const totalW = ROW_NUM_W + this.totalColsWidth;
      const bodyH = Math.max(ROW_H, this.filteredRows.length * ROW_H);
      this.sizerEl.style.width = totalW + "px";
      this.sizerEl.style.height = HEADER_H + bodyH + "px";
      this.headerBarEl.style.width = totalW + "px";
      this.headerStickyLeftEl.style.width = ROW_NUM_W + this.frozenWidth + "px";
      this.headerFrozenCellsEl.style.width = this.frozenWidth + "px";
      this.headerCellsEl.style.width = this.totalColsWidth + "px";
      this.bodyLayerEl.style.width = totalW + "px";
      this.bodyLayerEl.style.height = bodyH + "px";
    }

    _groupRowsIntoUnits(rows) {
      if (!this.meta.paired_mode) {
        return rows.map((r) => [r]);
      }
      const units = [];
      for (let i = 0; i < rows.length; i++) {
        const r = rows[i];
        const next = rows[i + 1];
        if (next && r.row_index % 2 === 0 && next.row_index === r.row_index + 1) {
          units.push([r, next]);
          i++;
        } else {
          units.push([r]);
        }
      }
      return units;
    }

    _compareCellValues(aRaw, bRaw) {
      const a = String(aRaw == null ? "" : aRaw).trim();
      const b = String(bRaw == null ? "" : bRaw).trim();
      if (a === b) return 0;
      if (!a) return 1;
      if (!b) return -1;

      // dd/MM/yyyy date comparison
      const dmA = a.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
      const dmB = b.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
      if (dmA && dmB) {
        const ka = Number(dmA[3]) * 10000 + Number(dmA[2]) * 100 + Number(dmA[1]);
        const kb = Number(dmB[3]) * 10000 + Number(dmB[2]) * 100 + Number(dmB[1]);
        return ka - kb;
      }

      // Numeric comparison
      const numA = Number(a.replace(/,/g, ""));
      const numB = Number(b.replace(/,/g, ""));
      if (!Number.isNaN(numA) && !Number.isNaN(numB)) {
        return numA - numB;
      }
      return a.localeCompare(b, "vi", { numeric: true, sensitivity: "base" });
    }

    applyFilter(query) {
      if (query !== undefined) {
        this.searchQuery = (query || "").trim();
      }
      const needle = this.searchQuery ? normalizeText(this.searchQuery) : "";
      const hasColFilters = this.columnFilters.size > 0;
      const units = this._groupRowsIntoUnits(this.allRows);

      let matchedUnits = units;

      if (hasColFilters || needle) {
        matchedUnits = units.filter((unit) => {
          // 1. Check all active per-column Excel filters
          if (hasColFilters) {
            for (const [colIdx, allowedSet] of this.columnFilters.entries()) {
              const hit = unit.some((row) => {
                const v = row.values && row.values[colIdx] != null ? String(row.values[colIdx]).trim() : "";
                return allowedSet.has(v);
              });
              if (!hit) return false;
            }
          }
          // 2. Check global search
          if (needle) {
            const hitSearch = unit.some((row) =>
              (row.values || []).some((v) => normalizeText(v).includes(needle))
            );
            if (!hitSearch) return false;
          }
          return true;
        });
      }

      // 3. Apply column sort if active
      if (this.sortState) {
        const { colIdx, dir } = this.sortState;
        const mul = dir === "desc" ? -1 : 1;
        matchedUnits = matchedUnits.slice().sort((uA, uB) => {
          const valA = uA[0] && uA[0].values ? uA[0].values[colIdx] : "";
          const valB = uB[0] && uB[0].values ? uB[0].values[colIdx] : "";
          return this._compareCellValues(valA, valB) * mul;
        });
      }

      const out = [];
      for (let i = 0; i < matchedUnits.length; i++) {
        const u = matchedUnits[i];
        for (let j = 0; j < u.length; j++) out.push(u[j]);
      }
      this.filteredRows = out;

      this._updateSizerDimensions();
      if (this.selectedFilteredIdx >= this.filteredRows.length) {
        this.selectedFilteredIdx = this.filteredRows.length > 0 ? 0 : -1;
      }
      this.renderViewport();

      const summary = {
        filtered: this.filteredRows.length,
        total: this.allRows.length,
        activeColFilters: this.columnFilters.size,
        sortState: this.sortState,
      };
      if (this.cb.onFilterChange) this.cb.onFilterChange(summary);
      return summary;
    }

    clearAllColumnFilters() {
      this.columnFilters.clear();
      this.sortState = null;
      return this.applyFilter();
    }

    getDropdownInfo(rowIndex, col1Based) {
      const dd = this.dropdowns;
      if (!dd) return null;

      if (dd.odd_only_cols.includes(col1Based) && rowIndex % 2 === 0) return null;
      if (dd.even_only_cols.includes(col1Based) && rowIndex % 2 === 1) return null;

      const key = `${rowIndex}_${col1Based}`;
      let options = null;
      if (dd.row_specific && Array.isArray(dd.row_specific[key])) {
        options = dd.row_specific[key];
      } else if (dd.columns) {
        if (Array.isArray(dd.columns[col1Based])) {
          options = dd.columns[col1Based];
        } else if (Array.isArray(dd.columns[String(col1Based)])) {
          options = dd.columns[String(col1Based)];
        }
      }

      if (!options || options.length === 0) return null;
      return {
        options,
        isMulti: dd.multi_select_cols.includes(col1Based),
      };
    }

    _getHighlight(rowIndex, col1Based) {
      if (this.sheetName !== "KetQua") return null;
      const h = this.highlights[`${rowIndex}_${col1Based}`];
      if (!h) return null;
      if (typeof h === "string") {
        const isRed = h.toLowerCase().includes("cross") || h.toLowerCase().includes("red");
        return {
          cls: isRed ? "wl-cross-province" : "wl-overload",
          tooltip: isRed ? "Cảnh báo: Khác tỉnh cùng ngày" : "Cảnh báo: Quá 4 KN/ngày",
        };
      }
      const t = String(h.type || h.level || "").toLowerCase();
      const isRed =
        t.includes("cross") ||
        t.includes("red") ||
        t.includes("province") ||
        String(h.bg || "").toLowerCase() === "#ffcccc";
      return {
        cls: isRed ? "wl-cross-province" : "wl-overload",
        tooltip:
          h.tooltip ||
          h.reason ||
          h.message ||
          (isRed ? "Cảnh báo: Khác tỉnh cùng ngày" : "Cảnh báo: Quá 4 KN/ngày"),
      };
    }

    _scheduleRender() {
      if (this._rafPending) return;
      this._rafPending = true;
      requestAnimationFrame(() => {
        this._rafPending = false;
        this.renderViewport();
      });
    }

    _findFirstVisibleCol(scrollLeft) {
      let lo = 0;
      let hi = this.colLefts.length - 1;
      let ans = 0;
      while (lo <= hi) {
        const mid = (lo + hi) >> 1;
        if (this.colLefts[mid] + this.colWidths[mid] >= scrollLeft) {
          ans = mid;
          hi = mid - 1;
        } else {
          lo = mid + 1;
        }
      }
      return ans;
    }

    getSelectionBounds() {
      if (this.selectedFilteredIdx < 0 || this.selectedColIdx < 0) return null;
      const er = this.selEndRow >= 0 ? this.selEndRow : this.selectedFilteredIdx;
      const ec = this.selEndCol >= 0 ? this.selEndCol : this.selectedColIdx;
      const maxR = Math.max(0, this.filteredRows.length - 1);
      const maxC = Math.max(0, this.headers.length - 1);
      const r1 = Math.max(0, Math.min(maxR, Math.min(this.selectedFilteredIdx, er)));
      const r2 = Math.max(0, Math.min(maxR, Math.max(this.selectedFilteredIdx, er)));
      const c1 = Math.max(0, Math.min(maxC, Math.min(this.selectedColIdx, ec)));
      const c2 = Math.max(0, Math.min(maxC, Math.max(this.selectedColIdx, ec)));
      return {
        r1,
        r2,
        c1,
        c2,
        isMulti: r2 > r1 || c2 > c1,
      };
    }

    _pointToCell(clientX, clientY) {
      if (this.filteredRows.length === 0 || this.headers.length === 0) return null;
      const rect = this.scrollEl.getBoundingClientRect();
      const relY = clientY - rect.top - HEADER_H + this.scrollEl.scrollTop;
      const fIdx = Math.max(
        0,
        Math.min(this.filteredRows.length - 1, Math.floor(relY / ROW_H))
      );

      const relXFromGrid = clientX - rect.left - ROW_NUM_W;
      let targetX;
      if (this.frozenColCount > 0 && relXFromGrid < this.frozenWidth) {
        targetX = Math.max(0, relXFromGrid);
      } else {
        targetX = Math.max(0, relXFromGrid + this.scrollEl.scrollLeft);
      }

      // Binary search column index for targetX
      let lo = 0;
      let hi = this.colLefts.length - 1;
      let cIdx = hi;
      while (lo <= hi) {
        const mid = (lo + hi) >> 1;
        if (targetX < this.colLefts[mid]) {
          hi = mid - 1;
        } else if (targetX >= this.colLefts[mid] + this.colWidths[mid]) {
          lo = mid + 1;
        } else {
          cIdx = mid;
          break;
        }
      }
      if (targetX <= 0) cIdx = 0;
      return { fIdx, cIdx };
    }

    _renderColHeaderHtml(c, isFrozen, isLastFrozen, bounds) {
      const left = this.colLefts[c];
      const w = this.colWidths[c];
      const inColRange = bounds && c >= bounds.c1 && c <= bounds.c2;
      const activeCls = inColRange ? " active-col" : "";
      const frozenCls = isFrozen ? (isLastFrozen ? " frozen-col frozen-last" : " frozen-col") : "";
      const letter = this.colLetters[c] || colIndexToLetter(c + 1);
      const title = this.headers[c] || "";
      const hasFilter = this.columnFilters.has(c);
      const isSorted = this.sortState && this.sortState.colIdx === c;
      const filterCls =
        "col-filter-btn" + (hasFilter ? " active" : "") + (isSorted ? " sorted" : "");
      const sortGlyph = isSorted
        ? this.sortState.dir === "asc"
          ? "↑"
          : "↓"
        : `<svg viewBox="0 0 16 16" width="11" height="11" fill="${hasFilter ? "currentColor" : "none"}" stroke="currentColor" stroke-width="1.6"><path d="M2 3h12l-4.6 5.4v4.1l-2.8 1.2V8.4L2 3z"/></svg>`;
      return (
        `<div class="grid-col-header${activeCls}${frozenCls}" style="left:${left}px;width:${w}px" title="${escapeHtml(letter + ": " + title)}">` +
        `<span class="col-letter">${escapeHtml(letter)}</span>` +
        `<span class="col-title">${escapeHtml(title)}</span>` +
        `<button type="button" class="${filterCls}" data-col="${c}" title="Lọc / Sắp xếp cột ${escapeHtml(letter)}">${sortGlyph}</button>` +
        `<div class="col-resizer" data-col="${c}"></div>` +
        `</div>`
      );
    }

    _renderCellHtml(r, realRow, c, vals, now, statusColors, isPhanCong, isFrozen, isLastFrozen, bounds) {
      const col1 = c + 1;
      const rawVal = vals[c] == null ? "" : String(vals[c]);
      const left = ROW_NUM_W + this.colLefts[c];
      const w = this.colWidths[c];

      let cls = "grid-cell";
      if (isFrozen) cls += isLastFrozen ? " frozen-col frozen-last" : " frozen-col";
      if (r === this.selectedFilteredIdx && c === this.selectedColIdx) {
        cls += " selected";
      }
      if (bounds && bounds.isMulti && r >= bounds.r1 && r <= bounds.r2 && c >= bounds.c1 && c <= bounds.c2) {
        cls += " in-range";
        if (r === bounds.r1) cls += " range-top";
        if (r === bounds.r2) cls += " range-bottom";
        if (c === bounds.c1) cls += " range-left";
        if (c === bounds.c2) cls += " range-right";
      }

      const ddInfo = this.getDropdownInfo(realRow, col1);
      if (ddInfo) cls += " has-dropdown";

      const hl = this._getHighlight(realRow, col1);
      if (hl) cls += " " + hl.cls;

      const flashKey = `${realRow}_${col1}`;
      const flashExpiry = this.flashedCells.get(flashKey);
      if (flashExpiry && flashExpiry > now) {
        cls += " cell-flash";
      } else if (flashExpiry) {
        this.flashedCells.delete(flashKey);
      }

      let inner = "";
      if (isPhanCong && col1 === 15 && rawVal && statusColors[rawVal]) {
        inner = `<span class="status-badge-cell" style="background:${escapeHtml(statusColors[rawVal])}">${escapeHtml(rawVal)}</span>`;
      } else {
        inner = `<span class="grid-cell-text">${escapeHtml(rawVal)}</span>`;
      }

      if (ddInfo) {
        inner += `<span class="cell-caret" title="${ddInfo.isMulti ? "Chọn nhiều giá trị" : "Chọn từ danh sách"}">▾</span>`;
      }

      const tooltip = hl ? hl.tooltip : rawVal;
      return (
        `<div class="${cls}" data-fidx="${r}" data-col="${c}" style="left:${left}px;width:${w}px" title="${escapeHtml(tooltip)}">` +
        inner +
        `</div>`
      );
    }

    renderViewport() {
      const totalRows = this.filteredRows.length;
      const totalCols = this.headers.length;

      if (totalCols === 0) {
        this.headerFrozenCellsEl.innerHTML = "";
        this.headerCellsEl.innerHTML = "";
        this.bodyLayerEl.innerHTML = "";
        return;
      }

      const freezeN = Math.max(0, Math.min(this.frozenColCount, totalCols));
      const scrollTop = this.scrollEl.scrollTop;
      const scrollLeft = this.scrollEl.scrollLeft;
      const viewH = this.scrollEl.clientHeight || 600;
      const viewW = this.scrollEl.clientWidth || 1000;

      const startRow = Math.max(0, Math.floor(scrollTop / ROW_H) - OVERSCAN_ROWS);
      const endRow = Math.min(
        totalRows - 1,
        Math.ceil((scrollTop + viewH) / ROW_H) + OVERSCAN_ROWS
      );

      const firstCol = this._findFirstVisibleCol(scrollLeft + this.frozenWidth);
      const startCol = Math.max(freezeN, firstCol - OVERSCAN_COLS);
      let endCol = startCol;
      const maxX = scrollLeft + viewW;
      while (endCol < totalCols - 1 && this.colLefts[endCol] < maxX) {
        endCol++;
      }
      endCol = Math.min(totalCols - 1, endCol + OVERSCAN_COLS);

      const bounds = this.getSelectionBounds();

      // 1. Render frozen + visible scrollable column headers
      let frozenHdrHtml = "";
      for (let c = 0; c < freezeN; c++) {
        frozenHdrHtml += this._renderColHeaderHtml(c, true, c === freezeN - 1, bounds);
      }
      this.headerFrozenCellsEl.innerHTML = frozenHdrHtml;

      let hdrHtml = "";
      for (let c = startCol; c <= endCol; c++) {
        hdrHtml += this._renderColHeaderHtml(c, false, false, bounds);
      }
      this.headerCellsEl.innerHTML = hdrHtml;

      // 2. Render visible body rows
      const now = Date.now();
      const statusColors = this.dropdowns.status_colors || DEFAULT_STATUS_COLORS;
      const isPhanCong = this.sheetName === "PhanCong";
      const pairedMode = !!this.meta.paired_mode;
      const stickyLeftW = ROW_NUM_W + this.frozenWidth;

      let rowsHtml = "";
      for (let r = startRow; r <= endRow; r++) {
        const rowObj = this.filteredRows[r];
        if (!rowObj) continue;
        const realRow = rowObj.row_index;
        const top = r * ROW_H;
        const pairCls = pairedMode
          ? realRow % 2 === 0
            ? " paired-even"
            : " paired-odd"
          : "";
        const activeRowCls =
          bounds && r >= bounds.r1 && r <= bounds.r2 ? " active-row" : "";
        const vals = rowObj.values || [];

        rowsHtml +=
          `<div class="grid-row${pairCls}" style="top:${top}px;height:${ROW_H}px;width:${ROW_NUM_W + this.totalColsWidth}px">` +
          `<div class="grid-row-sticky-left" style="width:${stickyLeftW}px">` +
          `<div class="grid-row-num${activeRowCls}" data-fidx="${r}" style="width:${ROW_NUM_W}px">${realRow}</div>`;

        for (let c = 0; c < freezeN; c++) {
          rowsHtml += this._renderCellHtml(
            r,
            realRow,
            c,
            vals,
            now,
            statusColors,
            isPhanCong,
            true,
            c === freezeN - 1,
            bounds
          );
        }
        rowsHtml += `</div>`;

        for (let c = startCol; c <= endCol; c++) {
          rowsHtml += this._renderCellHtml(
            r,
            realRow,
            c,
            vals,
            now,
            statusColors,
            isPhanCong,
            false,
            false,
            bounds
          );
        }
        rowsHtml += `</div>`;
      }
      this.bodyLayerEl.innerHTML = rowsHtml;

      // Re-attach inline editor if currently open (keep aligned for frozen cols)
      if (this.editing && this.editing.inputEl) {
        const ec = this.editing.colIdx;
        const isFrozenEdit = ec < freezeN;
        this.editing.inputEl.style.left =
          (isFrozenEdit ? scrollLeft : 0) + ROW_NUM_W + this.colLefts[ec] + "px";
        this.bodyLayerEl.appendChild(this.editing.inputEl);
      }
    }

    selectCell(filteredIdx, colIdx, opts) {
      const options = Object.assign({ scrollIntoView: true }, opts || {});
      if (
        filteredIdx < 0 ||
        filteredIdx >= this.filteredRows.length ||
        colIdx < 0 ||
        colIdx >= this.headers.length
      ) {
        return;
      }

      this.selectedFilteredIdx = filteredIdx;
      this.selectedColIdx = colIdx;
      this.selEndRow = filteredIdx;
      this.selEndCol = colIdx;

      if (options.scrollIntoView) {
        this._ensureCellVisible(filteredIdx, colIdx);
      }

      this.renderViewport();

      const info = this.getSelectedCellInfo();
      if (this.cb.onSelectCell) this.cb.onSelectCell(info);
    }

    selectRange(startRow, startCol, endRow, endCol, opts) {
      const options = Object.assign({ scrollIntoView: true }, opts || {});
      const maxR = this.filteredRows.length - 1;
      const maxC = this.headers.length - 1;
      if (maxR < 0 || maxC < 0) return;

      this.selectedFilteredIdx = Math.max(0, Math.min(maxR, startRow));
      this.selectedColIdx = Math.max(0, Math.min(maxC, startCol));
      this.selEndRow = Math.max(0, Math.min(maxR, endRow));
      this.selEndCol = Math.max(0, Math.min(maxC, endCol));

      if (options.scrollIntoView) {
        this._ensureCellVisible(this.selEndRow, this.selEndCol);
      }
      this.renderViewport();
      if (this.cb.onSelectCell) this.cb.onSelectCell(this.getSelectedCellInfo());
    }

    extendSelection(endRow, endCol, opts) {
      const options = Object.assign({ scrollIntoView: true }, opts || {});
      const maxR = this.filteredRows.length - 1;
      const maxC = this.headers.length - 1;
      if (maxR < 0 || maxC < 0) return;

      this.selEndRow = Math.max(0, Math.min(maxR, endRow));
      this.selEndCol = Math.max(0, Math.min(maxC, endCol));

      if (options.scrollIntoView) {
        this._ensureCellVisible(this.selEndRow, this.selEndCol);
      }
      this.renderViewport();
      if (this.cb.onSelectCell) this.cb.onSelectCell(this.getSelectedCellInfo());
    }

    getSelectedCellInfo() {
      if (this.selectedFilteredIdx < 0 || this.selectedColIdx < 0) return null;
      const rowObj = this.filteredRows[this.selectedFilteredIdx];
      if (!rowObj) return null;
      const col1 = this.selectedColIdx + 1;
      const colLetter = this.colLetters[this.selectedColIdx] || colIndexToLetter(col1);
      const val =
        rowObj.values[this.selectedColIdx] == null
          ? ""
          : String(rowObj.values[this.selectedColIdx]);
      const ddInfo = this.getDropdownInfo(rowObj.row_index, col1);
      const bounds = this.getSelectionBounds();
      let address = `${colLetter}${rowObj.row_index}`;
      if (bounds && bounds.isMulti) {
        const startRowReal = this.filteredRows[bounds.r1].row_index;
        const endRowReal = this.filteredRows[bounds.r2].row_index;
        const c1L = this.colLetters[bounds.c1] || colIndexToLetter(bounds.c1 + 1);
        const c2L = this.colLetters[bounds.c2] || colIndexToLetter(bounds.c2 + 1);
        address = `${c1L}${startRowReal}:${c2L}${endRowReal}`;
      }
      return {
        filteredIdx: this.selectedFilteredIdx,
        colIdx: this.selectedColIdx,
        rowIndex: rowObj.row_index,
        col1Based: col1,
        colLetter,
        address,
        header: this.headers[this.selectedColIdx] || "",
        value: val,
        hasDropdown: !!ddInfo,
        isMulti: ddInfo ? ddInfo.isMulti : false,
      };
    }

    _ensureCellVisible(fIdx, cIdx) {
      const cellTop = fIdx * ROW_H;
      const cellBottom = cellTop + ROW_H;
      const viewTop = this.scrollEl.scrollTop;
      const viewH = this.scrollEl.clientHeight - HEADER_H;

      if (cellTop < viewTop) {
        this.scrollEl.scrollTop = cellTop;
      } else if (cellBottom > viewTop + viewH) {
        this.scrollEl.scrollTop = Math.max(0, cellBottom - viewH);
      }

      // Frozen columns are always visible horizontally
      if (cIdx < this.frozenColCount) return;

      const cellLeft = this.colLefts[cIdx];
      const cellRight = cellLeft + this.colWidths[cIdx];
      const viewLeft = this.scrollEl.scrollLeft + this.frozenWidth;
      const viewW = this.scrollEl.clientWidth - ROW_NUM_W - this.frozenWidth;

      if (cellLeft < viewLeft) {
        this.scrollEl.scrollLeft = Math.max(0, cellLeft - this.frozenWidth);
      } else if (cellRight > viewLeft + viewW) {
        this.scrollEl.scrollLeft = Math.max(0, cellRight - this.frozenWidth - viewW);
      }
    }

    scrollToRealCell(realRowIndex, col1Based) {
      let fIdx = this.filteredRows.findIndex((r) => r.row_index === realRowIndex);
      if (fIdx === -1 && (this.searchQuery || this.columnFilters.size > 0)) {
        this.columnFilters.clear();
        this.applyFilter("");
        fIdx = this.filteredRows.findIndex((r) => r.row_index === realRowIndex);
      }
      if (fIdx === -1) return false;

      const cIdx = Math.max(0, Math.min(this.headers.length - 1, col1Based - 1));
      const targetTop = Math.max(0, fIdx * ROW_H - (this.scrollEl.clientHeight - HEADER_H) / 2);
      this.scrollEl.scrollTop = targetTop;
      if (cIdx >= this.frozenColCount) {
        const usableW = Math.max(120, this.scrollEl.clientWidth - ROW_NUM_W - this.frozenWidth);
        const targetLeft = Math.max(0, this.colLefts[cIdx] - this.frozenWidth - usableW / 2);
        this.scrollEl.scrollLeft = targetLeft;
      }

      this.flashedCells.set(`${realRowIndex}_${col1Based}`, Date.now() + 1400);
      this.selectCell(fIdx, cIdx, { scrollIntoView: false });
      return true;
    }

    startInlineEdit(fIdx, cIdx, initialChar) {
      this.closePopover();
      this.closeColFilterPopover();
      if (this.editing) this.commitInlineEdit();
      const rowObj = this.filteredRows[fIdx];
      if (!rowObj) return;

      const origVal = rowObj.values[cIdx] == null ? "" : String(rowObj.values[cIdx]);
      const isFrozen = cIdx < this.frozenColCount;
      const input = document.createElement("input");
      input.type = "text";
      input.className = "inline-editor";
      input.value = initialChar !== undefined ? initialChar : origVal;
      input.style.top = fIdx * ROW_H + "px";
      input.style.left = (isFrozen ? this.scrollEl.scrollLeft : 0) + ROW_NUM_W + this.colLefts[cIdx] + "px";
      input.style.width = Math.max(this.colWidths[cIdx], 120) + "px";
      input.style.height = ROW_H + "px";
      input.style.zIndex = "35";

      this.editing = {
        filteredIdx: fIdx,
        colIdx: cIdx,
        rowIndex: rowObj.row_index,
        col1Based: cIdx + 1,
        inputEl: input,
        origVal,
      };

      input.addEventListener("keydown", (e) => {
        if (e.key === "Enter") {
          e.preventDefault();
          const nextRow = Math.min(this.filteredRows.length - 1, fIdx + 1);
          this.commitInlineEdit();
          this.selectCell(nextRow, cIdx);
          this.scrollEl.focus({ preventScroll: true });
        } else if (e.key === "Tab") {
          e.preventDefault();
          const nextCol = e.shiftKey
            ? Math.max(0, cIdx - 1)
            : Math.min(this.headers.length - 1, cIdx + 1);
          this.commitInlineEdit();
          this.selectCell(fIdx, nextCol);
          this.scrollEl.focus({ preventScroll: true });
        } else if (e.key === "Escape") {
          e.preventDefault();
          this.cancelInlineEdit();
          this.scrollEl.focus({ preventScroll: true });
        }
      });

      input.addEventListener("blur", () => {
        if (this.editing && this.editing.inputEl === input) {
          this.commitInlineEdit();
        }
      });

      this.bodyLayerEl.appendChild(input);
      input.focus();
      if (initialChar === undefined) {
        input.select();
      } else {
        input.setSelectionRange(input.value.length, input.value.length);
      }
    }

    commitInlineEdit() {
      if (!this.editing) return;
      const { rowIndex, col1Based, inputEl, origVal } = this.editing;
      const newVal = inputEl.value;
      inputEl.remove();
      this.editing = null;
      if (newVal !== origVal) {
        this._commitValue(rowIndex, col1Based, newVal);
      }
    }

    cancelInlineEdit() {
      if (!this.editing) return;
      if (this.editing.inputEl) this.editing.inputEl.remove();
      this.editing = null;
    }

    commitExternalValue(newVal) {
      const info = this.getSelectedCellInfo();
      if (!info) return;
      if (newVal !== info.value) {
        this._commitValue(info.rowIndex, info.col1Based, newVal);
      }
    }

    _clearSelectedCell() {
      const bounds = this.getSelectionBounds();
      if (!bounds) return;
      if (!bounds.isMulti) {
        const info = this.getSelectedCellInfo();
        if (!info || info.value === "") return;
        this._commitValue(info.rowIndex, info.col1Based, "");
        return;
      }

      const edits = [];
      for (let r = bounds.r1; r <= bounds.r2; r++) {
        const rowObj = this.filteredRows[r];
        if (!rowObj) continue;
        for (let c = bounds.c1; c <= bounds.c2; c++) {
          const cur = rowObj.values && rowObj.values[c] != null ? String(rowObj.values[c]) : "";
          if (cur !== "") {
            rowObj.values[c] = "";
            edits.push({ row: rowObj.row_index, col: c + 1, value: "" });
          }
        }
      }
      if (edits.length > 0) {
        this.renderViewport();
        if (this.cb.onSelectCell) this.cb.onSelectCell(this.getSelectedCellInfo());
        if (this.cb.onBatchCommitCells) this.cb.onBatchCommitCells(edits);
      }
    }

    _commitValue(rowIndex, col1Based, newValue) {
      // Optimistic local update
      const rowObj = this.rowMap.get(rowIndex);
      if (rowObj) {
        while (rowObj.values.length < col1Based) rowObj.values.push("");
        rowObj.values[col1Based - 1] = newValue;
      }
      this.renderViewport();
      if (this.cb.onSelectCell) this.cb.onSelectCell(this.getSelectedCellInfo());
      if (this.cb.onCommitCell) {
        this.cb.onCommitCell(rowIndex, col1Based, newValue);
      }
    }

    openCellPopover(fIdx, cIdx, anchorEl) {
      const rowObj = this.filteredRows[fIdx];
      if (!rowObj) return;
      const col1 = cIdx + 1;
      const ddInfo = this.getDropdownInfo(rowObj.row_index, col1);
      if (!ddInfo) return;

      const curVal = rowObj.values[cIdx] == null ? "" : String(rowObj.values[cIdx]);
      const selectedSet = new Set(
        ddInfo.isMulti
          ? curVal
              .split(",")
              .map((s) => s.trim())
              .filter(Boolean)
          : curVal
          ? [curVal.trim()]
          : []
      );

      this.popoverState = {
        filteredIdx: fIdx,
        colIdx: cIdx,
        rowIndex: rowObj.row_index,
        col1Based: col1,
        options: ddInfo.options,
        isMulti: ddInfo.isMulti,
        selectedSet,
      };

      this.popoverSearchEl.value = "";
      this.popoverFooterEl.classList.toggle("hidden", !ddInfo.isMulti);
      this._renderPopoverOptions();

      // Position popover near anchor cell
      const rect = anchorEl
        ? anchorEl.getBoundingClientRect()
        : this._getCellViewportRect(fIdx, cIdx);
      this.popoverEl.classList.remove("hidden");

      const popW = 270;
      const popH = Math.min(340, this.popoverEl.offsetHeight || 280);
      let left = rect.left;
      let top = rect.bottom + 2;
      if (left + popW > window.innerWidth - 10) {
        left = Math.max(10, window.innerWidth - popW - 10);
      }
      if (top + popH > window.innerHeight - 10) {
        top = Math.max(10, rect.top - popH - 2);
      }
      this.popoverEl.style.left = left + "px";
      this.popoverEl.style.top = top + "px";

      setTimeout(() => this.popoverSearchEl.focus(), 10);
    }

    _getCellViewportRect(fIdx, cIdx) {
      const scrollRect = this.scrollEl.getBoundingClientRect();
      const isFrozen = cIdx < this.frozenColCount;
      const left =
        scrollRect.left + ROW_NUM_W + this.colLefts[cIdx] - (isFrozen ? 0 : this.scrollEl.scrollLeft);
      const top = scrollRect.top + HEADER_H + fIdx * ROW_H - this.scrollEl.scrollTop;
      return {
        left,
        top,
        bottom: top + ROW_H,
        right: left + this.colWidths[cIdx],
      };
    }

    _renderPopoverOptions() {
      const st = this.popoverState;
      if (!st) return;
      const q = normalizeText(this.popoverSearchEl.value.trim());
      const filtered = q
        ? st.options.filter((o) => normalizeText(o).includes(q))
        : st.options;

      if (filtered.length === 0) {
        this.popoverListEl.innerHTML = `<div class="popover-empty">Không tìm thấy mục phù hợp</div>`;
        return;
      }

      const statusColors = this.dropdowns.status_colors || DEFAULT_STATUS_COLORS;
      const isStatusCol = this.sheetName === "PhanCong" && st.col1Based === 15;

      let html = "";
      for (let i = 0; i < filtered.length; i++) {
        const opt = String(filtered[i]);
        const isSel = st.selectedSet.has(opt);
        if (st.isMulti) {
          html +=
            `<label class="popover-opt${isSel ? " selected" : ""}">` +
            `<input type="checkbox" data-opt="${escapeHtml(opt)}" ${isSel ? "checked" : ""} />` +
            `<span>${escapeHtml(opt)}</span>` +
            `</label>`;
        } else {
          const badge =
            isStatusCol && statusColors[opt]
              ? `<span class="status-badge-cell" style="background:${escapeHtml(statusColors[opt])}">${escapeHtml(opt)}</span>`
              : `<span>${escapeHtml(opt)}</span>`;
          html +=
            `<button type="button" class="popover-opt${isSel ? " selected" : ""}" data-opt="${escapeHtml(opt)}">` +
            badge +
            `</button>`;
        }
      }
      this.popoverListEl.innerHTML = html;

      if (st.isMulti) {
        this.popoverListEl.querySelectorAll('input[type="checkbox"]').forEach((cb) => {
          cb.addEventListener("change", () => {
            const val = cb.dataset.opt;
            if (cb.checked) st.selectedSet.add(val);
            else st.selectedSet.delete(val);
            cb.closest(".popover-opt").classList.toggle("selected", cb.checked);
          });
        });
      } else {
        this.popoverListEl.querySelectorAll("button.popover-opt").forEach((btn) => {
          btn.addEventListener("click", () => {
            const val = btn.dataset.opt;
            const { rowIndex, col1Based } = st;
            this.closePopover();
            this._commitValue(rowIndex, col1Based, val);
            this.scrollEl.focus({ preventScroll: true });
          });
        });
      }
    }

    closePopover() {
      this.popoverState = null;
      if (this.popoverEl) this.popoverEl.classList.add("hidden");
    }

    /* ==========================================================
       EXCEL-STYLE PER-COLUMN FILTER & SORT POPOVER
       ========================================================== */
    _bindColFilterEvents() {
      this.cfEl = document.getElementById("col-filter-popover");
      this.cfTitleEl = document.getElementById("cf-title");
      this.cfCloseBtn = document.getElementById("cf-close");
      this.cfSortAscBtn = document.getElementById("cf-sort-asc");
      this.cfSortDescBtn = document.getElementById("cf-sort-desc");
      this.cfSearchEl = document.getElementById("cf-search");
      this.cfSelectAllBtn = document.getElementById("cf-select-all");
      this.cfDeselectAllBtn = document.getElementById("cf-deselect-all");
      this.cfCountEl = document.getElementById("cf-count");
      this.cfListEl = document.getElementById("cf-list");
      this.cfClearBtn = document.getElementById("cf-clear");
      this.cfCancelBtn = document.getElementById("cf-cancel");
      this.cfApplyBtn = document.getElementById("cf-apply");

      if (!this.cfEl) return;

      this.cfCloseBtn.addEventListener("click", () => this.closeColFilterPopover());
      this.cfCancelBtn.addEventListener("click", () => this.closeColFilterPopover());

      this.cfSearchEl.addEventListener("input", () => {
        if (this.colFilterState) this._renderColFilterList();
      });

      this.cfSearchEl.addEventListener("keydown", (e) => {
        if (e.key === "Escape") {
          e.preventDefault();
          this.closeColFilterPopover();
        }
      });

      this.cfSortAscBtn.addEventListener("click", () => {
        if (!this.colFilterState) return;
        const colIdx = this.colFilterState.colIdx;
        if (this.sortState && this.sortState.colIdx === colIdx && this.sortState.dir === "asc") {
          this.sortState = null;
        } else {
          this.sortState = { colIdx, dir: "asc" };
        }
        this.closeColFilterPopover();
        this.applyFilter();
      });

      this.cfSortDescBtn.addEventListener("click", () => {
        if (!this.colFilterState) return;
        const colIdx = this.colFilterState.colIdx;
        if (this.sortState && this.sortState.colIdx === colIdx && this.sortState.dir === "desc") {
          this.sortState = null;
        } else {
          this.sortState = { colIdx, dir: "desc" };
        }
        this.closeColFilterPopover();
        this.applyFilter();
      });

      this.cfSelectAllBtn.addEventListener("click", () => {
        if (!this.colFilterState) return;
        const visible = this._getFilteredColFilterItems();
        visible.forEach((item) => this.colFilterState.selectedSet.add(item.val));
        this._renderColFilterList();
      });

      this.cfDeselectAllBtn.addEventListener("click", () => {
        if (!this.colFilterState) return;
        const visible = this._getFilteredColFilterItems();
        visible.forEach((item) => this.colFilterState.selectedSet.delete(item.val));
        this._renderColFilterList();
      });

      this.cfClearBtn.addEventListener("click", () => {
        if (!this.colFilterState) return;
        const colIdx = this.colFilterState.colIdx;
        this.columnFilters.delete(colIdx);
        if (this.sortState && this.sortState.colIdx === colIdx) {
          this.sortState = null;
        }
        this.closeColFilterPopover();
        this.applyFilter();
      });

      this.cfApplyBtn.addEventListener("click", () => {
        if (!this.colFilterState) return;
        const { colIdx, allItems, selectedSet } = this.colFilterState;
        if (selectedSet.size >= allItems.length) {
          this.columnFilters.delete(colIdx);
        } else {
          this.columnFilters.set(colIdx, new Set(selectedSet));
        }
        this.closeColFilterPopover();
        this.applyFilter();
      });

      document.addEventListener("mousedown", (e) => {
        if (
          this.colFilterState &&
          !this.cfEl.contains(e.target) &&
          !e.target.closest(".col-filter-btn")
        ) {
          this.closeColFilterPopover();
        }
      });
    }

    openColFilterPopover(colIdx, anchorEl) {
      this.closePopover();
      if (!this.cfEl) return;

      const letter = this.colLetters[colIdx] || colIndexToLetter(colIdx + 1);
      const title = this.headers[colIdx] || "";
      this.cfTitleEl.textContent = `Lọc cột ${letter}: ${title}`;

      // Collect unique values (respecting OTHER active column filters, just like Excel)
      const units = this._groupRowsIntoUnits(this.allRows);
      const needle = this.searchQuery ? normalizeText(this.searchQuery) : "";
      const counts = new Map();

      for (let i = 0; i < units.length; i++) {
        const unit = units[i];
        let passOther = true;
        for (const [otherCol, allowedSet] of this.columnFilters.entries()) {
          if (otherCol === colIdx) continue;
          const hit = unit.some((row) => {
            const v = row.values && row.values[otherCol] != null ? String(row.values[otherCol]).trim() : "";
            return allowedSet.has(v);
          });
          if (!hit) {
            passOther = false;
            break;
          }
        }
        if (!passOther) continue;
        if (needle) {
          const hitSearch = unit.some((row) =>
            (row.values || []).some((v) => normalizeText(v).includes(needle))
          );
          if (!hitSearch) continue;
        }

        // For paired KetQua rows, count unique values per unit
        const unitVals = new Set();
        if (this.meta.paired_mode && unit.length === 2) {
          const vEven = unit[0].values && unit[0].values[colIdx] != null ? String(unit[0].values[colIdx]).trim() : "";
          const vOdd = unit[1].values && unit[1].values[colIdx] != null ? String(unit[1].values[colIdx]).trim() : "";
          if (colIdx >= 11 && colIdx <= 70) {
            // Schedule columns: include date (even) and technician (odd) if non-empty
            if (vEven) unitVals.add(vEven);
            if (vOdd) unitVals.add(vOdd);
            if (unitVals.size === 0) unitVals.add("");
          } else {
            unitVals.add(vEven);
          }
        } else {
          const v = unit[0].values && unit[0].values[colIdx] != null ? String(unit[0].values[colIdx]).trim() : "";
          unitVals.add(v);
        }

        unitVals.forEach((v) => {
          counts.set(v, (counts.get(v) || 0) + 1);
        });
      }

      const allItems = Array.from(counts.entries())
        .map(([val, count]) => ({ val, count }))
        .sort((a, b) => this._compareCellValues(a.val, b.val));

      const existingFilter = this.columnFilters.get(colIdx);
      const selectedSet = existingFilter
        ? new Set(allItems.filter((it) => existingFilter.has(it.val)).map((it) => it.val))
        : new Set(allItems.map((it) => it.val));

      this.colFilterState = {
        colIdx,
        allItems,
        selectedSet,
      };

      this.cfSortAscBtn.classList.toggle(
        "active",
        !!(this.sortState && this.sortState.colIdx === colIdx && this.sortState.dir === "asc")
      );
      this.cfSortDescBtn.classList.toggle(
        "active",
        !!(this.sortState && this.sortState.colIdx === colIdx && this.sortState.dir === "desc")
      );

      this.cfSearchEl.value = "";
      this._renderColFilterList();

      const rect = anchorEl.getBoundingClientRect();
      this.cfEl.classList.remove("hidden");
      const popW = 286;
      const popH = Math.min(430, this.cfEl.offsetHeight || 380);
      let left = rect.left - popW + rect.width;
      if (left < 10) left = Math.max(10, rect.left);
      if (left + popW > window.innerWidth - 10) {
        left = Math.max(10, window.innerWidth - popW - 10);
      }
      let top = rect.bottom + 4;
      if (top + popH > window.innerHeight - 10) {
        top = Math.max(10, window.innerHeight - popH - 10);
      }
      this.cfEl.style.left = left + "px";
      this.cfEl.style.top = top + "px";

      setTimeout(() => this.cfSearchEl.focus(), 10);
    }

    _getFilteredColFilterItems() {
      const st = this.colFilterState;
      if (!st) return [];
      const q = normalizeText(this.cfSearchEl.value.trim());
      if (!q) return st.allItems;
      return st.allItems.filter((it) => {
        const label = it.val === "" ? "(trống)" : it.val;
        return normalizeText(label).includes(q);
      });
    }

    _renderColFilterList() {
      const st = this.colFilterState;
      if (!st) return;
      const items = this._getFilteredColFilterItems();
      this.cfCountEl.textContent = `${st.selectedSet.size}/${st.allItems.length} giá trị`;

      if (items.length === 0) {
        this.cfListEl.innerHTML = `<div class="popover-empty">Không có giá trị phù hợp</div>`;
        return;
      }

      let html = "";
      const limit = Math.min(items.length, 500);
      for (let i = 0; i < limit; i++) {
        const it = items[i];
        const checked = st.selectedSet.has(it.val) ? "checked" : "";
        const isBlank = it.val === "";
        const label = isBlank ? "(Trống)" : it.val;
        html +=
          `<label class="cf-item">` +
          `<input type="checkbox" data-val="${escapeHtml(it.val)}" ${checked} />` +
          `<span class="cf-item-label${isBlank ? " is-blank" : ""}" title="${escapeHtml(label)}">${escapeHtml(label)}</span>` +
          `<span class="cf-item-cnt">${it.count}</span>` +
          `</label>`;
      }
      if (items.length > limit) {
        html += `<div class="popover-empty">Hiển thị ${limit}/${items.length} — nhập từ khóa để thu hẹp</div>`;
      }
      this.cfListEl.innerHTML = html;

      this.cfListEl.querySelectorAll('input[type="checkbox"]').forEach((cb) => {
        cb.addEventListener("change", () => {
          const val = cb.dataset.val;
          if (cb.checked) st.selectedSet.add(val);
          else st.selectedSet.delete(val);
          this.cfCountEl.textContent = `${st.selectedSet.size}/${st.allItems.length} giá trị`;
        });
      });
    }

    closeColFilterPopover() {
      this.colFilterState = null;
      if (this.cfEl) this.cfEl.classList.add("hidden");
    }

    /* ==========================================================
       CLIPBOARD: COPY CELL & COPY ALL GRID DATA
       ========================================================== */
    _writeClipboard(text) {
      if (navigator.clipboard && navigator.clipboard.writeText) {
        return navigator.clipboard.writeText(text).catch(() => this._fallbackCopy(text));
      }
      return Promise.resolve(this._fallbackCopy(text));
    }

    _fallbackCopy(text) {
      const ta = document.createElement("textarea");
      ta.value = text;
      ta.style.position = "fixed";
      ta.style.top = "-9999px";
      ta.style.left = "-9999px";
      document.body.appendChild(ta);
      ta.select();
      try {
        document.execCommand("copy");
      } catch (_) {}
      ta.remove();
    }

    _copySelectedCell() {
      const bounds = this.getSelectionBounds();
      if (!bounds) return;

      if (!bounds.isMulti) {
        const info = this.getSelectedCellInfo();
        if (!info) return;
        this._writeClipboard(info.value);
        if (this.cb.onToast) {
          this.cb.onToast(`Đã sao chép ô ${info.address}`, "info");
        }
        return;
      }

      const sanitize = (v) =>
        String(v == null ? "" : v)
          .replace(/\r\n/g, " ")
          .replace(/[\r\n\t]/g, " ");

      const lines = [];
      for (let r = bounds.r1; r <= bounds.r2; r++) {
        const rowObj = this.filteredRows[r];
        const vals = (rowObj && rowObj.values) || [];
        const cols = [];
        for (let c = bounds.c1; c <= bounds.c2; c++) {
          cols.push(sanitize(vals[c]));
        }
        lines.push(cols.join("\t"));
      }

      this._writeClipboard(lines.join("\n"));
      const rCount = bounds.r2 - bounds.r1 + 1;
      const cCount = bounds.c2 - bounds.c1 + 1;
      const info = this.getSelectedCellInfo();
      if (this.cb.onToast) {
        this.cb.onToast(
          `Đã sao chép vùng ${info ? info.address : ""} (${rCount} dòng × ${cCount} cột)`,
          "success"
        );
      }
    }

    copyAllData(includeHeaders) {
      const cols = this.headers.length;
      const rows = this.filteredRows;
      if (cols === 0) return;

      const sanitize = (v) =>
        String(v == null ? "" : v)
          .replace(/\r\n/g, " ")
          .replace(/[\r\n\t]/g, " ");

      const lines = [];
      if (includeHeaders !== false) {
        lines.push(this.headers.map(sanitize).join("\t"));
      }
      for (let r = 0; r < rows.length; r++) {
        const vals = rows[r].values || [];
        const rowCells = new Array(cols);
        for (let c = 0; c < cols; c++) {
          rowCells[c] = sanitize(vals[c]);
        }
        lines.push(rowCells.join("\t"));
      }

      const tsv = lines.join("\n");
      this._writeClipboard(tsv);
      if (this.cb.onToast) {
        this.cb.onToast(
          `Đã sao chép toàn bộ ${rows.length} dòng × ${cols} cột (kèm tiêu đề) — dán trực tiếp vào Excel / Google Sheets!`,
          "success"
        );
      }
    }

    _handlePasteText(text) {
      const cleaned = text.replace(/\r\n/g, "\n").replace(/\r/g, "\n");
      const lines = cleaned.endsWith("\n")
        ? cleaned.slice(0, -1).split("\n")
        : cleaned.split("\n");
      const matrix = lines.map((line) => line.split("\t"));

      if (matrix.length === 1 && matrix[0].length === 1) {
        const info = this.getSelectedCellInfo();
        if (info) this._commitValue(info.rowIndex, info.col1Based, matrix[0][0]);
        return;
      }

      const edits = [];
      for (let rOff = 0; rOff < matrix.length; rOff++) {
        const targetFIdx = this.selectedFilteredIdx + rOff;
        if (targetFIdx >= this.filteredRows.length) break;
        const rowObj = this.filteredRows[targetFIdx];
        for (let cOff = 0; cOff < matrix[rOff].length; cOff++) {
          const targetCIdx = this.selectedColIdx + cOff;
          if (targetCIdx >= this.headers.length) break;
          const val = matrix[rOff][cOff];
          while (rowObj.values.length <= targetCIdx) rowObj.values.push("");
          rowObj.values[targetCIdx] = val;
          edits.push({
            row: rowObj.row_index,
            col: targetCIdx + 1,
            value: val,
          });
          this.flashedCells.set(`${rowObj.row_index}_${targetCIdx + 1}`, Date.now() + 950);
        }
      }

      if (edits.length > 0) {
        this.renderViewport();
        if (this.cb.onSelectCell) this.cb.onSelectCell(this.getSelectedCellInfo());
        if (this.cb.onBatchCommitCells) {
          this.cb.onBatchCommitCells(edits);
        }
      }
    }

    applyBackendUpdates(updatedCells, dropdownUpdates) {
      const now = Date.now();
      let changed = false;

      if (Array.isArray(updatedCells)) {
        for (let i = 0; i < updatedCells.length; i++) {
          const u = updatedCells[i];
          if (u.sheet && u.sheet !== this.sheetName) continue;
          const rowObj = this.rowMap.get(u.row);
          if (!rowObj) continue;
          const cIdx = u.col - 1;
          if (cIdx < 0) continue;
          while (rowObj.values.length <= cIdx) rowObj.values.push("");
          rowObj.values[cIdx] = u.value == null ? "" : String(u.value);
          this.flashedCells.set(`${u.row}_${u.col}`, now + 950);
          changed = true;
        }
      }

      if (dropdownUpdates && typeof dropdownUpdates === "object") {
        Object.keys(dropdownUpdates).forEach((k) => {
          this.dropdowns.row_specific[k] = dropdownUpdates[k];
          changed = true;
        });
      }

      if (changed) {
        this.renderViewport();
        if (this.cb.onSelectCell) this.cb.onSelectCell(this.getSelectedCellInfo());
      }
    }

    appendRows(addedRows) {
      if (!Array.isArray(addedRows) || addedRows.length === 0) return;
      for (let i = 0; i < addedRows.length; i++) {
        const r = addedRows[i];
        this.allRows.push(r);
        this.rowMap.set(r.row_index, r);
      }
      this.meta.total_rows = this.allRows.length;
      this.applyFilter(this.searchQuery);
      const lastRow = addedRows[addedRows.length - 1];
      if (lastRow) {
        this.scrollToRealCell(lastRow.row_index, 1);
      }
    }

    _startResize(colIdx, startX, resizerEl) {
      const origW = this.colWidths[colIdx];
      resizerEl.classList.add("resizing");
      const onMove = (ev) => {
        const delta = ev.clientX - startX;
        this.colWidths[colIdx] = Math.max(54, Math.min(520, origW + delta));
        this._recomputeColMetrics();
        this._scheduleRender();
      };
      const onUp = () => {
        resizerEl.classList.remove("resizing");
        document.removeEventListener("mousemove", onMove);
        document.removeEventListener("mouseup", onUp);
      };
      document.addEventListener("mousemove", onMove);
      document.addEventListener("mouseup", onUp);
    }
  }

  ISATS.SpreadsheetGrid = SpreadsheetGrid;
  ISATS.colIndexToLetter = colIndexToLetter;
  ISATS.escapeHtml = escapeHtml;
})(window);
