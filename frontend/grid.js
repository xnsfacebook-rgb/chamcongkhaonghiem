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

      this.searchQuery = "";
      this.selectedFilteredIdx = -1;
      this.selectedColIdx = -1; // 0-based

      this.editing = null; // { filteredIdx, colIdx, rowIndex, col1Based, inputEl, origVal }
      this.popoverState = null;

      this._rafPending = false;
      this._resizing = null;

      this._buildShell();
      this._bindEvents();
      this._bindPopoverEvents();
    }

    _buildShell() {
      this.scrollEl.innerHTML = "";
      this.sizerEl = document.createElement("div");
      this.sizerEl.className = "grid-sizer";

      this.headerBarEl = document.createElement("div");
      this.headerBarEl.className = "grid-header-bar";
      this.headerBarEl.style.height = HEADER_H + "px";

      this.cornerEl = document.createElement("div");
      this.cornerEl.className = "grid-corner";
      this.cornerEl.style.width = ROW_NUM_W + "px";
      this.cornerEl.style.height = HEADER_H + "px";
      this.cornerEl.textContent = "#";

      this.headerCellsEl = document.createElement("div");
      this.headerCellsEl.style.position = "absolute";
      this.headerCellsEl.style.top = "0";
      this.headerCellsEl.style.left = ROW_NUM_W + "px";
      this.headerCellsEl.style.height = HEADER_H + "px";

      this.headerBarEl.appendChild(this.cornerEl);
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

      // Mouse down on grid cells / resizers
      this.scrollEl.addEventListener("mousedown", (e) => {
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
          if (this.editing) this.commitInlineEdit();
          const fIdx = parseInt(cellEl.dataset.fidx, 10);
          const cIdx = parseInt(cellEl.dataset.col, 10);
          this.selectCell(fIdx, cIdx, { scrollIntoView: false });
          this.scrollEl.focus({ preventScroll: true });
          return;
        }

        const rowNumEl = e.target.closest(".grid-row-num");
        if (rowNumEl) {
          this.closePopover();
          if (this.editing) this.commitInlineEdit();
          const fIdx = parseInt(rowNumEl.dataset.fidx, 10);
          this.selectCell(fIdx, Math.max(0, this.selectedColIdx), { scrollIntoView: false });
          this.scrollEl.focus({ preventScroll: true });
        }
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
        if (this.selectedFilteredIdx < 0 || this.selectedColIdx < 0) return;

        // Copy / Paste
        if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "c") {
          e.preventDefault();
          this._copySelectedCell();
          return;
        }
        if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "v") {
          // handled by paste event below
          return;
        }

        const maxRow = this.filteredRows.length - 1;
        const maxCol = this.headers.length - 1;

        if (e.key === "ArrowUp") {
          e.preventDefault();
          this.selectCell(Math.max(0, this.selectedFilteredIdx - 1), this.selectedColIdx);
        } else if (e.key === "ArrowDown") {
          e.preventDefault();
          this.selectCell(Math.min(maxRow, this.selectedFilteredIdx + 1), this.selectedColIdx);
        } else if (e.key === "ArrowLeft") {
          e.preventDefault();
          this.selectCell(this.selectedFilteredIdx, Math.max(0, this.selectedColIdx - 1));
        } else if (e.key === "ArrowRight") {
          e.preventDefault();
          this.selectCell(this.selectedFilteredIdx, Math.min(maxCol, this.selectedColIdx + 1));
        } else if (e.key === "Tab") {
          e.preventDefault();
          const nextCol = e.shiftKey
            ? Math.max(0, this.selectedColIdx - 1)
            : Math.min(maxCol, this.selectedColIdx + 1);
          this.selectCell(this.selectedFilteredIdx, nextCol);
        } else if (e.key === "Enter") {
          e.preventDefault();
          this.selectCell(Math.min(maxRow, this.selectedFilteredIdx + 1), this.selectedColIdx);
        } else if (e.key === "F2") {
          e.preventDefault();
          const rowObj = this.filteredRows[this.selectedFilteredIdx];
          if (rowObj && this.getDropdownInfo(rowObj.row_index, this.selectedColIdx + 1)) {
            this.openCellPopover(this.selectedFilteredIdx, this.selectedColIdx);
          } else {
            this.startInlineEdit(this.selectedFilteredIdx, this.selectedColIdx);
          }
        } else if (e.key === "Delete" || e.key === "Backspace") {
          e.preventDefault();
          this._clearSelectedCell();
        } else if (e.key === "Escape") {
          this.closePopover();
        } else if (
          e.key.length === 1 &&
          !e.ctrlKey &&
          !e.metaKey &&
          !e.altKey
        ) {
          e.preventDefault();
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
      this.cancelInlineEdit();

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
      for (let i = 0; i < count; i++) {
        const h = String(this.headers[i] || "");
        let w = 128;
        if (h.length <= 4) w = 84;
        else if (h.length <= 10) w = 118;
        else if (h.length <= 18) w = 152;
        else w = 195;
        // KetQua date/NVKT matrix columns (L..BS -> idx 11..70) compact width
        if (this.meta.paired_mode && i >= 11 && i <= 70) {
          w = 112;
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
      this._updateSizerDimensions();
    }

    _updateSizerDimensions() {
      const totalW = ROW_NUM_W + this.totalColsWidth;
      const bodyH = Math.max(ROW_H, this.filteredRows.length * ROW_H);
      this.sizerEl.style.width = totalW + "px";
      this.sizerEl.style.height = HEADER_H + bodyH + "px";
      this.headerBarEl.style.width = totalW + "px";
      this.headerCellsEl.style.width = this.totalColsWidth + "px";
      this.bodyLayerEl.style.width = totalW + "px";
      this.bodyLayerEl.style.height = bodyH + "px";
    }

    applyFilter(query) {
      this.searchQuery = (query || "").trim();
      if (!this.searchQuery) {
        this.filteredRows = this.allRows.slice();
      } else {
        const needle = normalizeText(this.searchQuery);
        if (this.meta.paired_mode) {
          // Keep pairs together if either row in pair matches
          const matched = [];
          for (let i = 0; i < this.allRows.length; i++) {
            const r = this.allRows[i];
            const next = this.allRows[i + 1];
            const isPair =
              next && r.row_index % 2 === 0 && next.row_index === r.row_index + 1;
            if (isPair) {
              const hit1 = r.values.some((v) => normalizeText(v).includes(needle));
              const hit2 = next.values.some((v) => normalizeText(v).includes(needle));
              if (hit1 || hit2) {
                matched.push(r, next);
              }
              i++;
            } else {
              if (r.values.some((v) => normalizeText(v).includes(needle))) {
                matched.push(r);
              }
            }
          }
          this.filteredRows = matched;
        } else {
          this.filteredRows = this.allRows.filter((r) =>
            r.values.some((v) => normalizeText(v).includes(needle))
          );
        }
      }

      this._updateSizerDimensions();
      if (this.selectedFilteredIdx >= this.filteredRows.length) {
        this.selectedFilteredIdx = this.filteredRows.length > 0 ? 0 : -1;
      }
      this.renderViewport();
      return {
        filtered: this.filteredRows.length,
        total: this.allRows.length,
      };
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

    renderViewport() {
      const totalRows = this.filteredRows.length;
      const totalCols = this.headers.length;

      if (totalCols === 0) {
        this.headerCellsEl.innerHTML = "";
        this.bodyLayerEl.innerHTML = "";
        return;
      }

      const scrollTop = this.scrollEl.scrollTop;
      const scrollLeft = this.scrollEl.scrollLeft;
      const viewH = this.scrollEl.clientHeight || 600;
      const viewW = this.scrollEl.clientWidth || 1000;

      const startRow = Math.max(0, Math.floor(scrollTop / ROW_H) - OVERSCAN_ROWS);
      const endRow = Math.min(
        totalRows - 1,
        Math.ceil((scrollTop + viewH) / ROW_H) + OVERSCAN_ROWS
      );

      const firstCol = this._findFirstVisibleCol(scrollLeft);
      const startCol = Math.max(0, firstCol - OVERSCAN_COLS);
      let endCol = startCol;
      const maxX = scrollLeft + viewW;
      while (endCol < totalCols - 1 && this.colLefts[endCol] < maxX) {
        endCol++;
      }
      endCol = Math.min(totalCols - 1, endCol + OVERSCAN_COLS);

      // 1. Render visible column headers
      let hdrHtml = "";
      for (let c = startCol; c <= endCol; c++) {
        const left = this.colLefts[c];
        const w = this.colWidths[c];
        const activeCls = c === this.selectedColIdx ? " active-col" : "";
        const letter = this.colLetters[c] || colIndexToLetter(c + 1);
        const title = this.headers[c] || "";
        hdrHtml +=
          `<div class="grid-col-header${activeCls}" style="left:${left}px;width:${w}px" title="${escapeHtml(letter + ": " + title)}">` +
          `<span class="col-letter">${escapeHtml(letter)}</span>` +
          `<span class="col-title">${escapeHtml(title)}</span>` +
          `<div class="col-resizer" data-col="${c}"></div>` +
          `</div>`;
      }
      this.headerCellsEl.innerHTML = hdrHtml;

      // 2. Render visible body rows
      const now = Date.now();
      const statusColors = this.dropdowns.status_colors || DEFAULT_STATUS_COLORS;
      const isPhanCong = this.sheetName === "PhanCong";
      const pairedMode = !!this.meta.paired_mode;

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
        const activeRowCls = r === this.selectedFilteredIdx ? " active-row" : "";

        rowsHtml +=
          `<div class="grid-row${pairCls}" style="top:${top}px;height:${ROW_H}px;width:${ROW_NUM_W + this.totalColsWidth}px">` +
          `<div class="grid-row-num${activeRowCls}" data-fidx="${r}" style="width:${ROW_NUM_W}px">${realRow}</div>`;

        const vals = rowObj.values || [];
        for (let c = startCol; c <= endCol; c++) {
          const col1 = c + 1;
          const rawVal = vals[c] == null ? "" : String(vals[c]);
          const left = ROW_NUM_W + this.colLefts[c];
          const w = this.colWidths[c];

          let cls = "grid-cell";
          if (r === this.selectedFilteredIdx && c === this.selectedColIdx) {
            cls += " selected";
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
          rowsHtml +=
            `<div class="${cls}" data-fidx="${r}" data-col="${c}" style="left:${left}px;width:${w}px" title="${escapeHtml(tooltip)}">` +
            inner +
            `</div>`;
        }
        rowsHtml += `</div>`;
      }
      this.bodyLayerEl.innerHTML = rowsHtml;

      // Re-attach inline editor if currently open
      if (this.editing && this.editing.inputEl) {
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

      if (options.scrollIntoView) {
        this._ensureCellVisible(filteredIdx, colIdx);
      }

      this.renderViewport();

      const info = this.getSelectedCellInfo();
      if (this.cb.onSelectCell) this.cb.onSelectCell(info);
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
      return {
        filteredIdx: this.selectedFilteredIdx,
        colIdx: this.selectedColIdx,
        rowIndex: rowObj.row_index,
        col1Based: col1,
        colLetter,
        address: `${colLetter}${rowObj.row_index}`,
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

      const cellLeft = this.colLefts[cIdx];
      const cellRight = cellLeft + this.colWidths[cIdx];
      const viewLeft = this.scrollEl.scrollLeft;
      const viewW = this.scrollEl.clientWidth - ROW_NUM_W;

      if (cellLeft < viewLeft) {
        this.scrollEl.scrollLeft = cellLeft;
      } else if (cellRight > viewLeft + viewW) {
        this.scrollEl.scrollLeft = Math.max(0, cellRight - viewW);
      }
    }

    scrollToRealCell(realRowIndex, col1Based) {
      let fIdx = this.filteredRows.findIndex((r) => r.row_index === realRowIndex);
      if (fIdx === -1 && this.searchQuery) {
        this.applyFilter("");
        fIdx = this.filteredRows.findIndex((r) => r.row_index === realRowIndex);
      }
      if (fIdx === -1) return false;

      const cIdx = Math.max(0, Math.min(this.headers.length - 1, col1Based - 1));
      const targetTop = Math.max(0, fIdx * ROW_H - (this.scrollEl.clientHeight - HEADER_H) / 2);
      const targetLeft = Math.max(
        0,
        this.colLefts[cIdx] - (this.scrollEl.clientWidth - ROW_NUM_W) / 2
      );
      this.scrollEl.scrollTop = targetTop;
      this.scrollEl.scrollLeft = targetLeft;

      this.flashedCells.set(`${realRowIndex}_${col1Based}`, Date.now() + 1400);
      this.selectCell(fIdx, cIdx, { scrollIntoView: false });
      return true;
    }

    startInlineEdit(fIdx, cIdx, initialChar) {
      this.closePopover();
      if (this.editing) this.commitInlineEdit();
      const rowObj = this.filteredRows[fIdx];
      if (!rowObj) return;

      const origVal = rowObj.values[cIdx] == null ? "" : String(rowObj.values[cIdx]);
      const input = document.createElement("input");
      input.type = "text";
      input.className = "inline-editor";
      input.value = initialChar !== undefined ? initialChar : origVal;
      input.style.top = fIdx * ROW_H + "px";
      input.style.left = ROW_NUM_W + this.colLefts[cIdx] + "px";
      input.style.width = Math.max(this.colWidths[cIdx], 120) + "px";
      input.style.height = ROW_H + "px";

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
      const info = this.getSelectedCellInfo();
      if (!info || info.value === "") return;
      this._commitValue(info.rowIndex, info.col1Based, "");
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
      const left = scrollRect.left + ROW_NUM_W + this.colLefts[cIdx] - this.scrollEl.scrollLeft;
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

    _copySelectedCell() {
      const info = this.getSelectedCellInfo();
      if (!info) return;
      if (navigator.clipboard && navigator.clipboard.writeText) {
        navigator.clipboard.writeText(info.value).catch(() => {});
      }
      if (this.cb.onToast) {
        this.cb.onToast(`Đã sao chép ô ${info.address}`, "info");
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
