/* ============================================================
   api.js — Clean wrapper around all /api/* backend endpoints
   ============================================================ */
(function (global) {
  "use strict";

  const ISATS = (global.ISATS = global.ISATS || {});

  async function requestJSON(url, options) {
    const opts = Object.assign({ headers: {} }, options || {});
    if (opts.body && !(opts.body instanceof FormData) && typeof opts.body !== "string") {
      opts.headers["Content-Type"] = "application/json";
      opts.body = JSON.stringify(opts.body);
    }

    const res = await fetch(url, opts);
    let data = null;
    const contentType = res.headers.get("content-type") || "";
    if (contentType.includes("application/json")) {
      data = await res.json();
    } else {
      const text = await res.text();
      data = { detail: text };
    }

    if (!res.ok) {
      const msg =
        (data && (data.detail || data.error || data.message)) ||
        `HTTP ${res.status} (${res.statusText})`;
      const err = new Error(typeof msg === "string" ? msg : JSON.stringify(msg));
      err.status = res.status;
      err.data = data;
      throw err;
    }
    return data;
  }

  async function downloadBinary(url, body, fallbackFilename) {
    const res = await fetch(url, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(body || {}),
    });

    if (!res.ok) {
      let msg = `HTTP ${res.status}`;
      try {
        const errJson = await res.json();
        msg = errJson.detail || errJson.error || errJson.message || msg;
      } catch (_) {
        const txt = await res.text();
        if (txt) msg = txt;
      }
      throw new Error(msg);
    }

    const blob = await res.blob();
    let filename = fallbackFilename || "export.xlsx";
    const disp = res.headers.get("content-disposition") || "";
    const utf8Match = disp.match(/filename\*=UTF-8''([^;]+)/i);
    const asciiMatch = disp.match(/filename="?([^";]+)"?/i);
    if (utf8Match && utf8Match[1]) {
      filename = decodeURIComponent(utf8Match[1]);
    } else if (asciiMatch && asciiMatch[1]) {
      filename = asciiMatch[1];
    }
    if (!filename.toLowerCase().endsWith(".xlsx")) {
      filename += ".xlsx";
    }

    const blobUrl = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = blobUrl;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(blobUrl), 2500);
    return filename;
  }

  ISATS.api = {
    // Config
    getConfig() {
      return requestJSON("/api/config");
    },
    saveConfig(payload) {
      return requestJSON("/api/config", { method: "POST", body: payload });
    },
    uploadCredentialsFile(file) {
      const fd = new FormData();
      fd.append("file", file);
      return requestJSON("/api/config/credentials", { method: "POST", body: fd });
    },
    uploadCredentialsJson(credentialsJson) {
      return requestJSON("/api/config/credentials", {
        method: "POST",
        body: { credentials_json: credentialsJson },
      });
    },
    testConnection() {
      return requestJSON("/api/config/test", { method: "POST" });
    },

    // Sheets
    listSheets() {
      return requestJSON("/api/sheets");
    },
    getSheet(sheetName, refresh) {
      const q = refresh ? "?refresh=true" : "?refresh=false";
      return requestJSON(`/api/sheets/${encodeURIComponent(sheetName)}${q}`);
    },
    updateCell(sheetName, row, col, value) {
      return requestJSON(`/api/sheets/${encodeURIComponent(sheetName)}/cell`, {
        method: "POST",
        body: { row, col, value },
      });
    },
    batchUpdateCells(sheetName, edits) {
      return requestJSON(`/api/sheets/${encodeURIComponent(sheetName)}/cells/batch`, {
        method: "POST",
        body: { edits },
      });
    },
    addRows(sheetName, count) {
      return requestJSON(`/api/sheets/${encodeURIComponent(sheetName)}/rows/add`, {
        method: "POST",
        body: { count: count || 1 },
      });
    },
    deleteRow(sheetName, rowIndex, deletePair) {
      const q = deletePair ? "?delete_pair=true" : "?delete_pair=false";
      return requestJSON(
        `/api/sheets/${encodeURIComponent(sheetName)}/rows/${encodeURIComponent(rowIndex)}${q}`,
        { method: "DELETE" }
      );
    },
    getDropdowns(sheetName) {
      return requestJSON(`/api/dropdowns/${encodeURIComponent(sheetName)}`);
    },

    // Actions
    syncKqPc() {
      return requestJSON("/api/actions/sync-kq-pc", { method: "POST" });
    },
    fillKyBc() {
      return requestJSON("/api/actions/fill-ky-bc", { method: "POST" });
    },

    // Workload
    analyzeWorkload() {
      return requestJSON("/api/workload/analyze");
    },
    applyWorkloadMode(mode) {
      return requestJSON("/api/workload/apply-sheet-highlights", {
        method: "POST",
        body: { mode },
      });
    },

    // Export NV Tiếp Nhận
    getNvExportOptions() {
      return requestJSON("/api/export/nv-tiep-nhan/options");
    },
    previewNvExport(payload) {
      return requestJSON("/api/export/nv-tiep-nhan/preview", {
        method: "POST",
        body: payload,
      });
    },
    downloadNvExport(payload) {
      return downloadBinary(
        "/api/export/nv-tiep-nhan/download",
        payload,
        payload.file_name || "NV_Tiep_Nhan.xlsx"
      );
    },

    // Export Báo Cáo BC
    getBcDefaults() {
      return requestJSON("/api/export/bc/defaults");
    },
    previewBcExport(payload) {
      return requestJSON("/api/export/bc/preview", {
        method: "POST",
        body: payload,
      });
    },
    downloadBcExport(payload) {
      return downloadBinary(
        "/api/export/bc/download",
        payload,
        payload.file_name || "BaoCao_BC.xlsx"
      );
    },
  };
})(window);
