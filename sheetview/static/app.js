import { createViewState, renderGrid, renderRows, visibleColumns } from "./grid.js";

const state = {
  workbook: null,
  activeSheet: 0,
  views: [],
  serverLost: false,
  dirty: false,
};

const elements = {
  filename: document.getElementById("filename"),
  printTitle: document.getElementById("print-title"),
  banner: document.getElementById("banner"),
  tabs: document.getElementById("sheet-tabs"),
  grid: document.getElementById("grid"),
  columnsPanel: document.getElementById("columns-panel"),
  columnsToggle: document.getElementById("columns-toggle"),
  exportPdf: document.getElementById("export-pdf"),
  save: document.getElementById("save"),
};

function showError(message) {
  elements.banner.textContent = message;
  elements.banner.hidden = false;
}

function currentSheet() {
  return state.workbook.sheets[state.activeSheet];
}

function currentView() {
  return state.views[state.activeSheet];
}

const handlers = {
  onSort(index) {
    const view = currentView();
    if (view.sort.column !== index) {
      view.sort = { column: index, direction: "asc" };
    } else if (view.sort.direction === "asc") {
      view.sort = { column: index, direction: "desc" };
    } else {
      view.sort = { column: null, direction: "asc" };
    }
    draw();
  },

  onFilter(index, value) {
    currentView().filters[index] = value;
    const tbody = elements.grid.querySelector("tbody");
    if (tbody) renderRows(tbody, currentSheet(), currentView(), handlers.onEdit);
  },

  onEdit(rowIndex, columnIndex, value) {
    currentSheet().rows[rowIndex][columnIndex] = value;
    markDirty();
  },

  onResizeStart(event, index, th) {
    event.preventDefault();
    event.stopPropagation();
    const startX = event.clientX;
    const startWidth = th.getBoundingClientRect().width;
    const view = currentView();

    function onMove(moveEvent) {
      const width = Math.max(40, startWidth + moveEvent.clientX - startX);
      view.widths[index] = width;
      const position = visibleColumns(view).indexOf(index);
      const col = elements.grid.querySelectorAll("colgroup col")[position];
      if (col) col.style.width = `${width}px`;
    }

    function onUp() {
      window.removeEventListener("mousemove", onMove);
      window.removeEventListener("mouseup", onUp);
    }

    window.addEventListener("mousemove", onMove);
    window.addEventListener("mouseup", onUp);
  },
};

function drawTabs() {
  const fragment = document.createDocumentFragment();
  state.workbook.sheets.forEach((sheet, index) => {
    const tab = document.createElement("button");
    tab.className = "tab";
    tab.type = "button";
    tab.textContent = sheet.name;
    tab.setAttribute("aria-selected", String(index === state.activeSheet));
    tab.addEventListener("click", () => {
      state.activeSheet = index;
      draw();
    });
    fragment.appendChild(tab);
  });
  elements.tabs.replaceChildren(fragment);
  elements.tabs.hidden = state.workbook.sheets.length < 2;
}

function drawColumnsPanel() {
  const sheet = currentSheet();
  const view = currentView();
  const fragment = document.createDocumentFragment();
  sheet.headers.forEach((header, index) => {
    const label = document.createElement("label");
    const checkbox = document.createElement("input");
    checkbox.type = "checkbox";
    checkbox.checked = !view.hidden[index];
    checkbox.addEventListener("change", () => {
      view.hidden[index] = !checkbox.checked;
      draw();
    });
    label.append(checkbox, ` ${header}`);
    fragment.appendChild(label);
  });
  elements.columnsPanel.replaceChildren(fragment);
}

// Page orientation cannot be driven by a media query on column count, so the
// app writes the @page rule itself.
function applyPrintOrientation() {
  const columnCount = visibleColumns(currentView()).length;
  let style = document.getElementById("print-orientation");
  if (!style) {
    style = document.createElement("style");
    style.id = "print-orientation";
    document.head.appendChild(style);
  }
  const orientation = columnCount > 6 ? "landscape" : "portrait";
  style.textContent = `@page { size: ${orientation}; margin: 12mm; }`;
}

function draw() {
  drawTabs();
  drawColumnsPanel();
  renderGrid(elements.grid, currentSheet(), currentView(), handlers);
  applyPrintOrientation();
}

async function open(path) {
  let response;
  try {
    response = await fetch(`/api/open?path=${encodeURIComponent(path)}`);
  } catch (error) {
    showError("Could not reach the SheetView server.");
    return;
  }
  const payload = await readJson(response);
  if (!response.ok || !payload) {
    showError(
      payload && payload.error
        ? payload.error.message
        : `Could not open that file (server answered ${response.status}).`,
    );
    return;
  }
  state.workbook = payload;
  state.activeSheet = 0;
  state.views = payload.sheets.map(createViewState);
  const name = path.split(/[\\/]/).pop();
  elements.filename.textContent = name;
  elements.printTitle.textContent = name;
  document.title = `${name} — SheetView`;
  elements.banner.hidden = true;
  markClean("Save");
  draw();
}

async function readJson(response) {
  // An error page (a 500, a proxy, an older server answering 501) is HTML, not
  // JSON. Without this the parse throws and the caller is left hanging.
  try {
    return await response.json();
  } catch (error) {
    return null;
  }
}

function markDirty() {
  state.dirty = true;
  elements.save.disabled = false;
  elements.save.textContent = "Save •";
}

function markClean(label) {
  state.dirty = false;
  elements.save.disabled = true;
  elements.save.textContent = label;
}

async function save() {
  elements.save.disabled = true;
  elements.save.textContent = "Saving…";

  const body = { ...state.workbook };
  // Legacy .xls cannot be written, so it converts alongside the original.
  if (!state.workbook.writable) {
    body.save_as = state.workbook.path.replace(/\.xls$/i, ".xlsx");
  }

  let response;
  try {
    response = await fetch("/api/save", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(body),
    });
  } catch (error) {
    showError(
      "Could not reach the SheetView server, so nothing was saved. Your edits " +
        "are still here. Double-click the file again to restart the server, " +
        "then press Save.",
    );
    markDirty();
    return;
  }

  const payload = await readJson(response);
  if (!response.ok || !payload || !payload.path) {
    const detail =
      payload && payload.error
        ? payload.error.message
        : `The server answered ${response.status}.`;
    showError(detail + " Nothing was written; your edits are still here.");
    markDirty();
    return;
  }

  const savedTo = payload.path;
  const renamed = savedTo !== state.workbook.path;
  state.workbook.path = savedTo;
  if (renamed) {
    state.workbook.writable = true;
    state.workbook.format = "xlsx";
    const name = savedTo.split(/[\\/]/).pop();
    elements.filename.textContent = name;
    elements.printTitle.textContent = name;
    document.title = `${name} — SheetView`;
    showError("Saved as " + name + ". The original .xls was left unchanged.");
  } else {
    elements.banner.hidden = true;
  }
  markClean("Saved");
}

// The server stops itself once nothing has talked to it for a while. An open
// tab is "in use", so say so periodically — otherwise reading one sheet for
// twenty minutes would kill the server underneath you.
const HEARTBEAT_MS = 60000;

async function heartbeat() {
  if (!state.workbook) return;
  try {
    const response = await fetch("/health", { cache: "no-store" });
    if (!response.ok) throw new Error("unhealthy");
    if (state.serverLost) {
      state.serverLost = false;
      elements.banner.hidden = true;
    }
  } catch (error) {
    if (!state.serverLost) {
      state.serverLost = true;
      showError(
        "SheetView's background server has stopped. What you see here still " +
          "works — sorting, filtering and Export PDF all run in this tab — but " +
          "reloading or opening another file needs it back. Double-click the " +
          "file again to restart it.",
      );
    }
  }
}

setInterval(heartbeat, HEARTBEAT_MS);

// Browsers throttle or freeze timers in hidden tabs, so a backgrounded tab can
// miss heartbeats. Catch up the moment it comes back into view.
document.addEventListener("visibilitychange", () => {
  if (!document.hidden) heartbeat();
});

elements.columnsToggle.addEventListener("click", () => {
  elements.columnsPanel.hidden = !elements.columnsPanel.hidden;
});

elements.exportPdf.addEventListener("click", () => window.print());

elements.save.addEventListener("click", save);

// Ctrl+S is the reflex for anyone who has used a spreadsheet.
window.addEventListener("keydown", (event) => {
  if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === "s") {
    event.preventDefault();
    if (state.dirty) save();
  }
});

window.addEventListener("beforeunload", (event) => {
  if (state.dirty) event.preventDefault();
});

const requested = new URLSearchParams(window.location.search).get("file");
if (requested) {
  open(requested);
} else {
  showError("No file requested. Double-click a spreadsheet to open it here.");
}
