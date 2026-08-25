import { createViewState, renderGrid, renderRows, visibleColumns } from "./grid.js";

const state = {
  workbook: null,
  activeSheet: 0,
  views: [],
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
    if (tbody) renderRows(tbody, currentSheet(), currentView());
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
  const payload = await response.json();
  if (!response.ok) {
    showError(payload.error ? payload.error.message : "Could not open that file.");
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
  draw();
}

elements.columnsToggle.addEventListener("click", () => {
  elements.columnsPanel.hidden = !elements.columnsPanel.hidden;
});

elements.exportPdf.addEventListener("click", () => window.print());

const requested = new URLSearchParams(window.location.search).get("file");
if (requested) {
  open(requested);
} else {
  showError("No file requested. Double-click a spreadsheet to open it here.");
}
