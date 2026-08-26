// Pure view logic plus DOM rendering for one worksheet.

export function createViewState(sheet) {
  return {
    sort: { column: null, direction: "asc" },
    filters: sheet.headers.map(() => ""),
    hidden: sheet.headers.map(() => false),
    widths: sheet.headers.map(() => null),
  };
}

export function visibleColumns(view) {
  const columns = [];
  view.hidden.forEach((isHidden, index) => {
    if (!isHidden) columns.push(index);
  });
  return columns;
}

function matchesFilters(row, filters) {
  return filters.every((term, index) => {
    if (!term) return true;
    const cell = row[index];
    const text = cell === null || cell === undefined ? "" : String(cell);
    return text.toLowerCase().includes(term.toLowerCase());
  });
}

function compare(a, b) {
  const aEmpty = a === null || a === undefined;
  const bEmpty = b === null || b === undefined;
  if (aEmpty) return bEmpty ? 0 : 1;
  if (bEmpty) return -1;
  if (typeof a === "number" && typeof b === "number") return a - b;
  return String(a).localeCompare(String(b), undefined, { numeric: true });
}

export function visibleRows(sheet, view) {
  const rows = sheet.rows.filter((row) => matchesFilters(row, view.filters));
  const { column, direction } = view.sort;
  if (column === null) return rows;
  const sorted = rows.slice().sort((a, b) => compare(a[column], b[column]));
  return direction === "desc" ? sorted.reverse() : sorted;
}

export function renderRows(tbody, sheet, view) {
  const columns = visibleColumns(view);
  const fragment = document.createDocumentFragment();
  for (const row of visibleRows(sheet, view)) {
    const tr = document.createElement("tr");
    for (const index of columns) {
      const td = document.createElement("td");
      const value = row[index];
      if (typeof value === "number") td.className = "numeric";
      td.textContent = value === null || value === undefined ? "" : String(value);
      tr.appendChild(td);
    }
    fragment.appendChild(tr);
  }
  tbody.replaceChildren(fragment);
}

export function renderGrid(container, sheet, view, handlers) {
  const columns = visibleColumns(view);
  const table = document.createElement("table");

  const colgroup = document.createElement("colgroup");
  for (const index of columns) {
    const col = document.createElement("col");
    if (view.widths[index]) col.style.width = `${view.widths[index]}px`;
    colgroup.appendChild(col);
  }
  table.appendChild(colgroup);

  const thead = document.createElement("thead");

  const headerRow = document.createElement("tr");
  for (const index of columns) {
    const th = document.createElement("th");
    th.className = "sortable";
    th.dataset.column = String(index);
    const arrow =
      view.sort.column === index
        ? view.sort.direction === "asc"
          ? " ▲"
          : " ▼"
        : "";
    th.textContent = sheet.headers[index] + arrow;
    th.addEventListener("click", () => handlers.onSort(index));
    const resizer = document.createElement("span");
    resizer.className = "resizer";
    resizer.addEventListener("mousedown", (event) =>
      handlers.onResizeStart(event, index, th),
    );
    th.appendChild(resizer);
    headerRow.appendChild(th);
  }
  thead.appendChild(headerRow);

  const filterRow = document.createElement("tr");
  filterRow.className = "filter-row";
  for (const index of columns) {
    const th = document.createElement("th");
    const input = document.createElement("input");
    input.type = "search";
    input.value = view.filters[index];
    input.placeholder = "Filter";
    input.addEventListener("input", () => handlers.onFilter(index, input.value));
    th.appendChild(input);
    filterRow.appendChild(th);
  }
  thead.appendChild(filterRow);
  table.appendChild(thead);

  const tbody = document.createElement("tbody");
  table.appendChild(tbody);
  container.replaceChildren(table);
  renderRows(tbody, sheet, view);
}
