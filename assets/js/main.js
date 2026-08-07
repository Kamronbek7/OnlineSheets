const root = document.documentElement;
const savedTheme = localStorage.getItem("theme");

if (savedTheme) {
  root.dataset.theme = savedTheme;
}

document.querySelectorAll("[data-theme-toggle]").forEach((button) => {
  button.addEventListener("click", () => {
    const next = root.dataset.theme === "dark" ? "light" : "dark";
    root.dataset.theme = next;
    localStorage.setItem("theme", next);
  });
});

document.querySelectorAll("[data-dirty-form]").forEach((form) => {
  const actions = form.querySelector("[data-dirty-actions]");
  if (!actions) {
    return;
  }

  form.querySelectorAll("input, textarea, select").forEach((field) => {
    field.addEventListener("input", () => {
      actions.hidden = false;
    });
  });
});

document.querySelectorAll("[data-sample-builder]").forEach((form) => {
  const countInput = form.querySelector("[data-sample-row-count]");
  const tableBody = form.querySelector("[data-sample-table] tbody");
  if (!countInput || !tableBody) {
    return;
  }

  const columnNames = Array.from(tableBody.querySelectorAll("tr:first-child input")).map((input) => {
    const parts = input.name.split("_");
    return parts[parts.length - 1];
  });

  countInput.addEventListener("input", () => {
    const target = Math.max(1, Number(countInput.value || 1));
    while (tableBody.rows.length < target) {
      const rowIndex = tableBody.rows.length;
      const row = document.createElement("tr");
      columnNames.forEach((columnId) => {
        const cell = document.createElement("td");
        const input = document.createElement("input");
        input.name = `sample_cell_${rowIndex}_${columnId}`;
        input.placeholder = "Namuna";
        cell.appendChild(input);
        row.appendChild(cell);
      });
      tableBody.appendChild(row);
    }
    while (tableBody.rows.length > target) {
      tableBody.deleteRow(tableBody.rows.length - 1);
    }
  });
});
/* Excel-like rectangular cell merging. */
function excelMergeRanges(value) {
  try { return JSON.parse(value || "[]"); } catch (_) { return []; }
}

function excelTableCells(table) {
  return Array.from((table && table.tBodies[0] && table.tBodies[0].rows) || []).flatMap(
    (row, r) => Array.from(row.cells).map((cell, c) => ({ cell, r, c }))
  );
}

function renderMergedCells(table, ranges) {
  const cells = excelTableCells(table);
  cells.forEach(({ cell }) => {
    cell.hidden = false; cell.rowSpan = 1; cell.colSpan = 1;
    cell.classList.remove("merged-cell");
  });
  ranges.forEach(({ r1, c1, r2, c2 }) => {
    const anchor = cells.find((item) => item.r === r1 && item.c === c1);
    if (!anchor) return;
    anchor.cell.rowSpan = r2 - r1 + 1;
    anchor.cell.colSpan = c2 - c1 + 1;
    anchor.cell.classList.add("merged-cell");
    cells.forEach((item) => {
      if (item !== anchor && item.r >= r1 && item.r <= r2 && item.c >= c1 && item.c <= c2) item.cell.hidden = true;
    });
  });
}

document.addEventListener("DOMContentLoaded", () => {
  document.querySelectorAll("[data-merge-view]").forEach((table) =>
    renderMergedCells(table, excelMergeRanges(table.dataset.ranges))
  );
  const toolbar = document.querySelector("[data-merge-toolbar]");
  const table = document.querySelector("[data-merge-table]");
  if (!toolbar || !table) return;
  let ranges = excelMergeRanges(toolbar.dataset.ranges), start = null, end = null, selecting = false;
  const status = toolbar.querySelector("[data-merge-status]");
  const locate = (target) => excelTableCells(table).find(({ cell }) => cell === target.closest("td"));
  const showSelection = () => {
    const cells = excelTableCells(table);
    cells.forEach(({ cell }) => cell.classList.remove("cell-selected"));
    if (!start || !end) return;
    const r1 = Math.min(start.r, end.r), r2 = Math.max(start.r, end.r);
    const c1 = Math.min(start.c, end.c), c2 = Math.max(start.c, end.c);
    cells.forEach(({ cell, r, c }) => {
      if (r >= r1 && r <= r2 && c >= c1 && c <= c2) cell.classList.add("cell-selected");
    });
  };
  table.addEventListener("pointerdown", (event) => {
    const item = locate(event.target); if (!item || item.cell.hidden) return;
    selecting = true; start = end = { r: item.r, c: item.c }; showSelection();
  });
  table.addEventListener("pointerover", (event) => {
    if (!selecting) return; const item = locate(event.target);
    if (item && !item.cell.hidden) { end = { r: item.r, c: item.c }; showSelection(); }
  });
  document.addEventListener("pointerup", () => { selecting = false; });
  const save = async () => {
    status.textContent = "Saqlanmoqda…";
    const response = await fetch(toolbar.dataset.saveUrl, {
      method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ ranges })
    });
    status.textContent = response.ok ? "Saqlandi" : "Saqlashda xato";
  };
  toolbar.querySelector("[data-merge-cells]").addEventListener("click", () => {
    if (!start || !end) { status.textContent = "Avval kataklarni belgilang"; return; }
    const next = { r1: Math.min(start.r,end.r), c1: Math.min(start.c,end.c), r2: Math.max(start.r,end.r), c2: Math.max(start.c,end.c) };
    if (next.r1 === next.r2 && next.c1 === next.c2) return;
    ranges = ranges.filter((x) => x.r2 < next.r1 || x.r1 > next.r2 || x.c2 < next.c1 || x.c1 > next.c2);
    ranges.push(next); renderMergedCells(table, ranges); start = end = null; save();
  });
  toolbar.querySelector("[data-unmerge-cells]").addEventListener("click", () => {
    if (!start || !end) { status.textContent = "Ajratiladigan katakni belgilang"; return; }
    ranges = ranges.filter((x) => end.r < x.r1 || end.r > x.r2 || end.c < x.c1 || end.c > x.c2);
    renderMergedCells(table, ranges); start = end = null; save();
  });
  renderMergedCells(table, ranges);
});
function convertTablesToDivGrids() {
  document.querySelectorAll("table.excel-table:not([data-sample-table])").forEach((table) => {
    const columnCount = Math.max(
      1,
      ...Array.from(table.rows).map((row) =>
        Array.from(row.cells).reduce((total, cell) => total + (cell.colSpan || 1), 0)
      )
    );
    const grid = document.createElement("div");
    grid.className = "excel-grid";
    grid.style.setProperty("--column-count", columnCount);

    const headerRows = table.tHead ? Array.from(table.tHead.rows) : [];
    if (headerRows.length === 2) {
      const topCells = Array.from(headerRows[0].cells);
      const lowerCells = Array.from(headerRows[1].cells);
      let columnPosition = 0;
      topCells.forEach((topCell) => {
        if (topCell.colSpan === 1) {
          const duplicate = lowerCells[columnPosition];
          if (duplicate && duplicate.textContent.trim() === topCell.textContent.trim()) {
            topCell.rowSpan = 2;
            duplicate.remove();
          }
        }
        columnPosition += topCell.colSpan || 1;
      });
    }

    const occupied = [];
    Array.from(table.rows).forEach((row, rowIndex) => {
      occupied[rowIndex] ||= [];
      let columnIndex = 0;
      Array.from(row.cells).forEach((cell) => {
        while (occupied[rowIndex][columnIndex]) columnIndex += 1;
        const columnSpan = cell.colSpan || 1;
        const rowSpan = cell.rowSpan || 1;
        const gridCell = document.createElement("div");
        gridCell.className = `excel-grid-cell ${cell.className || ""}`.trim();
        if (cell.tagName === "TH") gridCell.classList.add("excel-grid-heading");
        gridCell.style.gridColumn = `${columnIndex + 1} / span ${columnSpan}`;
        gridCell.style.gridRow = `${rowIndex + 1} / span ${rowSpan}`;
        while (cell.firstChild) gridCell.appendChild(cell.firstChild);
        grid.appendChild(gridCell);
        for (let r = rowIndex; r < rowIndex + rowSpan; r += 1) {
          occupied[r] ||= [];
          for (let c = columnIndex; c < columnIndex + columnSpan; c += 1) occupied[r][c] = true;
        }
        columnIndex += columnSpan;
      });
    });
    table.replaceWith(grid);
  });
}

document.addEventListener("DOMContentLoaded", convertTablesToDivGrids);
function setupColumnDragBuilder() {
  document.querySelectorAll('textarea[name="columns"]').forEach((textarea) => {
    if (textarea.dataset.dragReady) return;
    textarea.dataset.dragReady = "1";
    textarea.classList.add("column-source-textarea");
    let serial = 0;
    let items = textarea.value.split(/\r?\n/).map((line) => line.trim()).filter(Boolean).map((line) => {
      const parts = line.split(/\s*(?:>|::)\s*/, 2);
      return { id: ++serial, name: (parts[1] || parts[0]).trim(), parent: parts[1] ? parts[0].trim() : "" };
    });

    const builder = document.createElement("div");
    builder.className = "column-drag-builder";
    textarea.before(builder);

    const normalizeGroupOrder = () => {
      const ordered = [];
      const seenGroups = new Set();
      items.forEach((item) => {
        if (!item.parent) {
          ordered.push(item);
          return;
        }
        if (seenGroups.has(item.parent)) return;
        seenGroups.add(item.parent);
        ordered.push(...items.filter((candidate) => candidate.parent === item.parent));
      });
      items = ordered;
    };

    const sync = () => {
      normalizeGroupOrder();
      textarea.value = items.map((item) => item.parent ? `${item.parent} > ${item.name}` : item.name).join("\n");
      textarea.dispatchEvent(new Event("input", { bubbles: true }));
    };

    const render = () => {
      builder.innerHTML = "";
      const hint = document.createElement("p");
      hint.className = "column-drag-hint";
      hint.textContent = "Markaziga tashlash — kichik ustun qiladi. Chap/o‘ng chetiga tashlash — o‘rnini almashtiradi.";
      builder.appendChild(hint);
      const addRow = document.createElement("div");
      addRow.className = "column-add-row";
      const addInput = document.createElement("input");
      addInput.placeholder = "Yangi ustun nomi";
      const addButton = document.createElement("button");
      addButton.type = "button";
      addButton.className = "button secondary";
      addButton.textContent = "+ Ustun";
      const addColumn = () => {
        const name = addInput.value.trim();
        if (!name) return;
        items.push({ id: ++serial, name, parent: "" });
        sync(); render();
      };
      addButton.addEventListener("click", addColumn);
      addInput.addEventListener("keydown", (event) => {
        if (event.key === "Enter") { event.preventDefault(); addColumn(); }
      });
      addRow.append(addInput, addButton);
      builder.appendChild(addRow);
      const canvas = document.createElement("div");
      canvas.className = "column-drag-canvas";
      builder.appendChild(canvas);

      const groups = [...new Set(items.map((item) => item.parent).filter(Boolean))];
      const moveBeside = (dragged, target, after) => {
        items = items.filter((entry) => entry.id !== dragged.id);
        const targetIndex = items.findIndex((entry) => entry.id === target.id);
        items.splice(targetIndex + (after ? 1 : 0), 0, dragged);
      };
      const makeCard = (item) => {
        const card = document.createElement("div");
        card.className = "column-drag-card";
        card.draggable = true;
        card.dataset.id = item.id;
        card.innerHTML = '<span class="drag-handle" aria-hidden="true">⠿</span>';
        const input = document.createElement("input");
        input.value = item.name;
        input.setAttribute("aria-label", "Ustun nomi");
        input.addEventListener("input", () => { item.name = input.value.trim(); sync(); });
        card.appendChild(input);
        card.addEventListener("dragstart", (event) => event.dataTransfer.setData("text/column-id", String(item.id)));
        card.addEventListener("dragover", (event) => { event.preventDefault(); card.classList.add("drag-over"); });
        card.addEventListener("dragleave", () => card.classList.remove("drag-over"));
        card.addEventListener("drop", (event) => {
          event.preventDefault(); event.stopPropagation(); card.classList.remove("drag-over");
          const dragged = items.find((entry) => entry.id === Number(event.dataTransfer.getData("text/column-id")));
          if (!dragged || dragged.id === item.id) return;
          const bounds = card.getBoundingClientRect();
          const horizontalPosition = (event.clientX - bounds.left) / bounds.width;
          const sameLevel = dragged.parent === item.parent;
          if (sameLevel && (item.parent || horizontalPosition < .28 || horizontalPosition > .72)) {
            moveBeside(dragged, item, horizontalPosition >= .5);
            sync(); render();
            return;
          }
          const parentName = item.parent || item.name;
          dragged.parent = parentName;
          if (!item.parent) items = items.filter((entry) => entry.id !== item.id);
          sync(); render();
        });
        return card;
      };

      items.filter((item) => !item.parent).forEach((item) => {
        const card = makeCard(item);
        card.style.order = items.indexOf(item);
        canvas.appendChild(card);
      });
      groups.forEach((groupName) => {
        const group = document.createElement("section");
        group.className = "column-drag-group";
        group.style.order = items.findIndex((item) => item.parent === groupName);
        group.innerHTML = `<strong>${groupName}</strong>`;
        group.addEventListener("dragover", (event) => { event.preventDefault(); group.classList.add("drag-over"); });
        group.addEventListener("dragleave", () => group.classList.remove("drag-over"));
        group.addEventListener("drop", (event) => {
          event.preventDefault(); group.classList.remove("drag-over");
          const dragged = items.find((entry) => entry.id === Number(event.dataTransfer.getData("text/column-id")));
          if (!dragged) return;
          const groupItems = items.filter((entry) => entry.parent === groupName);
          const bounds = group.getBoundingClientRect();
          const horizontalPosition = (event.clientX - bounds.left) / bounds.width;
          if (!dragged.parent && groupItems.length && (horizontalPosition < .22 || horizontalPosition > .78)) {
            moveBeside(
              dragged,
              horizontalPosition < .5 ? groupItems[0] : groupItems[groupItems.length - 1],
              horizontalPosition >= .5
            );
          } else {
            dragged.parent = groupName;
          }
          sync(); render();
        });
        const children = document.createElement("div");
        children.className = "column-drag-children";
        items.filter((item) => item.parent === groupName).forEach((item) => children.appendChild(makeCard(item)));
        group.appendChild(children); canvas.appendChild(group);
      });

      // Add top-level insertion slots before, between and after standalone
      // columns/groups. Dropping here always keeps the dragged column standalone.
      const topLevelEntries = [];
      const topLevelGroups = new Set();
      items.forEach((item, index) => {
        if (!item.parent) {
          topLevelEntries.push({ index, order: index });
        } else if (!topLevelGroups.has(item.parent)) {
          topLevelGroups.add(item.parent);
          topLevelEntries.push({ index, order: index });
        }
      });
      const addTopLevelSlot = (insertIndex, order) => {
        const slot = document.createElement("div");
        slot.className = "column-position-drop";
        slot.style.order = order;
        slot.title = "Yakka ustunni shu joyga qo‘yish";
        slot.addEventListener("dragover", (event) => {
          event.preventDefault();
          slot.classList.add("drag-over");
        });
        slot.addEventListener("dragleave", () => slot.classList.remove("drag-over"));
        slot.addEventListener("drop", (event) => {
          event.preventDefault();
          event.stopPropagation();
          slot.classList.remove("drag-over");
          const draggedId = Number(event.dataTransfer.getData("text/column-id"));
          const dragged = items.find((entry) => entry.id === draggedId);
          if (!dragged) return;
          const oldIndex = items.findIndex((entry) => entry.id === draggedId);
          items.splice(oldIndex, 1);
          const adjustedIndex = oldIndex < insertIndex ? insertIndex - 1 : insertIndex;
          dragged.parent = "";
          items.splice(Math.max(0, adjustedIndex), 0, dragged);
          sync();
          render();
        });
        canvas.appendChild(slot);
      };
      if (topLevelEntries.length) {
        addTopLevelSlot(topLevelEntries[0].index, topLevelEntries[0].order - .5);
        topLevelEntries.forEach((entry, index) => {
          const next = topLevelEntries[index + 1];
          const insertIndex = next ? next.index : items.length;
          addTopLevelSlot(insertIndex, entry.order + .5);
        });
      }

      const rootDrop = document.createElement("div");
      rootDrop.className = "column-root-drop";
      rootDrop.textContent = "Bu yerga tashlash — yakka ustun qilish";
      rootDrop.addEventListener("dragover", (event) => event.preventDefault());
      rootDrop.addEventListener("drop", (event) => {
        event.preventDefault();
        const dragged = items.find((entry) => entry.id === Number(event.dataTransfer.getData("text/column-id")));
        if (dragged) { dragged.parent = ""; sync(); render(); }
      });
      builder.appendChild(rootDrop);
    };
    render(); sync();
  });
}

document.addEventListener("DOMContentLoaded", setupColumnDragBuilder);
