if ("serviceWorker" in navigator) {
  window.addEventListener("load", function () {
    navigator.serviceWorker.register("/sw.js").catch(function () {});
  });
}

document.addEventListener("DOMContentLoaded", function () {
  document.querySelectorAll("main table").forEach(function (table) {
    const rows = Array.from(table.querySelectorAll("tr"));
    if (rows.length < 2) return;
    const headerRow = rows[0];
    const headers = Array.from(headerRow.children);

    headers.forEach(function (th, colIndex) {
      th.style.cursor = "pointer";
      th.title = "Clic para ordenar";
      th.addEventListener("click", function () {
        const dataRows = Array.from(table.querySelectorAll("tr")).slice(1);
        const asc = th.dataset.sortAsc !== "true";
        headers.forEach(function (h) { delete h.dataset.sortAsc; });
        th.dataset.sortAsc = asc;

        dataRows.sort(function (a, b) {
          const xText = (a.children[colIndex] || {}).innerText || "";
          const yText = (b.children[colIndex] || {}).innerText || "";
          const xNum = parseFloat(xText.replace(/[^0-9.\-]/g, ""));
          const yNum = parseFloat(yText.replace(/[^0-9.\-]/g, ""));
          const bothNumeric = /[0-9]/.test(xText) && /[0-9]/.test(yText) && !isNaN(xNum) && !isNaN(yNum);
          if (bothNumeric) return asc ? xNum - yNum : yNum - xNum;
          return asc ? xText.localeCompare(yText) : yText.localeCompare(xText);
        });
        dataRows.forEach(function (row) { table.appendChild(row); });
      });
    });
  });
});
