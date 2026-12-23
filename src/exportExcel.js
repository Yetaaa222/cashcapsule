import logoUrl from "./logo.png";

const MONEY = ["Amount", "Allocated", "Transferred in", "Transferred out", "Spent", "Balance"];
const BRAND = "FF031538";

// sheets: [{ name, title, header, rows }]
export async function downloadExcel(filename, sheets, symbol) {
  const { default: ExcelJS } = await import("exceljs"); // loaded only when exporting
  const blob = await (await fetch(logoUrl)).blob();
  const { width, height } = await createImageBitmap(blob);
  const wb = new ExcelJS.Workbook();
  const logo = wb.addImage({ buffer: await blob.arrayBuffer(), extension: "png" });

  for (const { name, title, header, rows } of sheets) {
    const ws = wb.addWorksheet(name, { pageSetup: { fitToPage: true, fitToWidth: 1, fitToHeight: 0 } });
    ws.addImage(logo, { tl: { col: 0, row: 0 }, ext: { width: (40 * width) / height, height: 40 } });
    ws.getRow(1).height = 36;
    ws.getCell("A3").value = title;
    ws.getCell("A3").font = { size: 16, bold: true, color: { argb: BRAND } };
    ws.getCell("A4").value = `Generated ${new Date().toLocaleString("en-GB")}`;

    const head = ws.getRow(6);
    head.values = header;
    head.eachCell(c => {
      c.font = { bold: true, color: { argb: "FFFFFFFF" } };
      c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: BRAND } };
    });
    rows.forEach(r => ws.addRow(r));

    header.forEach((h, i) => {
      const column = ws.getColumn(i + 1);
      column.width = Math.max(h.length + 4, ...rows.map(r => String(r[i] ?? "").length + 4), 16);
      if (MONEY.includes(h)) rows.forEach((_, n) => { ws.getCell(7 + n, i + 1).numFmt = `"${symbol}" #,##0.00`; });
    });
  }

  const a = document.createElement("a");
  a.href = URL.createObjectURL(new Blob([await wb.xlsx.writeBuffer()], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
  a.download = `${filename}-${new Date().toLocaleDateString("en-CA")}.xlsx`;
  a.click();
  URL.revokeObjectURL(a.href);
}