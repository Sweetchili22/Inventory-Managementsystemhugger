// Professional Excel reports for Hugger Tailoring '76 (uses ExcelJS, loaded in app.html).
// One function, addReportSheet(), writes a branded sheet:
//   letterhead with logo → title band with reference no. → client details → summary tiles →
//   data table with totals → notes and signature lines. Print-ready on A4.
"use strict";
window.HuggerExcel = (() => {
  // Business details printed on every report (from the website's contact page).
  const BUSINESS = {
    name: "Hugger Tailoring '76",
    tagline: "Uniforms & Custom Tailoring  ·  Est. 1976",
    address: "Roxas Avenue, Poblacion, Kalibo, Aklan",
    phone: "0930 265 2682",
    email: "hello@hugger76.com"
  };
  const LOCALE = "en-PH";

  // Brand colours (black, dirty white, light grey) and number formats.
  const XL = {
    ink: "FF141414", text: "FF2B2B29", muted: "FF6B6A65", line: "FFD9D7D0", band: "FFF3F2EE", tile: "FFF6F5F1",
    total: "FFEAE8E2", white: "FFFFFFFF", alert: "FFB3261E",
    font: "Arial",
    peso: '"₱"#,##0.00;[Red]-"₱"#,##0.00', int: "#,##0", num: "General", date: "dd mmm yyyy, h:mm AM/PM"
  };

  const CODES = { Materials: "MAT", Clients: "CLI", People: "PPL", "Walk-ins": "WLK", Sales: "SAL", "Sales analysis": "ANL", Activity: "ACT" };
  const pad = (n) => String(n).padStart(2, "0");
  const referenceFor = (name, at) =>
    `HT76-${CODES[name] || "RPT"}-${at.getFullYear()}${pad(at.getMonth() + 1)}${pad(at.getDate())}-${pad(at.getHours())}${pad(at.getMinutes())}`;

  // Split columns 1..width into `count` groups of neighbouring columns, balanced by total width.
  function splitColumns(columns, count) {
    const total = columns.reduce((sum, c) => sum + c.width, 0);
    const groups = [];
    let start = 1, acc = 0;
    for (let g = 1; g <= count; g += 1) {
      const remainingGroups = count - g;
      let end = start;
      acc += columns[start - 1].width;
      while (end < columns.length - remainingGroups && acc + columns[end].width / 2 <= (total * g) / count) {
        end += 1;
        acc += columns[end - 1].width;
      }
      if (g === count) end = columns.length;
      groups.push([start, end]);
      start = end + 1;
    }
    return groups;
  }

  // The letterhead (logo, name, tagline, contact) drawn as one sharp image in the brand fonts,
  // so it looks the same in Excel, Google Sheets and LibreOffice. Returns base64 PNG, or null.
  const LETTERHEAD = { width: 520, height: 78 };
  async function letterheadImage(logoBase64) {
    try {
      const scale = 3;
      const canvas = document.createElement("canvas");
      canvas.width = LETTERHEAD.width * scale;
      canvas.height = LETTERHEAD.height * scale;
      const ctx = canvas.getContext("2d");
      ctx.scale(scale, scale);
      ctx.fillStyle = "#ffffff";
      ctx.fillRect(0, 0, LETTERHEAD.width, LETTERHEAD.height);
      const upTo = (promise, ms) => Promise.race([promise, new Promise((resolve) => setTimeout(resolve, ms))]);
      try { await upTo(Promise.all(["700 30px Oswald", "500 11px 'Plus Jakarta Sans'", "600 11px 'Plus Jakarta Sans'"].map((f) => document.fonts.load(f))), 2500); } catch {}
      let x = 0;
      if (logoBase64) {
        const img = new Image();
        const loaded = new Promise((resolve) => { img.onload = () => resolve(true); img.onerror = () => resolve(false); });
        img.src = `data:image/jpeg;base64,${logoBase64}`;
        if (await upTo(loaded, 2500)) {
          ctx.drawImage(img, 2, 5, 68, 68);
          x = 84;
        }
      }
      ctx.fillStyle = "#141414";
      ctx.fillRect(x, 8, 3, 62); // brand rule beside the name
      x += 14;
      ctx.textBaseline = "alphabetic";
      ctx.fillStyle = "#141414";
      ctx.font = "700 30px Oswald, 'Arial Narrow', Arial, sans-serif";
      ctx.fillText(BUSINESS.name.toUpperCase().replace("'", "’"), x, 37);
      ctx.fillStyle = "#4a4945";
      ctx.font = "600 11px 'Plus Jakarta Sans', Arial, sans-serif";
      ctx.fillText(BUSINESS.tagline.toUpperCase(), x + 1, 54);
      ctx.fillStyle = "#6b6a65";
      ctx.font = "500 10.5px 'Plus Jakarta Sans', Arial, sans-serif";
      ctx.fillText([BUSINESS.address, BUSINESS.phone, BUSINESS.email].filter(Boolean).join("   •   "), x + 1, 69);
      return canvas.toDataURL("image/png").split(",")[1];
    } catch (error) {
      console.warn("Letterhead image not made; using text letterhead.", error);
      return null;
    }
  }

  // Adds the shared images to a workbook once: { letterheadId, logoId }.
  async function brandImages(workbook, logoBase64) {
    const letterhead = await letterheadImage(logoBase64);
    return {
      letterheadId: letterhead ? workbook.addImage({ base64: letterhead, extension: "png" }) : null,
      logoId: !letterhead && logoBase64 ? workbook.addImage({ base64: logoBase64, extension: "jpeg" }) : null
    };
  }

  function addReportSheet(workbook, images, spec) {
    const { letterheadId = null, logoId = null } = typeof images === "object" && images !== null ? images : { logoId: images ?? null };
    const { name, title, filterNote, details, figures = [], columns, rows, totals, notes = [] } = spec;
    const width = columns.length;
    const now = new Date();
    const reference = referenceFor(name, now);
    const printed = now.toLocaleString(LOCALE, { dateStyle: "medium", timeStyle: "short" });
    const totalWidth = columns.reduce((sum, c) => sum + c.width, 0);

    const sheet = workbook.addWorksheet(name, {
      properties: { tabColor: { argb: XL.ink }, defaultRowHeight: 18 },
      views: [{ showGridLines: false }],
      pageSetup: {
        paperSize: 9, orientation: totalWidth > 110 ? "landscape" : "portrait",
        fitToPage: true, fitToWidth: 1, fitToHeight: 0, horizontalCentered: true,
        margins: { left: 0.5, right: 0.5, top: 0.6, bottom: 0.7, header: 0.3, footer: 0.3 }
      },
      headerFooter: {
        differentFirst: true,
        firstFooter: `&L&7&"Arial"${BUSINESS.name}  ·  Ref. ${reference}&R&7&"Arial"Page &P of &N`,
        oddHeader: `&L&8&"Arial,Bold"${BUSINESS.name.toUpperCase()}&R&8&"Arial"${title}`,
        oddFooter: `&L&7&"Arial"${BUSINESS.name}  ·  Ref. ${reference}&R&7&"Arial"Page &P of &N`
      }
    });
    sheet.columns = columns.map((column) => ({ width: column.width }));

    const font = (extra = {}) => ({ name: XL.font, size: 10, color: { argb: XL.text }, ...extra });
    const fill = (argb) => ({ type: "pattern", pattern: "solid", fgColor: { argb } });
    const thin = (argb = XL.line) => ({ style: "thin", color: { argb } });
    const align = (column) => column.align || (column.format && column.format !== XL.date ? "right" : "left");
    const merge = (row, from, to) => { if (to > from) sheet.mergeCells(row, from, row, to); return sheet.getCell(row, from); };
    let r = 1;

    // ---- Letterhead: logo, business name, tagline, contact details ----
    sheet.getRow(1).height = 6;
    for (let c = 1; c <= width; c += 1) sheet.getCell(1, c).fill = fill(XL.ink);   // thin brand bar
    sheet.getRow(2).height = 8;
    [22, 19, 19].forEach((height, i) => { sheet.getRow(3 + i).height = height; });
    if (letterheadId !== null) {
      // Image letterhead, scaled down if the table is narrower than the letterhead.
      const tablePx = columns.reduce((sum, c) => sum + c.width * 7 + 5, 0);
      const k = Math.min(1, (tablePx - 8) / LETTERHEAD.width);
      sheet.addImage(letterheadId, { tl: { col: 0.04, row: 2.15 }, ext: { width: LETTERHEAD.width * k, height: LETTERHEAD.height * k }, editAs: "oneCell" });
    } else {
      // Text letterhead (fallback): logo in the first column, details beside it.
      if (logoId !== null) sheet.addImage(logoId, { tl: { col: 0.06, row: 2.05 }, ext: { width: 60, height: 60 }, editAs: "oneCell" });
      const startCol = logoId !== null && width > 1 ? 2 : 1;
      const letter = (row, value, f) => {
        const cell = merge(row, startCol, width);
        cell.value = value;
        cell.font = font(f);
        cell.alignment = { vertical: "middle", horizontal: "left", indent: 1 };
      };
      letter(3, BUSINESS.name.toUpperCase(), { size: 17, bold: true, color: { argb: XL.ink } });
      letter(4, BUSINESS.tagline, { size: 9, color: { argb: XL.muted } });
      letter(5, [BUSINESS.address, BUSINESS.phone, BUSINESS.email].filter(Boolean).join("   |   "), { size: 9, color: { argb: XL.muted } });
    }
    sheet.getRow(6).height = 10;
    for (let c = 1; c <= width; c += 1) sheet.getCell(6, c).border = { bottom: { style: "medium", color: { argb: XL.ink } } };
    r = 8;

    // ---- Title band: report title (left) and date (right), then reference and filters ----
    sheet.getRow(r).height = 30;
    const dateSpan = width >= 4 ? 2 : 1;
    const titleCell = merge(r, 1, width - dateSpan);
    titleCell.value = title.toUpperCase();
    titleCell.font = font({ size: 13, bold: true, color: { argb: XL.white } });
    titleCell.alignment = { vertical: "middle", horizontal: "left", indent: 1 };
    const dateCell = merge(r, width - dateSpan + 1, width);
    dateCell.value = now.toLocaleDateString(LOCALE, { day: "2-digit", month: "short", year: "numeric" });
    dateCell.font = font({ size: 10, bold: true, color: { argb: XL.white } });
    dateCell.alignment = { vertical: "middle", horizontal: "right", indent: 1 };
    for (let c = 1; c <= width; c += 1) sheet.getCell(r, c).fill = fill(XL.ink);
    r += 1;
    sheet.getRow(r).height = 20;
    const meta = merge(r, 1, width);
    meta.value = [`Reference no.: ${reference}`, `Prepared: ${printed}`, filterNote || "All records"].join("     ·     ");
    meta.font = font({ size: 8.5, color: { argb: XL.muted } });
    meta.alignment = { vertical: "middle", horizontal: "left", indent: 1 };
    for (let c = 1; c <= width; c += 1) sheet.getCell(r, c).fill = fill(XL.band);
    r += 2;

    const sectionHeading = (text) => {
      const cell = merge(r, 1, width);
      cell.value = text;
      cell.font = font({ size: 9, bold: true, color: { argb: XL.ink } });
      cell.alignment = { vertical: "bottom" };
      for (let c = 1; c <= width; c += 1) sheet.getCell(r, c).border = { bottom: thin(XL.ink) };
      sheet.getRow(r).height = 18;
      r += 1;
    };

    // ---- Client details (client reports only): label | value ----
    if (details?.length) {
      sectionHeading("CLIENT DETAILS");
      details.forEach(([label, value], index) => {
        const labelCell = sheet.getCell(r, 1);
        labelCell.value = label;
        labelCell.font = font({ size: 9, bold: true, color: { argb: XL.muted } });
        labelCell.alignment = { vertical: "top", indent: 1 };
        const valueCell = merge(r, 2, width);
        valueCell.value = value;
        valueCell.font = font({ size: index === 0 ? 11 : 10, bold: index === 0 });
        valueCell.alignment = { vertical: "top", wrapText: true, indent: 1 };
        for (let c = 1; c <= width; c += 1) sheet.getCell(r, c).border = { bottom: thin() };
        const valueWidth = totalWidth - columns[0].width;
        sheet.getRow(r).height = Math.max(18, Math.ceil(String(value).length / Math.max(20, valueWidth * 0.95)) * 14 + 5);
        r += 1;
      });
      r += 1;
    }

    // ---- Summary tiles: label on top, figure below ----
    if (figures.length) {
      sectionHeading("SUMMARY");
      r += 0;
      const perRow = Math.min(figures.length, Math.max(1, Math.floor(width / 2)) || 1, width);
      for (let i = 0; i < figures.length; i += perRow) {
        const chunk = figures.slice(i, i + perRow);
        const groups = splitColumns(columns, chunk.length);
        sheet.getRow(r).height = 20;
        sheet.getRow(r + 1).height = 28;
        chunk.forEach(([label, value, format], index) => {
          const [from, to] = groups[index];
          const top = merge(r, from, to);
          top.value = String(label).toUpperCase();
          top.font = font({ size: 7.5, bold: true, color: { argb: XL.muted } });
          top.alignment = { vertical: "bottom", horizontal: "left", indent: 1 };
          const bottom = merge(r + 1, from, to);
          bottom.value = value;
          bottom.numFmt = format || "General";
          bottom.font = font({ size: 14, bold: true, color: { argb: XL.ink } });
          bottom.alignment = { vertical: "middle", horizontal: "left", indent: 1, shrinkToFit: true };
          for (let c = from; c <= to; c += 1) {
            for (const row of [r, r + 1]) {
              const cell = sheet.getCell(row, c);
              cell.fill = fill(XL.tile);
              cell.border = {
                top: row === r ? { style: "medium", color: { argb: XL.ink } } : undefined,
                right: c === to && index < chunk.length - 1 ? { style: "thick", color: { argb: XL.white } } : undefined
              };
            }
          }
        });
        r += 3;
      }
    }

    // ---- Data table ----
    sectionHeading("DETAILS");
    r += 0;
    const headerRow = r;
    columns.forEach((column, index) => {
      const cell = sheet.getCell(r, index + 1);
      cell.value = column.header.toUpperCase();
      cell.font = font({ size: 8.5, bold: true, color: { argb: XL.white } });
      cell.fill = fill(XL.ink);
      cell.alignment = { vertical: "middle", horizontal: align(column), wrapText: true, indent: align(column) === "left" ? 1 : 0 };
      cell.border = { right: index < width - 1 ? thin("FF3A3A38") : undefined };
    });
    sheet.getRow(r).height = 30;
    r += 1;

    rows.forEach((values, rowIndex) => {
      values.forEach((value, index) => {
        const column = columns[index];
        const cell = sheet.getCell(r, index + 1);
        cell.value = value === "" || value === undefined ? null : value;
        cell.numFmt = column.format || "General";
        cell.font = font({ bold: Boolean(column.bold) });
        cell.alignment = { vertical: "middle", horizontal: align(column), wrapText: Boolean(column.wrap), indent: align(column) === "left" ? 1 : 0 };
        cell.border = { bottom: thin(), left: index === 0 ? thin() : undefined, right: index === width - 1 ? thin() : undefined };
        if (rowIndex % 2) cell.fill = fill(XL.band);
        if (column.flag && column.flag(value)) cell.font = font({ bold: true, color: { argb: XL.alert } });
      });
      // Generated files don't auto-grow wrapped rows, so size them here.
      const lines = Math.max(1, ...values.map((value, index) => columns[index].wrap && value
        ? Math.ceil(String(value).length / Math.max(6, columns[index].width - 3)) : 1));
      sheet.getRow(r).height = Math.max(21, lines * 13 + 8);
      r += 1;
    });
    if (!rows.length) {
      const cell = merge(r, 1, width);
      cell.value = "No records to show for this report.";
      cell.font = font({ italic: true, color: { argb: XL.muted } });
      cell.alignment = { vertical: "middle", horizontal: "center" };
      for (let c = 1; c <= width; c += 1) sheet.getCell(r, c).border = { bottom: thin(), left: c === 1 ? thin() : undefined, right: c === width ? thin() : undefined };
      sheet.getRow(r).height = 28;
      r += 1;
    }

    if (totals && rows.length) {
      totals.forEach((value, index) => {
        const cell = sheet.getCell(r, index + 1);
        cell.value = index === 0 ? "TOTAL" : value === "" ? null : value;
        cell.numFmt = columns[index].format || "General";
        cell.font = font({ bold: true, color: { argb: XL.ink } });
        cell.fill = fill(XL.total);
        cell.alignment = { vertical: "middle", horizontal: index === 0 ? "left" : align(columns[index]), indent: index === 0 || align(columns[index]) === "left" ? 1 : 0 };
        cell.border = { top: { style: "medium", color: { argb: XL.ink } }, bottom: { style: "double", color: { argb: XL.ink } } };
      });
      sheet.getRow(r).height = 24;
      r += 1;
    }
    const lastTableRow = r - 1;

    // ---- Notes ----
    r += 1;
    const hasMoney = columns.some((c) => c.format === XL.peso) || figures.some(([, , format]) => format === XL.peso);
    const allNotes = [...notes, ...(hasMoney ? ["Amounts are in Philippine pesos (₱)."] : []), `Generated from the ${BUSINESS.name} workroom system on ${printed}.`];
    allNotes.forEach((text, index) => {
      const cell = merge(r, 1, width);
      cell.value = index === 0 ? `Notes:  ${text}` : `            ${text}`;
      cell.font = font({ size: 8, italic: index > 0 || !notes.length, color: { argb: XL.muted } });
      r += 1;
    });

    // ---- Signature lines: Prepared by / Checked by / Approved by ----
    r += 2;
    const labels = width >= 6 ? ["Prepared by", "Checked by", "Approved by"] : ["Prepared by", "Approved by"];
    const groups = splitColumns(columns, labels.length);
    for (let i = 0; i < groups.length - 1; i += 1) {   // leave a gap between neighbouring lines
      if (groups[i][1] + 1 !== groups[i + 1][0]) continue;
      if (groups[i][1] > groups[i][0]) groups[i][1] -= 1;
      else if (groups[i + 1][1] > groups[i + 1][0]) groups[i + 1][0] += 1;
    }
    sheet.getRow(r).height = 26;
    groups.forEach(([from, to], i) => {
      merge(r, from, to);
      for (let c = from; c <= to; c += 1) sheet.getCell(r, c).border = { bottom: thin(XL.ink) };
      const label = merge(r + 1, from, to);
      label.value = labels[i];
      label.font = font({ size: 8, bold: true, color: { argb: XL.ink } });
      label.alignment = { horizontal: "center" };
      const sub = merge(r + 2, from, to);
      sub.value = "Signature over printed name / date";
      sub.font = font({ size: 7, color: { argb: XL.muted } });
      sub.alignment = { horizontal: "center" };
    });
    r += 3;

    // ---- Sheet behaviour: frozen header, filters, print area and repeated header row ----
    sheet.views = [headerRow <= 22
      ? { state: "frozen", ySplit: headerRow, topLeftCell: `A${headerRow + 1}`, showGridLines: false }
      : { showGridLines: false }];
    if (rows.length) sheet.autoFilter = { from: { row: headerRow, column: 1 }, to: { row: lastTableRow - (totals ? 1 : 0), column: width } };
    sheet.pageSetup.printTitlesRow = `${headerRow}:${headerRow}`;
    sheet.pageSetup.printArea = `A1:${sheet.getColumn(width).letter}${r}`;
    return sheet;
  }

  // ---- Amount in words (Philippine invoices): 85,000.50 → "Eighty-five thousand pesos and 50/100 only" ----
  const ONES = ["", "one", "two", "three", "four", "five", "six", "seven", "eight", "nine", "ten", "eleven", "twelve",
    "thirteen", "fourteen", "fifteen", "sixteen", "seventeen", "eighteen", "nineteen"];
  const TENS = ["", "", "twenty", "thirty", "forty", "fifty", "sixty", "seventy", "eighty", "ninety"];
  function wordsBelowThousand(n) {
    const parts = [];
    if (n >= 100) { parts.push(`${ONES[Math.floor(n / 100)]} hundred`); n %= 100; }
    if (n >= 20) { parts.push(TENS[Math.floor(n / 10)] + (n % 10 ? `-${ONES[n % 10]}` : "")); }
    else if (n > 0) parts.push(ONES[n]);
    return parts.join(" ");
  }
  function amountInWords(amount) {
    const centavos = Math.round(amount * 100) % 100;
    let pesos = Math.floor(Math.round(amount * 100) / 100);
    if (pesos === 0 && centavos === 0) return "Zero pesos only";
    const scales = ["", " thousand", " million", " billion"];
    const chunks = [];
    for (let i = 0; pesos > 0; i += 1, pesos = Math.floor(pesos / 1000)) {
      const chunk = pesos % 1000;
      if (chunk) chunks.unshift(wordsBelowThousand(chunk) + scales[i]);
    }
    const text = `${chunks.join(" ") || "zero"} ${chunks.join(" ") === "one" ? "peso" : "pesos"}${centavos ? ` and ${String(centavos).padStart(2, "0")}/100` : ""} only`;
    return text.charAt(0).toUpperCase() + text.slice(1);
  }

  // ---- Invoice sheet: one client, what they owe, and how to pay ----
  // invoice = { number, date, client: {name, contact, address, phone, email},
  //             items: [{ description, detail, qty, unit, price }]   (project lines; may be empty),
  //             people: [{ name, detail, due, paid }]                    (each person's order and payments),
  //             clientPaid, notes }
  // Subtotal = the items, or (no items) what the people owe. Payments = clientPaid + what the people paid.
  function addInvoiceSheet(workbook, images, invoice) {
    const { letterheadId = null, logoId = null } = images || {};
    const columns = [{ width: 5 }, { width: 44 }, { width: 9 }, { width: 8 }, { width: 15 }, { width: 18 }];
    const W = columns.length;
    const sheet = workbook.addWorksheet("Invoice", {
      properties: { tabColor: { argb: XL.ink }, defaultRowHeight: 18 },
      views: [{ showGridLines: false }],
      pageSetup: { paperSize: 9, orientation: "portrait", fitToPage: true, fitToWidth: 1, fitToHeight: 0, horizontalCentered: true,
        margins: { left: 0.5, right: 0.5, top: 0.5, bottom: 0.6, header: 0.3, footer: 0.3 } },
      headerFooter: { oddFooter: `&L&7&"Arial"${BUSINESS.name}  ·  Invoice ${invoice.number}&R&7&"Arial"Page &P of &N` }
    });
    sheet.columns = columns;
    const font = (extra = {}) => ({ name: XL.font, size: 10, color: { argb: XL.text }, ...extra });
    const fill = (argb) => ({ type: "pattern", pattern: "solid", fgColor: { argb } });
    const thin = (argb = XL.line) => ({ style: "thin", color: { argb } });
    const merge = (row, from, to) => { if (to > from) sheet.mergeCells(row, from, row, to); return sheet.getCell(row, from); };
    const put = (row, from, to, value, f = {}, alignment = {}, extra = {}) => {
      const cell = merge(row, from, to);
      cell.value = value;
      cell.font = font(f);
      cell.alignment = { vertical: "middle", ...alignment };
      Object.assign(cell, extra);
      return cell;
    };
    const dateText = (d) => d.toLocaleDateString(LOCALE, { day: "2-digit", month: "long", year: "numeric" });

    // Letterhead (left) and INVOICE title (right)
    sheet.getRow(1).height = 6;
    for (let c = 1; c <= W; c += 1) sheet.getCell(1, c).fill = fill(XL.ink);
    sheet.getRow(2).height = 8;
    [30, 18, 18].forEach((h, i) => { sheet.getRow(3 + i).height = h; });
    if (letterheadId !== null) {
      sheet.addImage(letterheadId, { tl: { col: 0.04, row: 2.15 }, ext: { width: LETTERHEAD.width * 0.84, height: LETTERHEAD.height * 0.84 }, editAs: "oneCell" });
    } else {
      if (logoId !== null) sheet.addImage(logoId, { tl: { col: 0.05, row: 2.1 }, ext: { width: 34, height: 34 }, editAs: "oneCell" });
      put(3, 2, 4, BUSINESS.name.toUpperCase(), { size: 15, bold: true, color: { argb: XL.ink } }, { indent: 1 });
      put(4, 2, 4, BUSINESS.tagline, { size: 8.5, color: { argb: XL.muted } }, { indent: 1 });
      put(5, 1, 4, [BUSINESS.address, BUSINESS.phone, BUSINESS.email].filter(Boolean).join("  |  "), { size: 8.5, color: { argb: XL.muted } });
    }
    put(3, 5, 6, "INVOICE", { size: 24, bold: true, color: { argb: XL.ink } }, { horizontal: "right" });
    put(4, 5, 6, `No. ${invoice.number}`, { size: 9.5, bold: true, color: { argb: XL.ink } }, { horizontal: "right" });
    put(5, 5, 6, dateText(invoice.date), { size: 9, color: { argb: XL.muted } }, { horizontal: "right" });
    sheet.getRow(6).height = 10;
    for (let c = 1; c <= W; c += 1) sheet.getCell(6, c).border = { bottom: { style: "medium", color: { argb: XL.ink } } };

    // Bill to (left) and invoice details (right)
    let r = 8;
    put(r, 1, 3, "BILL TO", { size: 8, bold: true, color: { argb: XL.muted } });
    put(r, 4, 6, "INVOICE DETAILS", { size: 8, bold: true, color: { argb: XL.muted } }, { horizontal: "left" });
    for (let c = 1; c <= W; c += 1) sheet.getCell(r, c).border = { bottom: thin() };
    r += 1;
    const client = invoice.client;
    const billTo = [
      [client.name, { size: 12, bold: true, color: { argb: XL.ink } }],
      [client.contact ? `Attn: ${client.contact}` : "", {}],
      [client.address, {}],
      [[client.phone, client.email].filter(Boolean).join("  ·  "), { color: { argb: XL.muted } }]
    ].filter(([text]) => text);
    const round = (n) => Math.round(n * 100) / 100;
    const items = invoice.items || [];
    const people = invoice.people || [];
    const peopleDue = round(people.reduce((sum, p) => sum + (p.due || 0), 0));
    const totalPaid = round((invoice.clientPaid || 0) + people.reduce((sum, p) => sum + (p.paid || 0), 0));
    const subtotal = items.length ? round(items.reduce((sum, i) => sum + i.qty * i.price, 0)) : peopleDue;
    const due = Math.max(0, round(subtotal - totalPaid));
    const detailRows = [
      ["Invoice no.", invoice.number],
      ["Invoice date", dateText(invoice.date)],
      ["Amount due", due, XL.peso]
    ];
    const blockRows = Math.max(billTo.length, detailRows.length);
    for (let i = 0; i < blockRows; i += 1) {
      sheet.getRow(r + i).height = i === 0 ? 20 : 17;
      if (billTo[i]) put(r + i, 1, 3, billTo[i][0], billTo[i][1], { wrapText: true });
      if (detailRows[i]) {
        const [label, value, format] = detailRows[i];
        put(r + i, 4, 5, label, { size: 9, color: { argb: XL.muted } }, { indent: 1 }, { fill: fill(XL.tile) });
        sheet.getCell(r + i, 5).fill = fill(XL.tile);
        put(r + i, 6, 6, value, { size: 9.5, bold: true, color: { argb: XL.ink } }, { horizontal: "right" },
          { numFmt: format || "General", fill: fill(XL.tile) });
      }
    }
    r += blockRows + 1;

    const sectionTitle = (text) => {
      put(r, 1, W, text, { size: 8.5, bold: true, color: { argb: XL.ink } });
      for (let c = 1; c <= W; c += 1) sheet.getCell(r, c).border = { bottom: thin(XL.ink) };
      sheet.getRow(r).height = 20;
      r += 1;
    };
    const headerCells = (cells) => {
      cells.forEach(([text, from, to, horizontal]) => {
        put(r, from, to, text, { size: 8.5, bold: true, color: { argb: XL.white } }, { horizontal, indent: horizontal === "left" ? 1 : 0, wrapText: true });
        for (let c = from; c <= to; c += 1) sheet.getCell(r, c).fill = fill(XL.ink);
      });
      sheet.getRow(r).height = 26;
      r += 1;
    };
    const describe = (cell, name, detail, size = 10) => {
      cell.value = detail
        ? { richText: [{ text: name, font: font({ size, bold: true }) }, { text: `\n${detail}`, font: font({ size: 8.5, color: { argb: XL.muted } }) }] }
        : name;
      cell.font = font({ size, bold: true });
      cell.alignment = { vertical: "top", horizontal: "left", wrapText: true, indent: 1 };
      const lines = Math.ceil(name.length / 40) + (detail ? Math.ceil(detail.length / 46) : 0);
      return Math.max(22, lines * 13 + 9);
    };

    // Project / items billed
    let itemsRange = null;
    if (items.length) {
      headerCells([["#", 1, 1, "center"], ["DESCRIPTION", 2, 2, "left"], ["QTY", 3, 3, "right"], ["UNIT", 4, 4, "center"], ["UNIT PRICE", 5, 5, "right"], ["AMOUNT", 6, 6, "right"]]);
      const first = r;
      items.forEach((item, index) => {
        const values = [index + 1, null, item.qty, item.unit, item.price, { formula: `C${r}*E${r}`, result: round(item.qty * item.price) }];
        const aligns = ["center", "left", "right", "center", "right", "right"];
        values.forEach((value, i) => {
          const cell = sheet.getCell(r, i + 1);
          if (i !== 1) cell.value = value;
          cell.font = font({ bold: i === 5 });
          cell.numFmt = i === 2 ? XL.int : i >= 4 ? XL.peso : "General";
          cell.alignment = { vertical: "top", horizontal: aligns[i] };
          cell.border = { bottom: thin() };
        });
        sheet.getRow(r).height = describe(sheet.getCell(r, 2), item.description, item.detail);
        r += 1;
      });
      itemsRange = [first, r - 1];
      r += 1;
    }

    // People: each person's order, what they owe, what they've paid and what's left
    let peopleTotalRow = null;
    if (people.length || invoice.clientPaid > 0) {
      sectionTitle(items.length ? "PEOPLE — ORDERS & PAYMENTS" : "ORDERS & PAYMENTS");
      headerCells([["#", 1, 1, "center"], ["NAME / DESCRIPTION", 2, 2, "left"], ["AMOUNT DUE", 3, 4, "right"], ["PAID", 5, 5, "right"], ["BALANCE", 6, 6, "right"]]);
      const first = r;
      const rows = [...people];
      if (invoice.clientPaid > 0) rows.push({ name: "Payment from client", detail: "Amount collected directly from the client", due: null, paid: invoice.clientPaid, client: true });
      rows.forEach((p, index) => {
        put(r, 1, 1, p.client ? "" : index + 1, { size: 9 }, { horizontal: "center", vertical: "top" });
        const height = describe(sheet.getCell(r, 2), p.name, p.detail, 9.5);
        put(r, 3, 4, p.due === null ? null : p.due || 0, { size: 9.5 }, { horizontal: "right", vertical: "top" }, { numFmt: XL.peso });
        put(r, 5, 5, p.paid || 0, { size: 9.5 }, { horizontal: "right", vertical: "top" }, { numFmt: XL.peso });
        const left = p.due === null ? 0 : Math.max(0, round((p.due || 0) - (p.paid || 0)));
        put(r, 6, 6, p.due === null ? null : { formula: `MAX(0,C${r}-E${r})`, result: left },
          { size: 9.5, bold: left > 0, color: { argb: left > 0 ? XL.alert : XL.text } }, { horizontal: "right", vertical: "top" }, { numFmt: XL.peso });
        for (let c = 1; c <= W; c += 1) {
          const cell = sheet.getCell(r, c);
          cell.border = { bottom: thin() };
          if (index % 2) cell.fill = fill(XL.band);
        }
        sheet.getRow(r).height = height;
        r += 1;
      });
      const last = r - 1;
      put(r, 1, 2, "TOTAL", { size: 9.5, bold: true, color: { argb: XL.ink } }, { horizontal: "left", indent: 1 });
      put(r, 3, 4, { formula: `SUM(C${first}:C${last})`, result: peopleDue }, { size: 9.5, bold: true, color: { argb: XL.ink } }, { horizontal: "right" }, { numFmt: XL.peso });
      put(r, 5, 5, { formula: `SUM(E${first}:E${last})`, result: totalPaid }, { size: 9.5, bold: true, color: { argb: XL.ink } }, { horizontal: "right" }, { numFmt: XL.peso });
      put(r, 6, 6, { formula: `SUM(F${first}:F${last})`, result: round(people.reduce((sum, p) => sum + Math.max(0, (p.due || 0) - (p.paid || 0)), 0)) },
        { size: 9.5, bold: true, color: { argb: XL.ink } }, { horizontal: "right" }, { numFmt: XL.peso });
      for (let c = 1; c <= W; c += 1) {
        const cell = sheet.getCell(r, c);
        cell.fill = fill(XL.total);
        cell.border = { top: { style: "medium", color: { argb: XL.ink } }, bottom: { style: "double", color: { argb: XL.ink } } };
      }
      sheet.getRow(r).height = 22;
      peopleTotalRow = r;
      r += 1;
    }

    // Totals (right) and amount in words (left)
    r += 1;
    const totalsRow = r;
    const totalLine = (label, value, opts = {}) => {
      put(r, 4, 5, label, { size: opts.big ? 10.5 : 9.5, bold: Boolean(opts.big), color: { argb: opts.big ? XL.white : XL.muted } }, { horizontal: "left", indent: 1 },
        opts.big ? { fill: fill(XL.ink) } : {});
      if (opts.big) sheet.getCell(r, 5).fill = fill(XL.ink);
      const cell = put(r, 6, 6, value, { size: opts.big ? 12 : 10, bold: true, color: { argb: opts.big ? XL.white : XL.ink } }, { horizontal: "right" },
        { numFmt: opts.numFmt || XL.peso, ...(opts.big ? { fill: fill(XL.ink) } : {}) });
      if (!opts.big) for (let c = 4; c <= 6; c += 1) sheet.getCell(r, c).border = { bottom: thin() };
      sheet.getRow(r).height = opts.big ? 28 : 20;
      r += 1;
      return cell;
    };
    totalLine(items.length ? "Subtotal" : "Total amount due", {
      formula: itemsRange ? `SUM(F${itemsRange[0]}:F${itemsRange[1]})` : peopleTotalRow ? `C${peopleTotalRow}` : "0",
      result: subtotal
    });
    totalLine("Less: payments received",
      peopleTotalRow ? { formula: `-E${peopleTotalRow}`, result: -totalPaid } : -totalPaid,
      { numFmt: '"₱"#,##0.00;("₱"#,##0.00);"₱"0.00' });
    totalLine("BALANCE DUE", { formula: `MAX(0,F${totalsRow}+F${totalsRow + 1})`, result: due }, { big: true });
    put(totalsRow, 1, 3, "AMOUNT DUE IN WORDS", { size: 8, bold: true, color: { argb: XL.muted } });
    sheet.mergeCells(totalsRow + 1, 1, totalsRow + 2, 3);
    const words = sheet.getCell(totalsRow + 1, 1);
    words.value = amountInWords(due);
    words.font = font({ size: 9.5, italic: true, bold: true, color: { argb: XL.ink } });
    words.alignment = { wrapText: true, vertical: "top" };

    if (invoice.notes) {
      r += 1;
      put(r, 1, W, "NOTES", { size: 8.5, bold: true, color: { argb: XL.ink } });
      for (let c = 1; c <= W; c += 1) sheet.getCell(r, c).border = { bottom: thin(XL.ink) };
      r += 1;
      put(r, 1, W, invoice.notes, { size: 9 }, { wrapText: true, vertical: "top", indent: 1 });
      sheet.getRow(r).height = Math.max(18, Math.ceil(invoice.notes.length / 95) * 13 + 6);
      r += 1;
    }

    // Signatures
    r += 2;
    sheet.getRow(r).height = 28;
    [[1, 2, "Prepared by", BUSINESS.name], [4, 6, "Received by (client)", "Signature over printed name / date"]].forEach(([from, to, label, sub]) => {
      merge(r, from, to);
      for (let c = from; c <= to; c += 1) sheet.getCell(r, c).border = { bottom: thin(XL.ink) };
      put(r + 1, from, to, label, { size: 8.5, bold: true, color: { argb: XL.ink } }, { horizontal: "center" });
      put(r + 2, from, to, sub, { size: 7.5, color: { argb: XL.muted } }, { horizontal: "center" });
    });
    r += 4;
    put(r, 1, W, "Thank you for your business!", { size: 10, bold: true, italic: true, color: { argb: XL.ink } }, { horizontal: "center" });
    sheet.getRow(r).height = 22;

    sheet.pageSetup.printArea = `A1:F${r}`;
    return { sheet, due };
  }

  // ---- Name list for a client: letterhead, client name, group (count), No. | Name, Total ----
  function addNameListSheet(workbook, images, { sheetName, title, group, names }) {
    const { letterheadId = null, logoId = null } = images || {};
    const NAVY = "FF1F3A5F", BAND = "FFF3F6FA", GRID = "FFD1D5DB", INK = "FF1F2937";
    const sheet = workbook.addWorksheet(sheetName, {
      properties: { tabColor: { argb: XL.ink }, defaultRowHeight: 18 },
      views: [{ state: "frozen", ySplit: 8, showGridLines: false }],
      pageSetup: { paperSize: 9, orientation: "portrait", fitToPage: true, fitToWidth: 1, fitToHeight: 0, horizontalCentered: true,
        margins: { left: 0.6, right: 0.6, top: 0.6, bottom: 0.6, header: 0.3, footer: 0.3 } },
      headerFooter: { oddFooter: "&C&9Page &P of &N" }
    });
    sheet.columns = [{ width: 8 }, { width: 60 }];
    const font = (extra = {}) => ({ name: XL.font, size: 10, color: { argb: INK }, ...extra });
    const fill = (argb) => ({ type: "pattern", pattern: "solid", fgColor: { argb } });
    const grid = { style: "thin", color: { argb: GRID } };

    // Letterhead
    sheet.getRow(1).height = 6;
    for (const c of [1, 2]) sheet.getCell(1, c).fill = fill(XL.ink);
    [8, 26, 15, 15].forEach((h, i) => { sheet.getRow(2 + i).height = h; });
    sheet.getRow(6).height = 8;
    if (letterheadId !== null) {
      const tablePx = 8 * 7 + 5 + 60 * 7 + 5;
      const k = Math.min(1, (tablePx - 8) / LETTERHEAD.width);
      sheet.addImage(letterheadId, { tl: { col: 0.04, row: 2.1 }, ext: { width: LETTERHEAD.width * k, height: LETTERHEAD.height * k }, editAs: "oneCell" });
    } else {
      if (logoId !== null) sheet.addImage(logoId, { tl: { col: 0.05, row: 2.1 }, ext: { width: 50, height: 50 }, editAs: "oneCell" });
      [[3, BUSINESS.name.toUpperCase(), { size: 16, bold: true, color: { argb: XL.ink } }],
       [4, BUSINESS.tagline, { size: 9, color: { argb: "FF4B5563" } }],
       [5, [BUSINESS.address, BUSINESS.phone, BUSINESS.email].filter(Boolean).join("  |  "), { size: 8.5, color: { argb: "FF6B7280" } }]]
        .forEach(([r, text, f]) => { const cell = sheet.getCell(r, 2); cell.value = text; cell.font = font(f); cell.alignment = { vertical: "middle", indent: 1 }; });
    }
    for (const c of [1, 2]) sheet.getCell(6, c).border = { bottom: { style: "medium", color: { argb: XL.ink } } };

    // Client name and group heading
    sheet.mergeCells(7, 1, 7, 2);
    sheet.getRow(7).height = 30;
    const titleCell = sheet.getCell(7, 1);
    titleCell.value = title.toUpperCase();
    titleCell.font = font({ size: 14, bold: true });
    titleCell.alignment = { vertical: "bottom" };
    // Group heading sits in row 8, above the table header (row 9)
    sheet.mergeCells(8, 1, 8, 2);
    sheet.getRow(8).height = 20;
    const groupCell = sheet.getCell(8, 1);
    groupCell.value = `${group.toUpperCase()} (${names.length})`;
    groupCell.font = font({ size: 11, bold: true, color: { argb: "FF4B5563" } });
    groupCell.alignment = { vertical: "bottom" };

    // Table
    const H = 9;
    [["No.", "center"], ["Name", "left"]].forEach(([text, horizontal], i) => {
      const cell = sheet.getCell(H, i + 1);
      cell.value = text;
      cell.font = font({ bold: true, color: { argb: XL.white } });
      cell.fill = fill(NAVY);
      cell.alignment = { vertical: "middle", horizontal };
      cell.border = { top: grid, bottom: grid, left: grid, right: grid };
    });
    sheet.getRow(H).height = 22;
    names.forEach((name, index) => {
      const r = H + 1 + index;
      const cells = [[index + 1, "center"], [name, "left"]];
      cells.forEach(([value, horizontal], i) => {
        const cell = sheet.getCell(r, i + 1);
        cell.value = value;
        cell.font = font();
        cell.alignment = { vertical: "middle", horizontal };
        cell.border = { top: grid, bottom: grid, left: grid, right: grid };
        if (index % 2) cell.fill = fill(BAND);
      });
    });
    const last = H + names.length;
    const T = last + 1;
    const totalLabel = sheet.getCell(T, 1);
    totalLabel.value = "Total";
    totalLabel.font = font({ bold: true });
    const totalValue = sheet.getCell(T, 2);
    totalValue.value = names.length ? { formula: `COUNTA(B${H + 1}:B${last})`, result: names.length } : 0;
    totalValue.font = font({ bold: true });
    totalValue.alignment = { horizontal: "left" };
    for (const c of [1, 2]) sheet.getCell(T, c).border = { top: { style: "medium", color: { argb: INK } } };

    sheet.views = [{ state: "frozen", ySplit: H, showGridLines: false }];
    sheet.pageSetup.printTitlesRow = `${H}:${H}`;
    sheet.pageSetup.printArea = `A1:B${T}`;
    return sheet;
  }

  // Workbook-level details shown in File → Info.
  function describeWorkbook(workbook, subject) {
    workbook.creator = BUSINESS.name;
    workbook.lastModifiedBy = BUSINESS.name;
    workbook.company = BUSINESS.name;
    workbook.title = `${BUSINESS.name} — ${subject}`;
    workbook.subject = subject;
    workbook.created = new Date();
    workbook.modified = new Date();
    workbook.calcProperties = { ...(workbook.calcProperties || {}), fullCalcOnLoad: true }; // Excel recalculates every total on open
  }

  return { BUSINESS, XL, addReportSheet, addInvoiceSheet, addNameListSheet, amountInWords, describeWorkbook, brandImages };
})();
