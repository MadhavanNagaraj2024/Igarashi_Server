const fs = require("fs");
const XLSX = require("xlsx-js-style");
const path = require("path");
const { parentPort } = require("worker_threads");

// RECEIVE MESSAGE FROM MAIN PROCESS
parentPort.on("message", async ({ data, result }) => {
  let path_of_file = await createExcel(data, result);
  parentPort.postMessage(path_of_file);
});

// READ META.JSON
const metaread = fs.readFileSync("./meta.json", { encoding: "utf8" });
const js = JSON.parse(metaread);

// ------------------------------
//  FIXED: DATE-BASED BACKUP FOLDER
// ------------------------------
const todayFolder = new Date().toISOString().split("T")[0]; // ex: 2025-11-28
const folderPath = path.join(__dirname, "..", "Backup", todayFolder);

// Ensure /Backup/YYYY-MM-DD exists
if (!fs.existsSync(folderPath)) {
  fs.mkdirSync(folderPath, { recursive: true });
}

// --------------------------------------------------------
//  MAIN EXCEL CREATOR
// --------------------------------------------------------
const createExcel = async (data, result) => {
  const backup_name = path.join(folderPath, "DOWNLOAD");

  // Ensure /Backup/YYYY-MM-DD/DOWNLOAD exists
  if (!fs.existsSync(backup_name)) {
    fs.mkdirSync(backup_name, { recursive: true });
  }

  const mainvoid = async () => {
    if (!result?.length) return;

    const template = data.finalColumns || [];

    // Remove Cycle_Time
    const dbHeaders = Object.keys(result[0]).filter(
      (h) => h.trim() !== "Cycle_Time"
    );

    let allowedHeaders = [];

    // --------------------------------------------
    // ✅ Correct Condition
    // If NO-TEMPLATE → map dbHeaders
    // Else → map template.oldHeader
    // --------------------------------------------
    if (data?.getSelTemplate === "No-Template") {
      allowedHeaders = [...dbHeaders];
    } else {
      allowedHeaders = template.map((t) => t.oldHeader);
    }

    // Add Date_Time
    allowedHeaders.push("Date_Time");

    // Remove Date & Time
    allowedHeaders = allowedHeaders.filter((h) => h !== "Date" && h !== "Time");

    console.log("allowedHeaders", allowedHeaders);

    let headers = [];

    // ----------------------------------------------------
    // BUILD HEADERS WITH DATE/TIME SPLIT + COLOR SUPPORT
    // ----------------------------------------------------
    allowedHeaders.forEach((col) => {
      const normalMatch = template.find(
        (t) => t.oldHeader?.toLowerCase() === col.toLowerCase()
      );

      // --- SPECIAL CASE: SPLIT Date_Time INTO Date + Time ---
      if (col === "Date_Time") {
        const dateMatch = template.find((t) =>
          t.oldHeader?.toLowerCase().includes("date")
        );

        const timeMatch = template.find((t) =>
          t.oldHeader?.toLowerCase().includes("time")
        );

        // DATE COLUMN
        headers.push({
          original: "Date_Time",
          oldHeader: dateMatch?.oldHeader || "Date",
          newHeader: dateMatch?.newHeader || "Date",
          header_bg: dateMatch?.header_bg || "#ffffff",
          header_text: dateMatch?.header_text || "#000000",
          content_bg: dateMatch?.content_bg || "#ffffff",
          content_text: dateMatch?.content_text || "#000000",
          order_no: dateMatch?.order_no ?? 9999,
          type: "DATE",
        });

        // TIME COLUMN
        headers.push({
          original: "Date_Time",
          oldHeader: timeMatch?.oldHeader || "Time",
          newHeader: timeMatch?.newHeader || "Time",
          header_bg: timeMatch?.header_bg || "#ffffff",
          header_text: timeMatch?.header_text || "#000000",
          content_bg: timeMatch?.content_bg || "#ffffff",
          content_text: timeMatch?.content_text || "#000000",
          order_no: timeMatch?.order_no ?? 9999,
          type: "TIME",
        });

        return;
      }

      // NORMAL COLUMNS
      headers.push({
        original: col,
        oldHeader: col,
        newHeader: normalMatch?.newHeader || col,
        header_bg: normalMatch?.header_bg || "#ffffff",
        header_text: normalMatch?.header_text || "#000000",
        content_bg: normalMatch?.content_bg || "#ffffff",
        content_text: normalMatch?.content_text || "#000000",
        order_no: normalMatch?.order_no ?? 9999,
        type: "NORMAL",
      });
    });

    // ----------------------------------------------------
    // SORT HEADERS BY ORDER NUMBER
    // ----------------------------------------------------
    headers.sort((a, b) => a.order_no - b.order_no);

    // ----------------------------------------------------
    // FORMAT EACH ROW
    // ----------------------------------------------------
    const formatRow = (row) =>
      headers.map((h) => {
        const value = row[h.original];

        if (h.original === "Date_Time") {
          const d = new Date(value);
          if (h.type === "DATE") return d.toISOString().split("T")[0];
          if (h.type === "TIME") return d.toTimeString().split(" ")[0];
        }

        return value ?? "";
      });

    // ----------------------------------------------------
    // BUILD EXCEL SHEET
    // ----------------------------------------------------
    const ws = XLSX.utils.aoa_to_sheet([
      headers.map((h) => h.newHeader),
      ...result.map((row) => formatRow(row)),
    ]);

    const wb = XLSX.utils.book_new();

    // ----------------------------------------------------
    // APPLY COLORS TO EVERY CELL
    // ----------------------------------------------------
    for (let r = 0; r <= result.length; r++) {
      headers.forEach((h, c) => {
        const cell = XLSX.utils.encode_cell({ r, c });

        if (!ws[cell]) ws[cell] = {};

        const isHeader = r === 0;

        ws[cell].s = isHeader
          ? {
              font: {
                bold: true,
                color: { rgb: h.header_text.replace("#", "") },
              },
              fill: {
                patternType: "solid",
                fgColor: { rgb: h.header_bg.replace("#", "") },
              },
            }
          : {
              font: {
                bold: false,
                color: { rgb: h.content_text.replace("#", "") },
              },
              fill: {
                patternType: "solid",
                fgColor: { rgb: h.content_bg.replace("#", "") },
              },
            };
      });
    }

    XLSX.utils.book_append_sheet(wb, ws, "DATA");

    // ----------------------------------------------------
    // SAVE TO FILE
    // ----------------------------------------------------
    const fileName = `${data.machine.slice(0, 25)}_${new Date()
      .toTimeString()
      .slice(0, 9)
      .replace(/:/g, "_")}.xlsx`;

    const filepath = path.join(backup_name, fileName);

    XLSX.writeFile(wb, filepath);

    return backup_name;
  };

  return await mainvoid();
};
