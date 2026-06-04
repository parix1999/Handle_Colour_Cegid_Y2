const express = require("express");
const multer = require("multer");
const { XMLParser } = require("fast-xml-parser");
const ExcelJS = require("exceljs");


const app = express();
const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 20 * 1024 * 1024 } }); // 20MB
const BASE36_CHARS = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ";


app.use(express.static("public"))
app.use(express.json());
app.use(express.urlencoded({ extended: true }));

//              Functions
/**
 * Conv String base36 to number
 */
function base36ToInt(str) {
  let value = 0;
  for (let char of str) {
    value = value * 36 + BASE36_CHARS.indexOf(char);
  }
  return value;
}

/*
Conv number to string base36
*/
function intToBase36(num) {
  if (num === 0) return "0";

  let result = "";
  while (num > 0) {
    result = BASE36_CHARS[num % 36] + result;
    num = Math.floor(num / 36);
  }
  return result;
}

/**
 * Genera i prossimi codici
 */
function generateNextCodes(startCode, count) {
  const startValue = base36ToInt(startCode);

  const result = [];
  for (let i = 1; i <= count; i++) {
    result.push(intToBase36(startValue + i));
  }

  return result;
}


// Routes
app.get("/", (req, res) => {
  res.sendFile('index.html');
});

// Upload && Read for creation file excel
app.post("/convert", upload.single("xmlfile"), async (req, res) => {
  try {
    // Check if a File is correctly uploaded
    if (!req.file) {
      return res.status(400).json({ error: "400 Nessun file ricevuto" });
    }

    const xmlText = req.file.buffer.toString("utf-8");

    // ✅ FIX 1: NON convertire numeri → mantiene 001, 00, ecc
    const parser = new XMLParser({
      ignoreAttributes: false,
      attributeNamePrefix: "",
      parseTagValue: false,           // 🔴 QUESTO È IL FIX PRINCIPALE
      parseAttributeValue: false,
      trimValues: true
    });

    const parsed = parser.parse(xmlText);

    let groups = parsed?.vm?.group ?? [];
    if (!Array.isArray(groups)) groups = [groups];

    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("mapping");

    ws.addRow(["agency_1", "schema_1", "value_1", "agency_2", "schema_2", "value_2"]);

    // ✅ FIX 2: forza colonna C e F come TESTO
    ws.getColumn(3).numFmt = "@"; // value_1
    ws.getColumn(6).numFmt = "@"; // value_2

    let groupsTotal = 0;
    let groupsNot2Entries = 0;
    let entriesMissingFields = 0;

    for (const g of groups) {
      groupsTotal++;

      let entries = g.entry ?? [];
      if (!Array.isArray(entries)) entries = [entries];

      if (entries.length !== 2) groupsNot2Entries++;

      const row = [];

      for (let i = 0; i < 2; i++) {
        const e = entries[i];

        const agency = (e?.agency ?? "").toString().trim();
        const schema = (e?.schema ?? "").toString().trim();

        // ✅ FIX 3: forza stringa esplicita
        let value = (e?.value ?? "").toString().trim();

        if (!agency || !schema || !value) entriesMissingFields++;

        row.push(agency, schema, value);
      }

      while (row.length < 6) row.push("", "", "");

      const excelRow = ws.addRow(row);

      // ✅ FIX 4: Block of the excel for security
      excelRow.getCell(3).value = String(row[2]);
      excelRow.getCell(6).value = String(row[5]);

      excelRow.getCell(3).numFmt = "@";
      excelRow.getCell(6).numFmt = "@";
    }

    // Autosize
    ws.columns.forEach((col) => {
      let max = 10;
      col.eachCell({ includeEmpty: true }, (cell) => {
        max = Math.max(max, (cell.value ? cell.value.toString().length : 0));
      });
      col.width = Math.min(Math.max(max + 2, 10), 50);
    });

    res.setHeader(
      "Content-Type",
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    );
    res.setHeader(
      "Content-Disposition",
      `attachment; filename="value_mapping_extracted.xlsx"`
    );

    // Result in dev console
    console.log({
      groupsTotal,
      groupsNot2Entries,
      entriesMissingFields,
    });

    await wb.xlsx.write(res);
    res.end();
  } catch (err) {
    console.error(err);
    res.status(500).json({
      error: "Errore 500 durante la conversione",
      details: err.message
    });
  }
});

//  ROUTE API
//  body:
//  {
//    "lastCode": "35H",
//    "quantity": 10
//  }
app.post("/colorCode", (req, res) => {
  try {
    const { lastCode, quantity } = req.body;

    if (!lastCode || !quantity) {
      return res.status(400).json({
        error: "lastCode e quantity sono obbligatori"
      });
    }

    const codes = generateNextCodes(lastCode.toUpperCase(), Number(quantity));

    res.json({
      startFrom: lastCode,
      generated: codes.length,
      codes
    });

  } catch (err) {
    res.status(500).json({
      error: "Errore 500 generazione codici",
      detail: err.message
    });
  }
});

const port = process.env.PORT || 3000;
// app.listen(port, () => console.log(`Server avviato su http://localhost:${port}`));


app.listen(port, () => {
  console.log("Server running on port " + port);
});


``