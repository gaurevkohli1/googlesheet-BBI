// ============================================================
// Distributor & Retail Partner Enquiry Form — Google Sheet
// ============================================================

/**
 * Run this once to create and configure the sheet.
 * Re-running will delete and recreate the sheet from scratch.
 */
function createEnquirySheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetName = "Partner Enquiries";

  // Remove existing sheet if present
  var existing = ss.getSheetByName(sheetName);
  if (existing) ss.deleteSheet(existing);

  var sheet = ss.insertSheet(sheetName);

  // ── Column definitions ───────────────────────────────────────
  // Each entry: { header, section, note }
  // Sections are used to paint section-header rows later.
  var columns = [
    // ── SECTION 1: BUSINESS INFORMATION ──────────────────────
    { header: "Timestamp",             section: 1 },
    { header: "Business Name",         section: 1 },
    { header: "Contact Person",        section: 1 },
    { header: "Mobile Number",         section: 1 },
    { header: "Email Address",         section: 1 },
    { header: "City",                  section: 1 },
    { header: "State",                 section: 1 },

    // ── SECTION 2: BUSINESS PROFILE ──────────────────────────
    // Business Type checkboxes
    { header: "BT: Distributor",       section: 2 },
    { header: "BT: Retail Store",      section: 2 },
    { header: "BT: Chain of Stores",   section: 2 },
    { header: "BT: E-commerce Seller", section: 2 },
    { header: "BT: Gym Retail",        section: 2 },
    { header: "BT: Pharmacy",          section: 2 },
    { header: "BT: Other (specify)",   section: 2 },
    // Dropdowns
    { header: "Years in Business",     section: 2 },
    { header: "Number of Retail Outlets", section: 2 },
    // Supplement distribution
    { header: "Distributes Supplements?", section: 2 },
    { header: "Current Brands Distributed", section: 2 },

    // ── SECTION 3: BUSINESS COVERAGE ─────────────────────────
    { header: "Coverage City",         section: 3 },
    { header: "Coverage District",     section: 3 },
    { header: "Coverage State",        section: 3 },
    // Supply-to checkboxes
    { header: "Supply: Supplement Stores", section: 3 },
    { header: "Supply: Gyms",          section: 3 },
    { header: "Supply: Modern Trade",  section: 3 },
    { header: "Supply: Pharmacies",    section: 3 },
    { header: "Supply: E-commerce",    section: 3 },
    { header: "Supply: General Trade", section: 3 },

    // ── SECTION 4: PARTNERSHIP INTEREST ──────────────────────
    { header: "PI: Distribution",         section: 4 },
    { header: "PI: Online Sales",         section: 4 },
    { header: "PI: Retail Partnership",   section: 4 },
    { header: "PI: Exclusive Territory",  section: 4 },
    { header: "PI: Gym Supply",           section: 4 },
    { header: "PI: Bulk Orders",          section: 4 },

    // ── SECTION 5: BRAND OF INTEREST ─────────────────────────
    { header: "Brand: Ace Vitals UK",             section: 5 },
    { header: "Brand: Ans Performance",           section: 5 },
    { header: "Brand: Joker Nutrition UK",        section: 5 },
    { header: "Brand: BBI (Body Building India)", section: 5 },
    { header: "Brand: Muscle Mantra & MuscleRich", section: 5 },

    // ── SECTION 6: ADDITIONAL NOTES ──────────────────────────
    { header: "Additional Notes",      section: 6 }
  ];

  // ── Row 1: section colour bands ─────────────────────────────
  var sectionMeta = {
    1: { label: "SECTION 1 — BUSINESS INFORMATION",  color: "#1565C0" },
    2: { label: "SECTION 2 — BUSINESS PROFILE",      color: "#0D47A1" },
    3: { label: "SECTION 3 — BUSINESS COVERAGE",     color: "#1A237E" },
    4: { label: "SECTION 4 — PARTNERSHIP INTEREST",  color: "#283593" },
    5: { label: "SECTION 5 — BRAND OF INTEREST",     color: "#1565C0" },
    6: { label: "SECTION 6 — ADDITIONAL NOTES",      color: "#0D47A1" }
  };

  var totalCols = columns.length;

  // ── Build row 1 (section labels) and row 2 (column headers) ─
  var sectionRow = [];
  var headerRow  = [];
  var lastSection = 0;

  for (var i = 0; i < totalCols; i++) {
    var col = columns[i];
    headerRow.push(col.header);
    if (col.section !== lastSection) {
      sectionRow.push(sectionMeta[col.section].label);
      lastSection = col.section;
    } else {
      sectionRow.push("");
    }
  }

  sheet.getRange(1, 1, 1, totalCols).setValues([sectionRow]);
  sheet.getRange(2, 1, 1, totalCols).setValues([headerRow]);

  // ── Format row 1: section band colours ──────────────────────
  var currentSection = 0;
  var sectionStartCol = 1;

  for (var c = 0; c < totalCols; c++) {
    var sec = columns[c].section;
    if (sec !== currentSection) {
      // Paint from sectionStartCol to c (previous section ended)
      if (currentSection !== 0) {
        sheet.getRange(1, sectionStartCol, 1, c - sectionStartCol + 1 - 1)
             .setBackground(sectionMeta[currentSection].color)
             .setFontColor("#FFFFFF")
             .setFontWeight("bold");
      }
      currentSection = sec;
      sectionStartCol = c + 1;
    }
    // Last column — paint remainder
    if (c === totalCols - 1) {
      sheet.getRange(1, sectionStartCol, 1, totalCols - sectionStartCol + 1)
           .setBackground(sectionMeta[currentSection].color)
           .setFontColor("#FFFFFF")
           .setFontWeight("bold");
    }
  }

  // ── Format row 2: column header style ───────────────────────
  var headerRange = sheet.getRange(2, 1, 1, totalCols);
  headerRange
    .setBackground("#1E3A5F")
    .setFontColor("#FFFFFF")
    .setFontWeight("bold")
    .setWrap(true);

  // ── Freeze top 2 rows ───────────────────────────────────────
  sheet.setFrozenRows(2);

  // ── Row height for readability ───────────────────────────────
  sheet.setRowHeight(1, 28);
  sheet.setRowHeight(2, 42);

  // ── Column widths ────────────────────────────────────────────
  sheet.setColumnWidth(1, 140);   // Timestamp
  sheet.setColumnWidth(2, 200);   // Business Name
  sheet.setColumnWidth(3, 160);   // Contact Person
  sheet.setColumnWidth(4, 130);   // Mobile Number
  sheet.setColumnWidth(5, 200);   // Email Address
  sheet.setColumnWidth(6, 110);   // City
  sheet.setColumnWidth(7, 110);   // State
  // Checkbox columns — narrow
  for (var w = 8; w <= totalCols - 1; w++) {
    sheet.setColumnWidth(w, 100);
  }
  sheet.setColumnWidth(totalCols, 220); // Additional Notes

  // ── Data-validation rules ─────────────────────────────────────
  var dataStartRow = 3;
  var maxRows = 1000; // validation applies to rows 3–1002

  // Helper: build a dropdown rule
  function dropdown(values) {
    return SpreadsheetApp.newDataValidation()
      .requireValueInList(values, true)
      .setAllowInvalid(false)
      .build();
  }

  // Helper: build a Yes/No rule
  function yesNo() {
    return dropdown(["Yes", "No"]);
  }

  // Map header → column index (1-based)
  var colIndex = {};
  for (var ci = 0; ci < columns.length; ci++) {
    colIndex[columns[ci].header] = ci + 1;
  }

  // Years in Business
  sheet.getRange(dataStartRow, colIndex["Years in Business"], maxRows, 1)
       .setDataValidation(dropdown(["<1 Year", "1–3 Years", "3–5 Years", "5+ Years"]));

  // Number of Retail Outlets
  sheet.getRange(dataStartRow, colIndex["Number of Retail Outlets"], maxRows, 1)
       .setDataValidation(dropdown(["1", "2–5", "6–10", "10+"]));

  // Distributes Supplements?
  sheet.getRange(dataStartRow, colIndex["Distributes Supplements?"], maxRows, 1)
       .setDataValidation(yesNo());

  // All Yes/No checkbox columns
  var yesNoCols = [
    "BT: Distributor", "BT: Retail Store", "BT: Chain of Stores",
    "BT: E-commerce Seller", "BT: Gym Retail", "BT: Pharmacy",
    "Supply: Supplement Stores", "Supply: Gyms", "Supply: Modern Trade",
    "Supply: Pharmacies", "Supply: E-commerce", "Supply: General Trade",
    "PI: Distribution", "PI: Online Sales", "PI: Retail Partnership",
    "PI: Exclusive Territory", "PI: Gym Supply", "PI: Bulk Orders",
    "Brand: Ace Vitals UK", "Brand: Ans Performance", "Brand: Joker Nutrition UK",
    "Brand: BBI (Body Building India)", "Brand: Muscle Mantra & MuscleRich"
  ];

  yesNoCols.forEach(function(h) {
    sheet.getRange(dataStartRow, colIndex[h], maxRows, 1)
         .setDataValidation(yesNo());
  });

  // ── Alternating row shading (conditional format) ─────────────
  var dataRange = sheet.getRange(dataStartRow, 1, maxRows, totalCols);
  var evenRule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied("=ISEVEN(ROW())")
    .setBackground("#EBF2FB")
    .setRanges([dataRange])
    .build();
  var rules = sheet.getConditionalFormatRules();
  rules.push(evenRule);
  sheet.setConditionalFormatRules(rules);

  // ── Border on header rows ────────────────────────────────────
  sheet.getRange(2, 1, 1, totalCols)
       .setBorder(true, true, true, true, false, false,
                  "#FFFFFF", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  SpreadsheetApp.flush();
  Logger.log("Sheet created: " + sheetName);
  SpreadsheetApp.getUi().alert("✅  Sheet \"" + sheetName + "\" created successfully!");
}


// ============================================================
// addFormEntry(data)
// ============================================================
/**
 * Programmatically appends one enquiry row.
 *
 * Pass an object whose keys match the column headers exactly.
 * Any key not supplied defaults to "".
 * Checkbox fields expect "Yes" or "No".
 *
 * Example call:
 *
 *   addFormEntry({
 *     "Business Name":          "Apex Nutrition Pvt Ltd",
 *     "Contact Person":         "Ravi Kumar",
 *     "Mobile Number":          "9876543210",
 *     "Email Address":          "ravi@apexnutrition.in",
 *     "City":                   "Mumbai",
 *     "State":                  "Maharashtra",
 *     "BT: Distributor":        "Yes",
 *     "BT: Retail Store":       "No",
 *     "BT: Chain of Stores":    "No",
 *     "BT: E-commerce Seller":  "No",
 *     "BT: Gym Retail":         "Yes",
 *     "BT: Pharmacy":           "No",
 *     "BT: Other (specify)":    "",
 *     "Years in Business":      "3–5 Years",
 *     "Number of Retail Outlets": "6–10",
 *     "Distributes Supplements?": "Yes",
 *     "Current Brands Distributed": "MuscleBlaze, ON",
 *     "Coverage City":          "Mumbai",
 *     "Coverage District":      "Mumbai Suburban",
 *     "Coverage State":         "Maharashtra",
 *     "Supply: Supplement Stores": "Yes",
 *     "Supply: Gyms":           "Yes",
 *     "Supply: Modern Trade":   "No",
 *     "Supply: Pharmacies":     "No",
 *     "Supply: E-commerce":     "No",
 *     "Supply: General Trade":  "Yes",
 *     "PI: Distribution":       "Yes",
 *     "PI: Online Sales":       "No",
 *     "PI: Retail Partnership": "No",
 *     "PI: Exclusive Territory":"Yes",
 *     "PI: Gym Supply":         "Yes",
 *     "PI: Bulk Orders":        "No",
 *     "Brand: Ace Vitals UK":             "No",
 *     "Brand: Ans Performance":           "No",
 *     "Brand: Joker Nutrition UK":        "No",
 *     "Brand: BBI (Body Building India)": "Yes",
 *     "Brand: Muscle Mantra & MuscleRich":"Yes",
 *     "Additional Notes": "Interested in Q3 onboarding."
 *   });
 */
function addFormEntry(data) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Partner Enquiries");

  if (!sheet) {
    throw new Error('Sheet "Partner Enquiries" not found. Run createEnquirySheet() first.');
  }

  // Read header row (row 2) to determine column order
  var lastCol = sheet.getLastColumn();
  var headers = sheet.getRange(2, 1, 1, lastCol).getValues()[0];

  // Build the new row in column order
  var row = headers.map(function(h) {
    if (h === "Timestamp") return new Date();
    return (data && data[h] !== undefined) ? data[h] : "";
  });

  sheet.appendRow(row);
  SpreadsheetApp.flush();
  Logger.log("Row appended for: " + (data["Business Name"] || "(unknown)"));
}


// ============================================================
// Convenience: run from the Apps Script editor to test
// ============================================================
function testAddEntry() {
  addFormEntry({
    "Business Name":            "Demo Distributors Ltd",
    "Contact Person":           "Priya Sharma",
    "Mobile Number":            "9001234567",
    "Email Address":            "priya@demodist.com",
    "City":                     "Delhi",
    "State":                    "Delhi",
    "BT: Distributor":          "Yes",
    "BT: Retail Store":         "No",
    "BT: Chain of Stores":      "No",
    "BT: E-commerce Seller":    "No",
    "BT: Gym Retail":           "No",
    "BT: Pharmacy":             "No",
    "BT: Other (specify)":      "",
    "Years in Business":        "1–3 Years",
    "Number of Retail Outlets": "2–5",
    "Distributes Supplements?": "Yes",
    "Current Brands Distributed": "HealthKart, GNC",
    "Coverage City":            "Delhi",
    "Coverage District":        "South Delhi",
    "Coverage State":           "Delhi",
    "Supply: Supplement Stores":"Yes",
    "Supply: Gyms":             "Yes",
    "Supply: Modern Trade":     "No",
    "Supply: Pharmacies":       "No",
    "Supply: E-commerce":       "No",
    "Supply: General Trade":    "No",
    "PI: Distribution":         "Yes",
    "PI: Online Sales":         "No",
    "PI: Retail Partnership":   "No",
    "PI: Exclusive Territory":  "No",
    "PI: Gym Supply":           "No",
    "PI: Bulk Orders":          "Yes",
    "Brand: Ace Vitals UK":                  "No",
    "Brand: Ans Performance":                "No",
    "Brand: Joker Nutrition UK":             "No",
    "Brand: BBI (Body Building India)":      "Yes",
    "Brand: Muscle Mantra & MuscleRich":     "Yes",
    "Additional Notes": "Looking to start by end of July."
  });
}
