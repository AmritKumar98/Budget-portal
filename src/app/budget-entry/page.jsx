"use client";

import React, { useState, useEffect} from "react";
import ExcelJS from "exceljs";
import { saveAs } from "file-saver";


// --- 1. CONFIGURATION ARRAYS (Now with sumOf math built-in!) ---
const rowConfigs = [
  {
    id: "su_1",
    isDashed: true,
    c1: { text: "Sales\nUnits", rowSpan: 2 },
    c2: { text: "to Suzuki group companies" },
  },
  { id: "su_2", c2: { text: "to Others" } },
  {
    id: "su_t",
    sumOf: ["su_1", "su_2"],
    isTotal: true,
    c1: { text: "Total Sales Units", colSpan: 2, center: true },
  },

  {
    id: "gs_1",
    isDashed: true,
    c1: { text: "Gross Sales\nAmount", rowSpan: 2 },
    c2: { text: "to Suzuki group companies" },
  },
  { id: "gs_2", c2: { text: "to Others" } },
  {
    id: "gs_t",
    sumOf: ["gs_1", "gs_2"],
    isTotal: true,
    c1: { text: "(Before deduction)" },
    c2: { text: "Total Sales Amount", center: true },
  },

  {
    id: "sr_1",
    isDashed: true,
    c1: { text: "Sales\nRebate", rowSpan: 2 },
    c2: { text: "to Suzuki group companies" },
  },
  { id: "sr_2", c2: { text: "to Others" } },
  {
    id: "sr_t",
    sumOf: ["sr_1", "sr_2"],
    isTotal: true,
    c1: { text: "(Deduct from Sales)" },
    c2: { text: "Total Sales Amount", center: true },
  },

  {
    id: "ns_1",
    isDashed: true,
    c1: { text: "Net Sales\nAmount", rowSpan: 2 },
    c2: { text: "to Suzuki group companies" },
  },
  { id: "ns_2", c2: { text: "to Others" } },
  {
    id: "ns_t",
    sumOf: ["ns_1", "ns_2"],
    isTotal: true,
    c1: { text: "(after rebate deduction)" },
    c2: { text: "Total Sales Amount", center: true },
  },

  {
    id: "ve_1",
    isDashed: true,
    c1: { text: "Variable\nExpenses", rowSpan: 2 },
    c2: { text: "Variable Manufacturing Expenses" },
  },
  { id: "ve_2", c2: { text: "Variable Selling Expenses" } },
  {
    id: "ve_t",
    sumOf: ["ve_1", "ve_2"],
    isTotal: true,
    c1: { text: "Total Variable Expenses", colSpan: 2, center: true },
  },

  {
    id: "mp_t",
    isTotal: true,
    c1: { text: "Marginal Profit\n(%)", colSpan: 2 },
  }, // Needs complex formula later

  {
    id: "fe_1",
    isDashed: true,
    c1: { text: "Fixed\nExpenses", rowSpan: 3 },
    c2: { text: "Fixed Manufacturing Expenses" },
  },
  { id: "fe_2", isDashed: true, c2: { text: "Fixed Selling Expenses" } },
  { id: "fe_3", c2: { text: "General and Administrative Expenses" } },
  {
    id: "fe_t",
    sumOf: ["fe_1", "fe_2", "fe_3"],
    isTotal: true,
    c1: { text: "Total Fixed Expenses", colSpan: 2, center: true },
  },

  {
    id: "op_t",
    isTotal: true,
    c1: { text: "Operating Profit", colSpan: 2 },
  }, // Needs complex formula later

  {
    id: "op_t",
    isTotal: true,
    c1: { text: "(%)", colSpan: 2 },
  }, // Needs complex formula later

  { id: "og_1", c1: { text: "Other gains", colSpan: 2 } },
  { id: "oe_1", c1: { text: "Other expenses", colSpan: 2 } },

  {
    id: "ifrs_op_t",
    isTotal: true,
    c1: { text: "IFRS Operating profit", colSpan: 2 },
  },

  {
    id: "ifrs_op_t",
    isTotal: true,
    c1: { text: "(%)", colSpan: 2 },
  },
];

const productRowConfigs = [
  {
    id: "psu_1",
    isDashed: true,
    c1: { text: "Sales\nUnits", rowSpan: 10 },
    c2: { text: "CBU\nImported", rowSpan: 3 },
    c3: { text: "to Suzuki group companies" },
  },
  { id: "psu_2", c3: { text: "to Others" } },
  { id: "psu_3", sumOf: ["psu_1", "psu_2"], c3: { text: "Total" } },

  {
    id: "psu_4",
    isDashed: true,
    c2: { text: "CBU\nProduction", rowSpan: 3 },
    c3: { text: "to Suzuki group companies" },
  },
  { id: "psu_5", c3: { text: "to Others" } },
  { id: "psu_6", sumOf: ["psu_4", "psu_5"], c3: { text: "Total" } },

  {
    id: "psu_7",
    isDashed: true,
    c2: { text: "KD", rowSpan: 3 },
    c3: { text: "to Suzuki group companies" },
  },
  { id: "psu_8", c3: { text: "to Others" } },
  { id: "psu_9", sumOf: ["psu_7", "psu_8"], c3: { text: "Total" } },

  {
    id: "psu_10",
    sumOf: ["psu_3", "psu_6", "psu_9"],
    c2: { text: "Total Sales Units", colSpan: 2, center: true },
  },

  {
    id: "pgs_1",
    isDashed: true,
    c1: { text: "Gross Sales\nAmount\n(Before\ndeduction)", rowSpan: 12 },
    c2: { text: "CBU\nImported", rowSpan: 3 },
    c3: { text: "to Suzuki group companies" },
  },
  { id: "pgs_2", c3: { text: "to Others" } },
  { id: "pgs_3", sumOf: ["pgs_1", "pgs_2"], c3: { text: "Total" } },

  {
    id: "pgs_4",
    isDashed: true,
    c2: { text: "CBU\nProduction", rowSpan: 3 },
    c3: { text: "to Suzuki group companies" },
  },
  { id: "pgs_5", c3: { text: "to Others" } },
  { id: "pgs_6", sumOf: ["pgs_4", "pgs_5"], c3: { text: "Total" } },

  {
    id: "pgs_7",
    isDashed: true,
    c2: { text: "KD\nComponent\nParts", rowSpan: 3 },
    c3: { text: "to Suzuki group companies" },
  },
  { id: "pgs_8", c3: { text: "to Others" } },
  { id: "pgs_9", sumOf: ["pgs_7", "pgs_8"], c3: { text: "Total" } },

  {
    id: "pgs_10",
    isDashed: true,
    c2: { text: "Others\nInvoice", rowSpan: 3 },
    c3: { text: "Invoice to" },
  },
  { id: "pgs_11", isDashed: true, c3: { text: "Expenses(Positive number)" } },
  {
    id: "pgs_12",
    sumOf: ["pgs_10", "pgs_11"],
    c3: { text: "Net other salesTotal" },
  },

  {
    id: "pgs_13",
    sumOf: ["pgs_3", "pgs_6", "pgs_9", "pgs_12"],
    c2: { text: "Total Sales Units", colSpan: 3, center: true },
  },
];

// --- 2. THE COMPONENT ---
export default function BudgetEntryPortal() {
  // this near the top of  BudgetEntryPortal component
  const [activeTab, setActiveTab] = useState("entry"); // Controls the tabs
  const [isLocked, setIsLocked] = useState(true); // Default to locked for safety!

  // STATE: Stores pure strings directly from the keyboard
  const [formData, setFormData] = useState({});

  // >>> INJECT LOG 1: THE WATCHERS <<<
  useEffect(() => {
    console.log("📊 [STATE UPDATE] Form Data Dictionary changed:", formData);
  }, [formData]);

  useEffect(() => {
    console.log(
      `🛡️ [UI STATE] Tab: ${activeTab} | Security Lock: ${isLocked ? "LOCKED" : "UNLOCKED"}`,
    );
  }, [activeTab, isLocked]);

  // WRITER: Saves user input to state
  const handleInputChange = (rowId, monthIndex, value) => {
    console.log(`⌨️ [USER INPUT] Typing in Row: ${rowId}, Month: ${monthIndex}, Value: "${value}"`);
    if (isLocked) {
      console.log("❌ [SECURITY BLOCKED] Edit rejected because the board is locked.");
      return;
    }
    console.log("✅ [STATE WRITE] Updating formData dictionary in memory...");
    setFormData((prev) => ({
      ...prev,
      [rowId]: {
        ...(prev[rowId] || {}),
        [monthIndex]: value,
      },
    }));

    console.log("Updated formData:", {
      ...formData,
      [rowId]: { ...(formData[rowId] || {}), [monthIndex]: value },
    });
  };

  // VERTICAL MATH: Adds up rows if they have a 'sumOf' array
  const getVerticalValue = (row, monthIndex) => {
    if (!row.sumOf) {
      return formData[row.id]?.[monthIndex] ?? "";
    }

    let total = 0;
    let hasData = false;

    row.sumOf.forEach((dependencyId) => {
      // If a row is summing up OTHER sum rows (like the Grand Total), recursively call it!
      const dependencyRow =
        productRowConfigs.find((r) => r.id === dependencyId) ||
        rowConfigs.find((r) => r.id === dependencyId);

      let cellValue;
      if (dependencyRow && dependencyRow.sumOf) {
        cellValue = getVerticalValue(dependencyRow, monthIndex); // Recursive math
      } else {
        cellValue = formData[dependencyId]?.[monthIndex]; // Standard lookup
      }

      if (cellValue !== undefined && cellValue !== "") {
        // >>> INJECT LOG 3: THE MATH ENGINE <<<
        console.log(`🧮 [MATH] Row ${row.id} (Month ${monthIndex}): Adding ${cellValue} to total.`);
        total += Number(cellValue);
        hasData = true;
      }
    });

    return hasData ? total : "";
  };

  // HORIZONTAL MATH: Adds up the horizontal halves using the vertical math
  const getHorizontalTotals = (row) => {
    let h1 = 0;
    let h2 = 0;

    for (let i = 0; i < 6; i++) h1 += Number(getVerticalValue(row, i)) || 0;
    for (let i = 6; i < 12; i++) h2 += Number(getVerticalValue(row, i)) || 0;

    return [h1, h2, h1 + h2];
  };

  // ==========================================
  // PIXEL-PERFECT EXCEL EXPORT ENGINE
  // ==========================================
  const handleExportToExcel = async () => {
    console.log("🚀 [EXCEL EXPORT] 1. Initializing Workbook and Setting Columns...");
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("Budget 2026-2027");

    // 1. Column Widths
    sheet.columns = [
      { width: 16 }, // A: Sidebar
      { width: 18 },
      { width: 22 },
      { width: 25 }, // B, C, D: Labels
      { width: 12 },
      { width: 12 },
      { width: 12 },
      { width: 12 },
      { width: 12 },
      { width: 12 },
      { width: 12 },
      { width: 12 },
      { width: 12 },
      { width: 12 },
      { width: 12 },
      { width: 12 },
      { width: 15 },
      { width: 15 },
      { width: 15 },
    ];
    console.log("🚀 [EXCEL EXPORT] 2. Building Top Headers...");

    // ==========================================
    // FIX: ADD MAIN PAGE TITLE AT THE TOP
    // ==========================================
    const mainTitleRow = sheet.addRow([
      "",
      "Profit and loss statements (By business segment)",
    ]);
    mainTitleRow.font = { bold: true, size: 12, color: { argb: "FF1F2937" } }; // Dark gray to match UI
    // We don't add borders to the title row so it looks clean!

    sheet.addRow([]); // Blank spacer row to give it breathing room

    // 2. Build the Headers (These are now Rows 3, 4, and 5)
    sheet.addRow([
      "",
      "Year",
      "",
      "",
      "2026",
      "2026",
      "2026",
      "2026",
      "2026",
      "2026",
      "2026",
      "2026",
      "2026",
      "2027",
      "2027",
      "2027",
      "1st Half",
      "2nd Half",
      "Year Total",
    ]);
    sheet.mergeCells("B3:D3");

    sheet.addRow([
      "",
      "Month",
      "",
      "",
      "APR",
      "MAY",
      "JUN",
      "JUL",
      "AUG",
      "SEP",
      "OCT",
      "NOV",
      "DEC",
      "JAN",
      "FEB",
      "MAR",
      "",
      "",
      "",
    ]);
    sheet.mergeCells("B4:D4");

    sheet.addRow([
      "",
      "Actual / Forecast",
      "",
      "",
      "budget",
      "budget",
      "budget",
      "budget",
      "budget",
      "budget",
      "budget",
      "budget",
      "budget",
      "budget",
      "budget",
      "budget",
      "",
      "",
      "",
    ]);
    sheet.mergeCells("B5:D5");

    // 3. Process Table Engine
    const processTable = (configArray, isProductTable, sidebarTitle) => {
      console.log(`🚀 [EXCEL EXPORT] 3. Processing Table Engine for: ${sidebarTitle}`);
      let previousRowWasDashed = false;
      const mergeQueue = [];
      const startRow = sheet.rowCount + 1;

      configArray.forEach((row) => {
        const rowData = [""]; // Leave Col A empty for the Sidebar

        // Inject Labels
        rowData.push(row.c1?.text?.replace(/\n/g, " ") || "");
        rowData.push(row.c2?.text?.replace(/\n/g, " ") || "");
        rowData.push(
          isProductTable ? row.c3?.text?.replace(/\n/g, " ") || "" : "",
        );

        // Inject Data Math
        for (let i = 0; i < 12; i++) {
          const val = getVerticalValue(row, i);
          rowData.push(val !== "" ? Number(val) : null);
        }

        // Inject Total Math
        const totals = getHorizontalTotals(row);
        rowData.push(totals[0] || null, totals[1] || null, totals[2] || null);

        const excelRow = sheet.addRow(rowData);
        const rNum = excelRow.number;

        // HORIZONTAL MERGE LOGIC
        if (!isProductTable) {
          if (row.isTotal) {
            if (row.c1 && row.c2) {
              mergeQueue.push([rNum, 3, rNum, 4]); // Only merge C and D
            } else {
              mergeQueue.push([rNum, 2, rNum, 4]); // Merge B, C, D
            }
          } else {
            // Non-Total Rows (Fixes "Other gains")
            if (row.c1 && row.c1.colSpan) {
              mergeQueue.push([rNum, 2, rNum, 4]);
            } else if (row.c2) {
              mergeQueue.push([rNum, 3, rNum, 4]);
            }
          }
        } else {
          // Table 2 Logic
          if (row.c2 && row.c2.colSpan) {
            mergeQueue.push([rNum, 3, rNum, 4]);
          } else if (row.c1 && row.c1.colSpan) {
            mergeQueue.push([rNum, 2, rNum, 4]);
          }
        }

        // VERTICAL MERGE LOGIC
        if (row.c1 && row.c1.rowSpan > 1)
          mergeQueue.push([rNum, 2, rNum + row.c1.rowSpan - 1, 2]);
        if (row.c2 && row.c2.rowSpan > 1)
          mergeQueue.push([rNum, 3, rNum + row.c2.rowSpan - 1, 3]);

        // Backgrounds & Fonts
        if (row.isTotal || row.sumOf || (row.c3 && row.c3.text === "Total")) {
          excelRow.font = { bold: true };
          excelRow.fill = {
            type: "pattern",
            pattern: "solid",
            fgColor: { argb: "FFF3F4F6" },
          };
        }

        // Draw smart borders
        const topStyle = previousRowWasDashed ? "dotted" : "thin";
        const bottomStyle = row.isDashed ? "dotted" : "thin";

        excelRow.eachCell({ includeEmpty: true }, (cell, colNumber) => {
          if (colNumber <= 19) {
            cell.border = {
              top: { style: topStyle },
              left: { style: "thin" },
              bottom: { style: bottomStyle },
              right: { style: "thin" },
            };

            if (colNumber > 4) {
              cell.alignment = { vertical: "middle", horizontal: "right" };
              if (typeof cell.value === "number") cell.numFmt = "#,##0";
            } else {
              cell.alignment = {
                vertical: "middle",
                horizontal:
                  row.isTotal || (row.c1 && row.c1.center) ? "center" : "left",
                wrapText: true,
              };
            }
          }
        });

        previousRowWasDashed = row.isDashed || false;
      });

      // Execute all merges safely
      mergeQueue.forEach(([r1, c1, r2, c2]) => {
        try {
          sheet.mergeCells(r1, c1, r2, c2);
        } catch {}
      });

      // THE CLEAN SIDEBAR
      const endRow = sheet.rowCount;
      console.log(`🚀 [EXCEL EXPORT] 4. SIDEBAR MAGIC for '${sidebarTitle}':`);
      console.log(`   ↳ Merging Column A vertically from Row ${startRow} down to Row ${endRow}.`);
      console.log(`   ↳ Applying bold text, center alignment, and white background to hide ghost lines.`);
      sheet.mergeCells(startRow, 1, endRow, 1);

      const sidebarCell = sheet.getCell(startRow, 1);
      sidebarCell.value = sidebarTitle;
      sidebarCell.font = { bold: true, size: 11 };
      sidebarCell.alignment = {
        vertical: "middle",
        horizontal: "center",
        wrapText: true,
      };
      sidebarCell.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FFFFFFFF" },
      };

      sidebarCell.border = {
        top: { style: "thin" },
        left: { style: "thin" },
        bottom: { style: "thin" },
        right: { style: "thin" },
      };
    };

    // 4. Run the Engine!
    processTable(rowConfigs, false, "Products + Parts");

    // Add spacer row between tables
    const spacer = sheet.addRow([]);
    spacer.eachCell({ includeEmpty: true }, (cell, colNumber) => {
      if (colNumber <= 19)
        cell.border = { top: { style: "thin" }, bottom: { style: "thin" } };
    });

    processTable(productRowConfigs, true, "Product");

    // Final Header Polish (Shifted to target rows 3, 4, 5)
    [3, 4, 5].forEach((rowIndex) => {
      const row = sheet.getRow(rowIndex);
      row.font = { bold: true };
      row.alignment = { horizontal: "center", vertical: "middle" };
      row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
        if (colNumber > 1 && colNumber <= 19)
          cell.border = {
            top: { style: "thin" },
            left: { style: "thin" },
            bottom: { style: "thin" },
            right: { style: "thin" },
          };
      });
    });

    // 5. Download
    console.log("🚀 [EXCEL EXPORT] 5. Compiling Binary Data and Triggering Browser Download...");
    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });
    saveAs(blob, "Budget_Report_2026.xlsx");
  };

  return (
    <div className="min-h-screen bg-gray-50 p-8 font-sans text-gray-900">
      <div className="max-w-[1600px] mx-auto bg-white p-6 rounded-xl shadow-sm border border-gray-200 overflow-hidden">
        {/* 1. TAB NAVIGATION BAR */}
        <div className="mb-6 ml-32 flex justify-between items-center pr-8 border-b border-gray-200 pb-4">
          <div className="flex gap-8">
            <button
              onClick={() => setActiveTab("entry")}
              className={`text-lg font-bold pb-2 border-b-2 transition-colors ${
                activeTab === "entry"
                  ? "text-blue-600 border-blue-600"
                  : "text-gray-400 border-transparent hover:text-gray-600"
              }`}
            >
              Budget Entry
            </button>
            <button
              onClick={() => setActiveTab("dashboard")}
              className={`text-lg font-bold pb-2 border-b-2 transition-colors ${
                activeTab === "dashboard"
                  ? "text-blue-600 border-blue-600"
                  : "text-gray-400 border-transparent hover:text-gray-600"
              }`}
            >
              Admin Dashboard
            </button>
          </div>
        </div>
        {/* END OF TAB NAVIGATION BAR */}

        {activeTab === "entry" && (
          <div className="ml-32 pr-8 animate-fade-in pb-10">
            {/* CORRECTED Header & Export Button */}
            <div className="mb-6 flex justify-between items-center">
              <div>
                {/* <h2 className="text-2xl font-bold text-gray-800">
                  Budget Data Entry
                </h2> */}
                <div className="text-2xl font-medium text-gray-500 mt-1">
                  Profit and loss statements (By business segment)
                </div>
              </div>
              <button
                onClick={handleExportToExcel}
                className="bg-green-600 hover:bg-green-700 text-white px-5 py-2 rounded shadow text-sm font-semibold transition-colors"
              >
                Export to Excel
              </button>
            </div>

            {/* Tables Container */}
            <div className="w-full overflow-x-auto pb-6 excel-scrollbar">
              <div className="flex flex-col gap-16 min-w-max">
                {/* ======================================= */}
                {/* TABLE 1: PRODUCTS + PARTS               */}
                {/* ======================================= */}
                <div className="flex items-start">
                  <div className="w-32 pt-28 pr-4 text-sm font-semibold text-right whitespace-nowrap sticky left-0 bg-white z-10">
                    Products + Parts
                  </div>
                  <div className="flex-1">
                    <table className="w-full border-collapse text-[13px] border-2 border-black bg-white">
                      <thead className="text-black">
                        <tr className="border-b border-black">
                          <th
                            colSpan={2}
                            className="p-2 border-r border-black font-normal w-96 text-center"
                          >
                            Year
                          </th>
                          {Array.from({ length: 9 }).map((_, i) => (
                            <th
                              key={`2026-${i}`}
                              className="p-1 border-r border-black font-normal min-w-[65px] text-center"
                            >
                              2026
                            </th>
                          ))}
                          {Array.from({ length: 3 }).map((_, i) => (
                            <th
                              key={`2027-${i}`}
                              className="p-1 border-r border-black font-normal min-w-[65px] text-center"
                            >
                              2027
                            </th>
                          ))}
                          <th className="p-1 border-r border-black font-normal min-w-[80px] text-center">
                            1st
                            <br />
                            Half
                          </th>
                          <th className="p-1 border-r border-black font-normal min-w-[80px] text-center">
                            2nd
                            <br />
                            Half
                          </th>
                          <th className="p-1 font-normal min-w-[80px] text-center">
                            Year
                            <br />
                            Total
                          </th>
                        </tr>
                        <tr className="border-b border-black">
                          <th
                            colSpan={2}
                            className="p-2 border-r border-black font-normal text-center"
                          >
                            Month
                          </th>
                          {[
                            "APR",
                            "MAY",
                            "JUN",
                            "JUL",
                            "AUG",
                            "SEP",
                            "Oct",
                            "NOV",
                            "DEC",
                            "JAN",
                            "FEB",
                            "MAR",
                          ].map((month) => (
                            <th
                              key={month}
                              className="p-1 border-r border-black font-normal uppercase text-center"
                            >
                              {month}
                            </th>
                          ))}
                          <th className="p-1 border-r border-black font-normal bg-gray-50"></th>
                          <th className="p-1 border-r border-black font-normal bg-gray-50"></th>
                          <th className="p-1 font-normal bg-gray-50"></th>
                        </tr>
                        <tr className="border-b-2 border-black">
                          <th
                            colSpan={2}
                            className="p-2 border-r border-black font-normal text-center"
                          >
                            Actual / Forecast
                          </th>
                          {Array.from({ length: 12 }).map((_, i) => (
                            <th
                              key={`budget-${i}`}
                              className="p-1 border-r border-black font-normal text-gray-500 text-center"
                            >
                              budget
                            </th>
                          ))}
                          <th className="p-1 border-r border-black font-normal bg-gray-100"></th>
                          <th className="p-1 border-r border-black font-normal bg-gray-100"></th>
                          <th className="p-1 font-normal bg-gray-100"></th>
                        </tr>
                      </thead>
                      <tbody>
                        {rowConfigs.map((row) => (
                          <tr
                            key={row.id}
                            className={`border-black hover:bg-blue-50/30 transition-colors ${row.isDashed ? "border-b border-dashed" : "border-b border-solid"}`}
                          >
                            {row.c1 && (
                              <td
                                rowSpan={row.c1.rowSpan || 1}
                                colSpan={row.c1.colSpan || 1}
                                className={`p-1 border-black text-left whitespace-pre-wrap align-top ${row.c1.center ? "text-center" : "pl-2"} ${row.c1.colSpan === 2 ? "border-r" : "border-r border-solid"}`}
                              >
                                {row.c1.text}
                              </td>
                            )}
                            {row.c2 && (
                              <td
                                rowSpan={row.c2.rowSpan || 1}
                                colSpan={row.c2.colSpan || 1}
                                className={`p-1 border-r border-solid border-black text-left whitespace-pre-wrap align-top ${row.c2.center ? "text-center" : "pl-2"}`}
                              >
                                {row.c2.text}
                              </td>
                            )}
                            {/* MONTHLY INPUTS */}
                            {Array.from({ length: 12 }).map((_, i) => {
                              const cellValue = getVerticalValue(row, i);
                              return (
                                <td
                                  key={`data-${row.id}-${i}`}
                                  className={`p-0 border-r border-solid border-black ${row.sumOf || row.isTotal ? "bg-gray-100" : "bg-white"}`}
                                >
                                  <input
                                    type="number"
                                    value={cellValue}
                                    onChange={(e) =>
                                      handleInputChange(
                                        row.id,
                                        i,
                                        e.target.value,
                                      )
                                    }
                                    /* UPDATE THE CLASSNAME TO SHOW THE RED LOCK CURSOR */
                                    className={`w-full h-full p-1 text-right outline-none bg-transparent transition-colors
                                ${isLocked || !!row.sumOf || row.isTotal ? "cursor-not-allowed text-gray-500" : "focus:ring-1 focus:ring-blue-500 focus:bg-white"}
                                `}
                                    placeholder="0"
                                    /* ADD 'isLocked ||' TO YOUR EXISTING DISABLED RULES */
                                    disabled={
                                      isLocked ||
                                      !!row.sumOf ||
                                      row.isTotal ||
                                      (row.c3 && row.c3.text === "Total")
                                    }
                                  />
                                </td>
                              );
                            })}
                            {/* HORIZONTAL TOTALS */}
                            {getHorizontalTotals(row).map((totalValue, i) => (
                              <td
                                key={`total-${row.id}-${i}`}
                                className={`p-0 border-solid border-black bg-gray-100 ${i < 2 ? "border-r" : ""}`}
                              >
                                <input
                                  type="text"
                                  className="w-full h-full p-1 text-right outline-none bg-transparent font-semibold text-gray-700"
                                  value={
                                    totalValue === 0
                                      ? ""
                                      : totalValue.toLocaleString("en-IN")
                                  }
                                  disabled
                                />
                              </td>
                            ))}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>

                {/* ======================================= */}
                {/* TABLE 2: PRODUCT                        */}
                {/* ======================================= */}
                <div className="flex items-start">
                  <div className="w-32 pt-28 pr-4 text-sm font-semibold text-right whitespace-nowrap sticky left-0 bg-white z-10">
                    Product
                  </div>
                  <div className="flex-1">
                    <table className="w-full border-collapse text-[13px] border-2 border-black bg-white">
                      <thead className="text-black">
                        {/* <tr className="border-b border-black">
                      <th
                        colSpan={3}
                        className="p-2 border-r border-black font-normal w-96 text-center"
                      >
                        Year
                      </th>
                      {Array.from({ length: 9 }).map((_, i) => (
                        <th
                          key={`2026-${i}`}
                          className="p-1 border-r border-black font-normal min-w-[65px] text-center"
                        >
                          2026
                        </th>
                      ))}
                      {Array.from({ length: 3 }).map((_, i) => (
                        <th
                          key={`2027-${i}`}
                          className="p-1 border-r border-black font-normal min-w-[65px] text-center"
                        >
                          2027
                        </th>
                      ))}
                      <th className="p-1 border-r border-black font-normal min-w-[80px] text-center">
                        1st
                        <br />
                        Half
                      </th>
                      <th className="p-1 border-r border-black font-normal min-w-[80px] text-center">
                        2nd
                        <br />
                        Half
                      </th>
                      <th className="p-1 font-normal min-w-[80px] text-center">
                        Year
                        <br />
                        Total
                      </th>
                    </tr>
                    <tr className="border-b border-black">
                      <th
                        colSpan={3}
                        className="p-2 border-r border-black font-normal text-center"
                      >
                        Month
                      </th>
                      {[
                        "APR",
                        "MAY",
                        "JUN",
                        "JUL",
                        "AUG",
                        "SEP",
                        "Oct",
                        "NOV",
                        "DEC",
                        "JAN",
                        "FEB",
                        "MAR",
                      ].map((month) => (
                        <th
                          key={month}
                          className="p-1 border-r border-black font-normal uppercase text-center"
                        >
                          {month}
                        </th>
                      ))}
                      <th className="p-1 border-r border-black font-normal bg-gray-50"></th>
                      <th className="p-1 border-r border-black font-normal bg-gray-50"></th>
                      <th className="p-1 font-normal bg-gray-50"></th>
                    </tr>
                    <tr className="border-b-2 border-black">
                      <th
                        colSpan={3}
                        className="p-2 border-r border-black font-normal text-center"
                      >
                        Actual / Forecast
                      </th>
                      {Array.from({ length: 12 }).map((_, i) => (
                        <th
                          key={`budget-${i}`}
                          className="p-1 border-r border-black font-normal text-gray-500 text-center"
                        >
                          budget
                        </th>
                      ))}
                      <th className="p-1 border-r border-black font-normal bg-gray-100"></th>
                      <th className="p-1 border-r border-black font-normal bg-gray-100"></th>
                      <th className="p-1 font-normal bg-gray-100"></th>
                    </tr> */}
                      </thead>
                      <tbody>
                        {productRowConfigs.map((row) => (
                          <tr
                            key={row.id}
                            className={`border-black hover:bg-blue-50/30 transition-colors ${row.isDashed ? "border-b border-dashed" : "border-b border-solid"}`}
                          >
                            {row.c1 && (
                              <td
                                rowSpan={row.c1.rowSpan || 1}
                                colSpan={row.c1.colSpan || 1}
                                className={`p-1 border-black text-left whitespace-pre-wrap align-top ${row.c1.center ? "text-center" : "pl-2"} ${row.c1.colSpan ? "border-r" : "border-r border-solid"}`}
                              >
                                {row.c1.text}
                              </td>
                            )}
                            {row.c2 && (
                              <td
                                rowSpan={row.c2.rowSpan || 1}
                                colSpan={row.c2.colSpan || 1}
                                className={`p-1 border-black text-left whitespace-pre-wrap align-top ${row.c2.center ? "text-center" : "pl-2"} ${row.c2.colSpan ? "border-r" : "border-r border-solid"}`}
                              >
                                {row.c2.text}
                              </td>
                            )}
                            {row.c3 && (
                              <td
                                rowSpan={row.c3.rowSpan || 1}
                                colSpan={row.c3.colSpan || 1}
                                className={`p-1 border-r border-solid border-black text-left whitespace-pre-wrap ${row.c3.center ? "text-center" : "pl-2"}`}
                              >
                                {row.c3.text}
                              </td>
                            )}
                            {/* MONTHLY INPUTS */}
                            {Array.from({ length: 12 }).map((_, i) => {
                              const cellValue = getVerticalValue(row, i);
                              return (
                                <td
                                  key={`data-${row.id}-${i}`}
                                  className={`p-0 border-r border-solid border-black ${row.sumOf || (row.c3 && row.c3.text === "Total") ? "bg-gray-100" : "bg-white"}`}
                                >
                                  <input
                                    type="number"
                                    value={cellValue}
                                    onChange={(e) =>
                                      handleInputChange(
                                        row.id,
                                        i,
                                        e.target.value,
                                      )
                                    }
                                    /* UPDATE THIS CLASSNAME */
                                    className={`w-full h-full p-1 text-right outline-none bg-transparent transition-colors
                                    ${isLocked || !!row.sumOf || row.isTotal || (row.c3 && row.c3.text === "Total") ? "cursor-not-allowed text-gray-500" : "focus:ring-1 focus:ring-blue-500 focus:bg-white"}
                                    `}
                                    placeholder="0"
                                    /* UPDATE THIS DISABLED RULE */
                                    disabled={
                                      isLocked ||
                                      !!row.sumOf ||
                                      row.isTotal ||
                                      (row.c3 && row.c3.text === "Total")
                                    }
                                  />
                                </td>
                              );
                            })}
                            {/* HORIZONTAL TOTALS */}
                            {getHorizontalTotals(row).map((totalValue, i) => (
                              <td
                                key={`total-${row.id}-${i}`}
                                className={`p-0 border-solid border-black bg-gray-100 ${i < 2 ? "border-r" : ""}`}
                              >
                                <input
                                  type="text"
                                  className="w-full h-full p-1 text-right outline-none bg-transparent font-semibold text-gray-700"
                                  value={
                                    totalValue === 0
                                      ? ""
                                      : totalValue.toLocaleString("en-IN")
                                  }
                                  disabled
                                />
                              </td>
                            ))}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              </div>
            </div>
          </div>
        )}

        {/* 2. DASHBOARD TAB CONTENT */}
        {/* FIXED: Placed this block outside the flex header so it stacks vertically */}
        {activeTab === "dashboard" && (
          <div className="ml-32 pr-8 animate-fade-in pb-10">
            <h2 className="text-2xl font-bold text-gray-800 mb-6">
              Control Center
            </h2>
            <div className="bg-white p-6 rounded-xl border border-gray-200 shadow-sm max-w-md">
              <h3 className="text-lg font-bold text-gray-800 mb-2">
                Budget Entry Access
              </h3>
              <p className="text-sm text-gray-500 mb-6">
                Lock the budget to prevent accidental edits. Unlock to allow
                data entry.
              </p>
              <div
                className={`flex items-center justify-between p-5 rounded-lg border transition-colors ${
                  isLocked
                    ? "bg-red-50 border-red-100"
                    : "bg-green-50 border-green-100"
                }`}
              >
                <div className="flex items-center gap-4">
                  <span className="text-3xl">{isLocked ? "🔒" : "🔓"}</span>
                  <div>
                    <div
                      className={`font-bold text-lg ${
                        isLocked ? "text-red-800" : "text-green-800"
                      }`}
                    >
                      {isLocked ? "Budget is Locked" : "Budget is Unlocked"}
                    </div>
                    <div
                      className={`text-sm ${
                        isLocked ? "text-red-600" : "text-green-600"
                      }`}
                    >
                      {isLocked
                        ? "View-only mode active"
                        : "Editing mode active"}
                    </div>
                  </div>
                </div>
                <button
                  onClick={() => setIsLocked(!isLocked)}
                  className={`relative inline-flex h-7 w-14 items-center rounded-full transition-colors focus:outline-none shadow-inner ${
                    isLocked ? "bg-red-500" : "bg-green-500"
                  }`}
                >
                  <span
                    className={`inline-block h-5 w-5 transform rounded-full bg-white transition-transform shadow ${
                      isLocked ? "translate-x-8" : "translate-x-1"
                    }`}
                  />
                </button>
              </div>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}
