/**
 * Prebuilt Financial & Analytical 3D Workbooks
 */
(function (global) {
  function makeSheet(name, color, rows, cols, gridData, defaultFmt) {
    const cells = Array.from({ length: rows }, () =>
      Array.from({ length: cols }, () => ({ raw: "", fmt: defaultFmt || "auto" }))
    );

    for (let r = 0; r < gridData.length && r < rows; r++) {
      const rowData = gridData[r];
      for (let c = 0; c < rowData.length && c < cols; c++) {
        const entry = rowData[c];
        if (entry === null || entry === undefined) continue;
        if (typeof entry === "object") {
          cells[r][c] = { raw: String(entry.raw ?? ""), fmt: entry.fmt || defaultFmt || "auto" };
        } else {
          cells[r][c] = { raw: String(entry), fmt: r === 0 || c === 0 ? "auto" : (defaultFmt || "auto") };
        }
      }
    }

    return { name, color, rows, cols, cells };
  }

  function getPresetWorkbook(presetKey) {
    if (presetKey === "pnl") {
      return {
        title: "Financial_Model_2026.xlsx",
        recommendedMode: "pillars",
        sheets: [
          makeSheet("Revenue", "#22c55e", 7, 7, [
            ["Segment", "Q1 26", "Q2 26", "Q3 26", "Q4 26", "FY Total", "Avg Qtr"],
            ["Enterprise", 420, 485, 560, 690, "=SUM(B2:E2)", "=AVERAGE(B2:E2)"],
            ["Advisory", 260, 310, 340, 415, "=SUM(B3:E3)", "=AVERAGE(B3:E3)"],
            ["Trading", 310, 275, 390, 480, "=SUM(B4:E4)", "=AVERAGE(B4:E4)"],
            ["Asset Mgmt", 195, 225, 260, 315, "=SUM(B5:E5)", "=AVERAGE(B5:E5)"],
            ["Other", 85, 95, 110, 140, "=SUM(B6:E6)", "=AVERAGE(B6:E6)"],
            ["Total Rev", "=SUM(B2:B6)", "=SUM(C2:C6)", "=SUM(D2:D6)", "=SUM(E2:E6)", "=SUM(F2:F6)", "=AVERAGE(B7:E7)"]
          ], "currency"),
          makeSheet("Expenses", "#f59e0b", 7, 7, [
            ["Cost Line", "Q1 26", "Q2 26", "Q3 26", "Q4 26", "FY Total", "Avg Qtr"],
            ["Enterprise", 210, 230, 250, 285, "=SUM(B2:E2)", "=AVERAGE(B2:E2)"],
            ["Advisory", 170, 185, 195, 220, "=SUM(B3:E3)", "=AVERAGE(B3:E3)"],
            ["Trading", 240, 290, 260, 295, "=SUM(B4:E4)", "=AVERAGE(B4:E4)"],
            ["Asset Mgmt", 110, 118, 125, 138, "=SUM(B5:E5)", "=AVERAGE(B5:E5)"],
            ["Other", 115, 108, 98, 95, "=SUM(B6:E6)", "=AVERAGE(B6:E6)"],
            ["Total Cost", "=SUM(B2:B6)", "=SUM(C2:C6)", "=SUM(D2:D6)", "=SUM(E2:E6)", "=SUM(F2:F6)", "=AVERAGE(B7:E7)"]
          ], "currency"),
          makeSheet("Net Income", "#38bdf8", 7, 7, [
            ["Net Profit", "Q1 26", "Q2 26", "Q3 26", "Q4 26", "FY Profit", "Margin %"],
            ["Enterprise", "=Revenue!B2-Expenses!B2", "=Revenue!C2-Expenses!C2", "=Revenue!D2-Expenses!D2", "=Revenue!E2-Expenses!E2", "=SUM(B2:E2)", { raw: "=F2/Revenue!F2", fmt: "percent" }],
            ["Advisory", "=Revenue!B3-Expenses!B3", "=Revenue!C3-Expenses!C3", "=Revenue!D3-Expenses!D3", "=Revenue!E3-Expenses!E3", "=SUM(B3:E3)", { raw: "=F3/Revenue!F3", fmt: "percent" }],
            ["Trading", "=Revenue!B4-Expenses!B4", "=Revenue!C4-Expenses!C4", "=Revenue!D4-Expenses!D4", "=Revenue!E4-Expenses!E4", "=SUM(B4:E4)", { raw: "=F4/Revenue!F4", fmt: "percent" }],
            ["Asset Mgmt", "=Revenue!B5-Expenses!B5", "=Revenue!C5-Expenses!C5", "=Revenue!D5-Expenses!D5", "=Revenue!E5-Expenses!E5", "=SUM(B5:E5)", { raw: "=F5/Revenue!F5", fmt: "percent" }],
            ["Other", "=Revenue!B6-Expenses!B6", "=Revenue!C6-Expenses!C6", "=Revenue!D6-Expenses!D6", "=Revenue!E6-Expenses!E6", "=SUM(B6:E6)", { raw: "=F6/Revenue!F6", fmt: "percent" }],
            ["Total Net", "=SUM(B2:B6)", "=SUM(C2:C6)", "=SUM(D2:D6)", "=SUM(E2:E6)", "=SUM(F2:F6)", { raw: "=F7/Revenue!F7", fmt: "percent" }]
          ], "currency")
        ]
      };
    }

    if (presetKey === "lbo") {
      return {
        title: "LBO_3Statement_Returns_3D.xlsx",
        recommendedMode: "stacked",
        sheets: [
          makeSheet("Operating", "#22c55e", 7, 7, [
            ["Operating ($M)", "Yr 1", "Yr 2", "Yr 3", "Yr 4", "Yr 5", "5Y Total"],
            ["Revenue", 400, 448, 502, 562, 630, "=SUM(B2:F2)"],
            ["COGS & OpEx", 280, 309, 341, 377, 416, "=SUM(B3:F3)"],
            ["EBITDA", "=B2-B3", "=C2-C3", "=D2-D3", "=E2-E3", "=F2-F3", "=SUM(B4:F4)"],
            [
              "EBITDA Margin",
              { raw: "=B4/B2", fmt: "percent" },
              { raw: "=C4/C2", fmt: "percent" },
              { raw: "=D4/D2", fmt: "percent" },
              { raw: "=E4/E2", fmt: "percent" },
              { raw: "=F4/F2", fmt: "percent" },
              { raw: "=G4/G2", fmt: "percent" }
            ],
            ["CapEx & Tax", 36, 41, 47, 53, 60, "=SUM(B6:F6)"],
            ["Unlevered FCF", "=B4-B6", "=C4-C6", "=D4-D6", "=E4-E6", "=F4-F6", "=SUM(B7:F7)"]
          ], "currency"),
          makeSheet("Debt Schedule", "#f59e0b", 7, 7, [
            ["Debt Sched ($M)", "Yr 1", "Yr 2", "Yr 3", "Yr 4", "Yr 5", "5Y Summary"],
            ["Beg Debt", 600, "=B6", "=C6", "=D6", "=E6", "=B2"],
            ["Interest (7%)", "=ROUND(B2*0.07,1)", "=ROUND(C2*0.07,1)", "=ROUND(D2*0.07,1)", "=ROUND(E2*0.07,1)", "=ROUND(F2*0.07,1)", "=SUM(B3:F3)"],
            ["Cash Avail", "=Operating!B7-B3", "=Operating!C7-C3", "=Operating!D7-D3", "=Operating!E7-E3", "=Operating!F7-F3", "=SUM(B4:F4)"],
            ["Debt Paydown", "=MIN(B2,MAX(0,B4))", "=MIN(C2,MAX(0,C4))", "=MIN(D2,MAX(0,D4))", "=MIN(E2,MAX(0,E4))", "=MIN(F2,MAX(0,F4))", "=SUM(B5:F5)"],
            ["End Debt", "=B2-B5", "=C2-C5", "=D2-D5", "=E2-E5", "=F2-F5", "=F6"],
            [
              "Net Leverage",
              { raw: "=B6/Operating!B4", fmt: "multiple" },
              { raw: "=C6/Operating!C4", fmt: "multiple" },
              { raw: "=D6/Operating!D4", fmt: "multiple" },
              { raw: "=E6/Operating!E4", fmt: "multiple" },
              { raw: "=F6/Operating!F4", fmt: "multiple" },
              { raw: "=F6/Operating!F4", fmt: "multiple" }
            ]
          ], "currency"),
          makeSheet("Returns", "#38bdf8", 7, 7, [
            ["Returns ($M)", "Entry", "Yr 1", "Yr 2", "Yr 3", "Yr 4", "Yr 5 Exit"],
            ["Exit EV (8.0x)", 1100, "=Operating!B4*8.0", "=Operating!C4*8.0", "=Operating!D4*8.0", "=Operating!E4*8.0", "=Operating!F4*8.0"],
            ["Less: Debt", "='Debt Schedule'!B2", "='Debt Schedule'!B6", "='Debt Schedule'!C6", "='Debt Schedule'!D6", "='Debt Schedule'!E6", "='Debt Schedule'!F6"],
            ["Equity Value", "=B2-B3", "=C2-C3", "=D2-D3", "=E2-E3", "=F2-F3", "=G2-G3"],
            ["Sponsor CF", "=-B4", 0, 0, 0, 0, "=G4"],
            [
              "MOIC (x)",
              { raw: "=B4/$B$4", fmt: "multiple" },
              { raw: "=C4/$B$4", fmt: "multiple" },
              { raw: "=D4/$B$4", fmt: "multiple" },
              { raw: "=E4/$B$4", fmt: "multiple" },
              { raw: "=F4/$B$4", fmt: "multiple" },
              { raw: "=G4/$B$4", fmt: "multiple" }
            ],
            [
              "Exit IRR %",
              { raw: 0, fmt: "percent" },
              { raw: "=IF(C6>0,POWER(C6,1/1)-1,0)", fmt: "percent" },
              { raw: "=IF(D6>0,POWER(D6,1/2)-1,0)", fmt: "percent" },
              { raw: "=IF(E6>0,POWER(E6,1/3)-1,0)", fmt: "percent" },
              { raw: "=IF(F6>0,POWER(F6,1/4)-1,0)", fmt: "percent" },
              { raw: "=IFERROR(IRR(B5:G5),0)", fmt: "percent" }
            ]
          ], "currency")
        ]
      };
    }

    if (presetKey === "portfolio") {
      return {
        title: "Portfolio_Returns_3D.xlsx",
        recommendedMode: "pillars",
        sheets: [
          makeSheet("Returns %", "#10b981", 7, 7, [
            ["Asset Class", "Jan", "Feb", "Mar", "Apr", "May", "YTD Avg"],
            ["US Tech", 0.068, -0.024, 0.092, 0.045, 0.114, "=AVERAGE(B2:F2)"],
            ["S&P 500", 0.032, 0.011, 0.044, -0.018, 0.056, "=AVERAGE(B3:F3)"],
            ["Treasuries", -0.014, 0.021, 0.016, 0.029, -0.008, "=AVERAGE(B4:F4)"],
            ["Gold", 0.024, 0.041, -0.012, 0.063, 0.048, "=AVERAGE(B5:F5)"],
            ["Intl Equity", 0.019, -0.035, 0.038, 0.022, 0.041, "=AVERAGE(B6:F6)"],
            ["Portfolio", "=AVERAGE(B2:B6)", "=AVERAGE(C2:C6)", "=AVERAGE(D2:D6)", "=AVERAGE(E2:E6)", "=AVERAGE(F2:F6)", "=AVERAGE(B7:F7)"]
          ], "percent"),
          makeSheet("P&L ($K)", "#6366f1", 7, 7, [
            ["Allocation", "Jan", "Feb", "Mar", "Apr", "May", "Total P&L"],
            ["US Tech", "='Returns %'!B2*250", "='Returns %'!C2*250", "='Returns %'!D2*250", "='Returns %'!E2*250", "='Returns %'!F2*250", "=SUM(B2:F2)"],
            ["S&P 500", "='Returns %'!B3*400", "='Returns %'!C3*400", "='Returns %'!D3*400", "='Returns %'!E3*400", "='Returns %'!F3*400", "=SUM(B3:F3)"],
            ["Treasuries", "='Returns %'!B4*300", "='Returns %'!C4*300", "='Returns %'!D4*300", "='Returns %'!E4*300", "='Returns %'!F4*300", "=SUM(B4:F4)"],
            ["Gold", "='Returns %'!B5*150", "='Returns %'!C5*150", "='Returns %'!D5*150", "='Returns %'!E5*150", "='Returns %'!F5*150", "=SUM(B5:F5)"],
            ["Intl Equity", "='Returns %'!B6*200", "='Returns %'!C6*200", "='Returns %'!D6*200", "='Returns %'!E6*200", "='Returns %'!F6*200", "=SUM(B6:F6)"],
            ["Net P&L", "=SUM(B2:B6)", "=SUM(C2:C6)", "=SUM(D2:D6)", "=SUM(E2:E6)", "=SUM(F2:F6)", "=SUM(G2:G6)"]
          ], "currency")
        ]
      };
    }

    if (presetKey === "dcf") {
      return {
        title: "DCF_Valuation_Sensitivity_3D.xlsx",
        recommendedMode: "surface",
        sheets: [
          makeSheet("Enterprise Value", "#10b981", 8, 7, [
            ["WACC \\ Term g", "1.5% g", "2.0% g", "2.5% g", "3.0% g", "3.5% g", "4.0% g"],
            ["7.5% WACC", "=ROUND(120/(0.075-0.015),0)", "=ROUND(120/(0.075-0.020),0)", "=ROUND(120/(0.075-0.025),0)", "=ROUND(120/(0.075-0.030),0)", "=ROUND(120/(0.075-0.035),0)", "=ROUND(120/(0.075-0.040),0)"],
            ["8.5% WACC", "=ROUND(120/(0.085-0.015),0)", "=ROUND(120/(0.085-0.020),0)", "=ROUND(120/(0.085-0.025),0)", "=ROUND(120/(0.085-0.030),0)", "=ROUND(120/(0.085-0.035),0)", "=ROUND(120/(0.085-0.040),0)"],
            ["9.5% WACC", "=ROUND(120/(0.095-0.015),0)", "=ROUND(120/(0.095-0.020),0)", "=ROUND(120/(0.095-0.025),0)", "=ROUND(120/(0.095-0.030),0)", "=ROUND(120/(0.095-0.035),0)", "=ROUND(120/(0.095-0.040),0)"],
            ["10.5% WACC", "=ROUND(120/(0.105-0.015),0)", "=ROUND(120/(0.105-0.020),0)", "=ROUND(120/(0.105-0.025),0)", "=ROUND(120/(0.105-0.030),0)", "=ROUND(120/(0.105-0.035),0)", "=ROUND(120/(0.105-0.040),0)"],
            ["11.5% WACC", "=ROUND(120/(0.115-0.015),0)", "=ROUND(120/(0.115-0.020),0)", "=ROUND(120/(0.115-0.025),0)", "=ROUND(120/(0.115-0.030),0)", "=ROUND(120/(0.115-0.035),0)", "=ROUND(120/(0.115-0.040),0)"],
            ["12.5% WACC", "=ROUND(120/(0.125-0.015),0)", "=ROUND(120/(0.125-0.020),0)", "=ROUND(120/(0.125-0.025),0)", "=ROUND(120/(0.125-0.030),0)", "=ROUND(120/(0.125-0.035),0)", "=ROUND(120/(0.125-0.040),0)"],
            ["Avg EV ($M)", "=AVERAGE(B2:B7)", "=AVERAGE(C2:C7)", "=AVERAGE(D2:D7)", "=AVERAGE(E2:E7)", "=AVERAGE(F2:F7)", "=AVERAGE(G2:G7)"]
          ], "currency"),
          makeSheet("Equity Value", "#38bdf8", 8, 7, [
            ["Less $800M Debt", "1.5% g", "2.0% g", "2.5% g", "3.0% g", "3.5% g", "4.0% g"],
            ["7.5% WACC", "='Enterprise Value'!B2-800", "='Enterprise Value'!C2-800", "='Enterprise Value'!D2-800", "='Enterprise Value'!E2-800", "='Enterprise Value'!F2-800", "='Enterprise Value'!G2-800"],
            ["8.5% WACC", "='Enterprise Value'!B3-800", "='Enterprise Value'!C3-800", "='Enterprise Value'!D3-800", "='Enterprise Value'!E3-800", "='Enterprise Value'!F3-800", "='Enterprise Value'!G3-800"],
            ["9.5% WACC", "='Enterprise Value'!B4-800", "='Enterprise Value'!C4-800", "='Enterprise Value'!D4-800", "='Enterprise Value'!E4-800", "='Enterprise Value'!F4-800", "='Enterprise Value'!G4-800"],
            ["10.5% WACC", "='Enterprise Value'!B5-800", "='Enterprise Value'!C5-800", "='Enterprise Value'!D5-800", "='Enterprise Value'!E5-800", "='Enterprise Value'!F5-800", "='Enterprise Value'!G5-800"],
            ["11.5% WACC", "='Enterprise Value'!B6-800", "='Enterprise Value'!C6-800", "='Enterprise Value'!D6-800", "='Enterprise Value'!E6-800", "='Enterprise Value'!F6-800", "='Enterprise Value'!G6-800"],
            ["12.5% WACC", "='Enterprise Value'!B7-800", "='Enterprise Value'!C7-800", "='Enterprise Value'!D7-800", "='Enterprise Value'!E7-800", "='Enterprise Value'!F7-800", "='Enterprise Value'!G7-800"],
            ["Avg Equity ($M)", "=AVERAGE(B2:B7)", "=AVERAGE(C2:C7)", "=AVERAGE(D2:D7)", "=AVERAGE(E2:E7)", "=AVERAGE(F2:F7)", "=AVERAGE(G2:G7)"]
          ], "currency")
        ]
      };
    }

    if (presetKey === "volsurface") {
      return {
        title: "Implied_Vol_Surface_3D.xlsx",
        recommendedMode: "surface",
        sheets: [
          makeSheet("Vol Surface", "#06b6d4", 8, 8, [
            ["Strike \\ Exp", "1W", "1M", "3M", "6M", "1Y", "2Y", "5Y"],
            ["80% OTM", 0.42, 0.37, 0.33, 0.30, 0.28, 0.26, 0.25],
            ["90% OTM", 0.31, 0.28, 0.26, 0.24, 0.23, 0.22, 0.22],
            ["95% OTM", 0.23, 0.21, 0.20, 0.19, 0.19, 0.19, 0.20],
            ["100% ATM", 0.17, 0.16, 0.165, 0.17, 0.175, 0.18, 0.19],
            ["105% OTM", 0.21, 0.195, 0.19, 0.19, 0.195, 0.20, 0.21],
            ["110% OTM", 0.28, 0.25, 0.23, 0.22, 0.22, 0.225, 0.23],
            ["120% OTM", 0.38, 0.33, 0.29, 0.27, 0.255, 0.25, 0.255]
          ], "percent")
        ]
      };
    }

    // Blank workbook
    return {
      title: "Untitled_3D_Book.xlsx",
      recommendedMode: "pillars",
      sheets: [
        makeSheet("Sheet1", "#22c55e", 8, 7, [
          ["Item", "Col B", "Col C", "Col D", "Col E", "Total", ""],
          ["Row 1", 10, 25, 40, 30, "=SUM(B2:E2)", ""],
          ["Row 2", 20, 15, 35, 50, "=SUM(B3:E3)", ""],
          ["Row 3", 15, 30, 20, 45, "=SUM(B4:E4)", ""],
          ["Row 4", "", "", "", "", "", ""],
          ["Row 5", "", "", "", "", "", ""],
          ["Row 6", "", "", "", "", "", ""],
          ["Total", "=SUM(B2:B7)", "=SUM(C2:C7)", "=SUM(D2:D7)", "=SUM(E2:E7)", "=SUM(F2:F7)", ""]
        ], "number")
      ]
    };
  }

  global.ExcelPresets = {
    getPresetWorkbook,
    makeSheet
  };
})(typeof window !== "undefined" ? window : globalThis);
