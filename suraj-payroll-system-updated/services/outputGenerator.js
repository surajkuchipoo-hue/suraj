const ExcelJS = require("exceljs");
const path = require("path");
const fs = require("fs");

async function generateOutputExcel(payrollData, errorRows = []) {
  const workbook = new ExcelJS.Workbook();

  /*
  =========================
  PAYROLL SHEET
  =========================
  */
  const payrollSheet = workbook.addWorksheet("Payroll");

  payrollSheet.columns = [
    { header: "S.No", key: "sno", width: 10 },
    { header: "Employee ID", key: "employeeId", width: 20 },
    { header: "Employee Name", key: "employeeName", width: 30 },
    { header: "Category", key: "category", width: 15 },
    { header: "Basic Salary", key: "basicSalary", width: 18 },
    { header: "Present Days", key: "presentDays", width: 15 },
    { header: "Worked Hours", key: "workedHours", width: 15 },
    { header: "OT Hours", key: "otHours", width: 15 },
    { header: "OT Amount", key: "otAmount", width: 18 },
    { header: "Refreshment", key: "refreshment", width: 18 },
    { header: "Gross Salary", key: "grossSalary", width: 18 }
  ];

  payrollData.forEach((row) => {
    payrollSheet.addRow(row);
  });

  payrollSheet.getRow(1).font = { bold: true };

  /*
  =========================
  SUMMARY SHEET
  =========================
  */
  const summarySheet = workbook.addWorksheet("Summary");

  let totalEmployees = 0;
  let totalSalary = 0;
  let totalOT = 0;
  let totalRefreshment = 0;

  payrollData.forEach((row) => {
    totalEmployees++;
    totalSalary += Number(row.grossSalary || 0);
    totalOT += Number(row.otAmount || 0);
    totalRefreshment += Number(row.refreshment || 0);
  });

  summarySheet.addRow(["Total Employees", totalEmployees]);
  summarySheet.addRow(["Total OT Amount", totalOT]);
  summarySheet.addRow(["Total Refreshment", totalRefreshment]);
  summarySheet.addRow(["Total Gross Salary", totalSalary]);

  summarySheet.getColumn(1).width = 25;
  summarySheet.getColumn(2).width = 20;

  /*
  =========================
  ERROR SHEET
  =========================
  */
  const errorSheet = workbook.addWorksheet("Errors");

  errorSheet.columns = [
    { header: "Employee ID", key: "employeeId", width: 25 },
    { header: "Reason", key: "reason", width: 50 }
  ];

  errorRows.forEach((row) => {
    errorSheet.addRow(row);
  });

  errorSheet.getRow(1).font = { bold: true };

  /*
  ==================================
  SAVE FILE WITH UNIQUE NAME
  ==================================
  */
  const uniqueFileName = `payroll-output-${Date.now()}.xlsx`;
  const outputPath = path.join(__dirname, "../output", uniqueFileName);

  const dir = path.dirname(outputPath);
  if (!fs.existsSync(dir)){
    fs.mkdirSync(dir, { recursive: true });
  }

  await workbook.xlsx.writeFile(outputPath);
  return outputPath;
}

module.exports = {
  generateOutputExcel
};
