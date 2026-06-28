const ExcelJS = require("exceljs");
const path = require("path");
const fs = require("fs");

async function downloadTemplate(req, res) {
  try {
    const workbook = new ExcelJS.Workbook();
    
    // 1. Employees Sheet
    const empSheet = workbook.addWorksheet("Employees");
    empSheet.columns = [
      { header: "S.No", key: "sno", width: 10 },
      { header: "Employee ID", key: "employeeId", width: 15 },
      { header: "Employee Name", key: "employeeName", width: 25 },
      { header: "Category", key: "category", width: 15 },
      { header: "Basic Salary", key: "basicSalary", width: 15 }
    ];
    empSheet.getRow(1).font = { bold: true };
    empSheet.addRow([1, "EMP001", "John Doe", "Staff", 25000]);
    empSheet.addRow([2, "EMP002", "Jane Smith", "Labour", 15000]);

    // 2. Attendance Sheet
    const attSheet = workbook.addWorksheet("Attendance");
    attSheet.columns = [
      { header: "Employee ID", key: "employeeId", width: 15 },
      { header: "Date", key: "date", width: 15 },
      { header: "Punch In", key: "punchIn", width: 12 },
      { header: "Punch Out", key: "punchOut", width: 12 }
    ];
    attSheet.getRow(1).font = { bold: true };
    attSheet.addRow(["EMP001", "2026-06-01", "08:30", "17:30"]);
    attSheet.addRow(["EMP002", "2026-06-01", "08:15", "20:30"]);

    const templatePath = path.join(__dirname, "../output/payroll-template.xlsx");
    
    const dir = path.dirname(templatePath);
    if (!fs.existsSync(dir)){
      fs.mkdirSync(dir, { recursive: true });
    }

    await workbook.xlsx.writeFile(templatePath);
    res.download(templatePath);
  } catch (error) {
    console.error("Template Error:", error);
    res.status(500).json({ success: false, message: error.message });
  }
}

module.exports = {
  downloadTemplate
};
