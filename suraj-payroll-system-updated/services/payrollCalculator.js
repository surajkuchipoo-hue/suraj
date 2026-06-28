const ExcelJS = require("exceljs");
const fs = require("fs");
const { generateOutputExcel } = require("./outputGenerator");

/*
=================================
UTILITY FUNCTIONS
=================================
*/
function parseTimeToMinutes(timeString) {
  if (!timeString || timeString === "-" || timeString === "") {
    return null;
  }

  const parts = timeString.toString().trim().split(":");
  if (parts.length !== 2) {
    return null;
  }

  const hours = Number(parts[0]);
  const minutes = Number(parts[1]);

  if (isNaN(hours) || isNaN(minutes)) {
    return null;
  }

  return hours * 60 + minutes;
}

function getMonthDays(month, year) {
  return new Date(year, month, 0).getDate();
}

function getDateObject(excelDate) {
  if (excelDate instanceof Date) {
    return excelDate;
  }
  return new Date(excelDate);
}

function isSunday(dateObj) {
  return dateObj.getDay() === 0;
}

function calculateOT(extraMinutes) {
  if (extraMinutes < 40) {
    return 0;
  }
  return Math.floor((extraMinutes - 40) / 60) + 1;
}

function round2(value) {
  return Number(value.toFixed(2));
}

/*
=================================
MAIN PROCESS
=================================
*/
async function processPayroll(req, res) {
  let uploadedFilePath = req.file ? req.file.path : null;

  try {
    if (!uploadedFilePath) {
      return res.status(400).json({
        success: false,
        message: "Excel file missing"
      });
    }

    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(uploadedFilePath);

    const employeeSheet = workbook.getWorksheet("Employees");
    const attendanceSheet = workbook.getWorksheet("Attendance");

    if (!employeeSheet || !attendanceSheet) {
      // Clean up file if sheets are missing
      if (fs.existsSync(uploadedFilePath)) fs.unlinkSync(uploadedFilePath);

      return res.status(400).json({
        success: false,
        message: "Required sheets ('Employees' or 'Attendance') missing"
      });
    }

    /*
    =====================
    EMPLOYEE DATA
    =====================
    */
    const employeeMap = {};
    employeeSheet.eachRow((row, rowNumber) => {
      if (rowNumber === 1) return;

      const empId = row.getCell(2).value;
      if (!empId) return;

      employeeMap[empId] = {
        sno: row.getCell(1).value,
        employeeId: empId,
        employeeName: row.getCell(3).value,
        category: row.getCell(4).value,
        basicSalary: Number(row.getCell(5).value || 0)
      };
    });

    /*
    =====================
    ATTENDANCE GROUPING
    =====================
    */
    const attendanceMap = {};
    attendanceSheet.eachRow((row, rowNumber) => {
      if (rowNumber === 1) return;

      const empId = row.getCell(1).value;
      if (!empId) return;

      if (!attendanceMap[empId]) {
        attendanceMap[empId] = [];
      }

      attendanceMap[empId].push({
        date: row.getCell(2).value,
        punchIn: row.getCell(3).value,
        punchOut: row.getCell(4).value
      });
    });

    const payrollData = [];
    const errorRows = [];

    /*
    =================================
    EMPLOYEE PAYROLL CALCULATION
    =================================
    */
    for (const empId in employeeMap) {
      const employee = employeeMap[empId];
      const attendance = attendanceMap[empId] || [];

      let presentDays = 0;
      let totalWorkedHours = 0;
      let totalOTHours = 0;
      let totalOTAmount = 0;
      let totalRefreshment = 0;
      let earnedSalary = 0;

      for (const row of attendance) {
        try {
          const dateObj = getDateObject(row.date);
          if (isNaN(dateObj.getTime())) {
            errorRows.push({
              employeeId: empId,
              reason: `Invalid Date Format: ${row.date}`
            });
            continue;
          }

          const punchIn = parseTimeToMinutes(row.punchIn);
          const punchOut = parseTimeToMinutes(row.punchOut);

          /* ABSENT OR MISSING PUNCH */
          if (punchIn === null || punchOut === null) {
            continue;
          }

          const month = dateObj.getMonth() + 1;
          const year = dateObj.getFullYear();
          const monthDays = getMonthDays(month, year);

          const perDaySalary = employee.basicSalary / monthDays;
          const perHourSalary = perDaySalary / 8;

          let normalMinutes = 0;
          let overtimeMinutes = 0;
          let overtimeHours = 0;
          let workedHours = 0;
          const sunday = isSunday(dateObj);

          /*
          ======================
          NORMAL HOURS
          ======================
          */
          const dutyEnd = 17 * 60; // 5:00 PM

          if (punchOut > dutyEnd) {
            normalMinutes = dutyEnd - punchIn;
            overtimeMinutes = punchOut - dutyEnd;
          } else {
            normalMinutes = punchOut - punchIn;
          }

          if (normalMinutes < 0) normalMinutes = 0;
          workedHours = normalMinutes / 60;

          /*
          ======================
          LATE DEDUCTION RULE
          ======================
          */
          if (employee.category === "Staff") {
            if (punchIn > (8 * 60 + 40)) {
              workedHours = Math.max(0, workedHours - 1);
            }
          }

          if (employee.category === "Labour") {
            if (punchIn > (8 * 60 + 30)) {
              workedHours = Math.max(0, workedHours - 1);
            }
          }

          /*
          ======================
          SUNDAY RULES
          ======================
          */
          if (sunday) {
            if (employee.category === "Labour") {
              if (punchIn >= (10 * 60)) {
                // Hourly basis only
              } else {
                if (punchOut >= (17 * 60)) {
                  workedHours = 8;
                  overtimeHours += 2;
                } else if (punchOut >= (16 * 60)) {
                  workedHours = 8;
                  overtimeHours += 1;
                } else if (punchOut >= (15 * 60)) {
                  workedHours = 8;
                }
              }
            }

            if (employee.category === "Staff") {
              if (punchOut >= (17 * 60)) {
                workedHours = 8;
              }
            }
          }

          /*
          ======================
          OVERTIME RULE (WEEKDAYS)
          ======================
          */
          if (!sunday && employee.category === "Labour" && punchOut > (17 * 60)) {
            const roundedOT = calculateOT(overtimeMinutes);
            overtimeHours += roundedOT;
          }

          /*
          ======================
          REFRESHMENT
          ======================
          */
          if (punchOut >= (20 * 60)) {
            totalRefreshment += 100;
          }

          /*
          ======================
          SALARY CALCULATION
          ======================
          */
          const daySalary = workedHours * perHourSalary;
          const otAmount = overtimeHours * perHourSalary;

          earnedSalary += daySalary;
          totalOTAmount += otAmount;
          totalWorkedHours += workedHours;
          totalOTHours += overtimeHours;
          presentDays++;

        } catch (err) {
          errorRows.push({
            employeeId: empId,
            reason: err.message
          });
        }
      }

      const grossSalary = earnedSalary + totalOTAmount + totalRefreshment;

      payrollData.push({
        sno: employee.sno,
        employeeId: employee.employeeId,
        employeeName: employee.employeeName,
        category: employee.category,
        basicSalary: round2(employee.basicSalary),
        presentDays,
        workedHours: round2(totalWorkedHours),
        otHours: round2(totalOTHours),
        otAmount: round2(totalOTAmount),
        refreshment: totalRefreshment,
        grossSalary: round2(grossSalary)
      });
    }

    /*
    =================================
    GENERATE OUTPUT FILE
    =================================
    */
    const outputFile = await generateOutputExcel(payrollData, errorRows);

    // Download the file and delete the uploaded file from server
    res.download(outputFile, (err) => {
      if (fs.existsSync(uploadedFilePath)) {
        fs.unlinkSync(uploadedFilePath);
      }
    });

  } catch (error) {
    console.error("Payroll Error:", error);
    if (uploadedFilePath && fs.existsSync(uploadedFilePath)) {
      fs.unlinkSync(uploadedFilePath);
    }
    return res.status(500).json({
      success: false,
      message: error.message
    });
  }
}

module.exports = {
  processPayroll
};
