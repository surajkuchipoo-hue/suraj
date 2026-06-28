const express = require("express");
const cors = require("cors");
const path = require("path");
const fs = require("fs");

const templateRoutes = require("./routes/templateRoutes");
const payrollRoutes = require("./routes/payrollRoutes");

const app = express();

app.use(cors());
app.use(express.json());

// Ensure required directories exist to prevent ENOENT errors
const uploadsDir = path.join(__dirname, "uploads");
const outputDir = path.join(__dirname, "output");

if (!fs.existsSync(uploadsDir)) {
  fs.mkdirSync(uploadsDir);
}
if (!fs.existsSync(outputDir)) {
  fs.mkdirSync(outputDir);
}

app.use(express.static(path.join(__dirname, "public")));

app.use("/api/template", templateRoutes);
app.use("/api/payroll", payrollRoutes);

app.get("/health", (req, res) => {
  res.json({
    success: true,
    message: "Payroll Server Running"
  });
});

const PORT = process.env.PORT || 3000;

app.listen(PORT, () => {
  console.log(`Server running on port ${PORT}`);
});
