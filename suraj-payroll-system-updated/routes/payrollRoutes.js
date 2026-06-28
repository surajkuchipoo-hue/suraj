const express = require("express");
const router = express.Router();
const multer = require("multer");
const { processPayroll } = require("../services/payrollCalculator");

const storage = multer.diskStorage({
  destination: function (req, file, cb) {
    cb(null, "uploads/");
  },
  filename: function (req, file, cb) {
    cb(null, Date.now() + "-" + file.originalname);
  }
});

const upload = multer({ storage });

router.post("/upload", upload.single("file"), processPayroll);

module.exports = router;
