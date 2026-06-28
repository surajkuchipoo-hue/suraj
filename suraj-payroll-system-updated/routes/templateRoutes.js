const express = require("express");
const router = express.Router();
const { downloadTemplate } = require("../services/templateGenerator");

router.get("/download", downloadTemplate);

module.exports = router;
