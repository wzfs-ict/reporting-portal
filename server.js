const express = require("express");
const path = require("path");

const app = express();
const PORT = Number(process.env.PORT) || 3000;

const noCacheFiles = new Set(["/", "/index.html", "/config.js", "/app.js", "/pde-goals.js", "/pde.js", "/transcript.js", "/certificates.js", "/dashboard.js", "/students.js"]);
app.use((req, res, next) => {
  if (noCacheFiles.has(req.path)) {
    res.setHeader("Cache-Control", "no-cache");
  }
  next();
});

app.use(express.static(__dirname, { index: "index.html", dotfiles: "ignore" }));

app.listen(PORT, "0.0.0.0", () => {
  console.log(`WZFS Reporting Portal running at http://0.0.0.0:${PORT}`);
});
