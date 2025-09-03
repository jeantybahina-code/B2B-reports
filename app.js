const express = require("express");
const bodyParser = require("body-parser");
const fs = require("fs");
const XLSX = require("xlsx");
const path = require("path");

const app = express();
app.use(bodyParser.urlencoded({ extended: true }));
app.use(express.static("public")); // dossier du formulaire

app.post("/rapport", (req, res) => {
  const { entreprise, responsable, adresse, interesse, kyc } = req.body;

  let file = "rapports.xlsx";
  let workbook;

  if (fs.existsSync(file)) {
    workbook = XLSX.readFile(file);
  } else {
    workbook = XLSX.utils.book_new();
    const worksheet = XLSX.utils.json_to_sheet([]);
    XLSX.utils.book_append_sheet(workbook, worksheet, "Rapports");
  }

  let worksheet = workbook.Sheets["Rapports"];
  let data = XLSX.utils.sheet_to_json(worksheet);

  data.push({
    "Nom entreprise": entreprise,
    "Responsable": responsable,
    "Adresse & Téléphone": adresse,
    "Intéressé": interesse,
    "KYC filed": kyc
  });

  const newSheet = XLSX.utils.json_to_sheet(data);
  workbook.Sheets["Rapports"] = newSheet;
  XLSX.writeFile(workbook, file);

  res.send("<h2>✅ Rapport enregistré avec succès !</h2><a href='/'>Retour</a>");
});

app.listen(3000, () => {
  console.log("📌 Serveur en ligne sur http://localhost:3000");
});
