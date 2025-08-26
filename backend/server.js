const express = require("express");
const bodyParser = require("body-parser");
const { Document, Packer, Paragraph, TextRun } = require("docx");
const fs = require("fs");
const path = require("path");
const cors = require("cors");

const app = express();
app.use(cors());
app.use(bodyParser.json());

// Servir arquivos estáticos do frontend
app.use(express.static(path.join(__dirname, "../frontend")));

// Rota raiz — vai abrir o index.html automaticamente
app.get("/", (req, res) => {
  res.sendFile(path.join(__dirname, "../frontend/index.html"));
});

// Rota para gerar DOCX
app.post("/gerar-docx", async (req, res) => {
  const { contrato, empresa, objeto, processo, cnpj, sede, clausula, tempo, inicio, fim } = req.body;

  const doc = new Document({
    sections: [{
      properties: {},
      children: [
        new Paragraph({
          children: [
            new TextRun({
              text: `TERMO ADITIVO AO CONTRATO N° ${contrato}, FIRMADO ENTRE A ÁGUAS E ESGOTOS DO PIAUí S/A - AGESPISA E A EMPRESA ${empresa}, CUJO OBJETO TRATA DE ${objeto}, PARA PRORROGAÇÃO DOS PRAZOS, CONFORME A LEI N° 13.303/2016. PROCESSO N° ${processo}.`,
              bold: true,
              break: 2
            })
          ]
        }),
        new Paragraph({
          children: [
            new TextRun(`Pelo presente instrumento, a AGESPISA  CONTRATADA ${empresa}, CNPJ ${cnpj}, com sede ${sede}, resolve celebrar o presente termo aditivo de prorrogação de prazo.`)
          ],
        }),
        new Paragraph({ children: [ new TextRun({ text: "CLÁUSULA PRIMEIRA — DOS PRAZOS", bold: true }) ], spacing: { before: 300 } }),
        new Paragraph({
          children: [
            new TextRun(`Pelo presente Termo Aditivo, o prazo de vigência de que trata a Cláusula ${clausula} do Contrato ora aditado, fica prorrogado por mais ${tempo}, contados a partir de ${inicio} e findando em ${fim}.`)
          ],
        }),
        new Paragraph({ children: [ new TextRun({ text: "CLÁUSULA SEGUNDA - DA ALTERAÇÃO", bold: true }) ], spacing: { before: 300 } }),
        new Paragraph({
          children: [
            new TextRun(`Permanecem inalteradas as demais cláusulas e condições do contrato naquilo que não conflitar com o que nesta ocasião foi pactuado.`)
          ],
        }),
        new Paragraph({ text: "(datado e assinado digitalmente)", break: 2 }),
        new Paragraph({ text: "GARCIAS GUEDES RODRIGUES JÚNIOR" }),
        new Paragraph({ text: "Diretor-Presidente", break: 2 }),
        new Paragraph({ text: "(datado e assinado digitalmente)" }),
        new Paragraph({ text: "LEONARDO SILVA SOUSA" }),
        new Paragraph({ text: "Diretor Administrativo" }),
      ],
    }],
  });

  const buffer = await Packer.toBuffer(doc);
  const filePath = path.join(__dirname, "Termo_Aditivo.docx");
  fs.writeFileSync(filePath, buffer);

  res.download(filePath, "Termo_Aditivo.docx", () => {
    fs.unlinkSync(filePath);
  });
});

app.listen(3000, () => console.log("Servidor rodando em http://localhost:3000"));
