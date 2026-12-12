import cors from "cors";
import express from "express";
import multer from "multer";
import { createWorker } from "tesseract.js";
import { generateListing } from "./listing.js";
import { answerVehicleQuestion } from "./rag.js";
import { parseRcText } from "./rc-parser.js";
import { findVehicle, vehicleHistory } from "./vehicle-data.js";

const app = express();
const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 8 * 1024 * 1024 } });
app.use(cors());
app.use(express.json({ limit: "1mb" }));

app.get("/api/health", (_req, res) => res.json({ status: "ok" }));

app.post("/api/rc/parse", upload.single("rc"), async (req, res, next) => {
  try {
    let text = req.body?.text?.trim();
    if (!text && req.file) {
      const worker = await createWorker("eng");
      const result = await worker.recognize(req.file.buffer);
      await worker.terminate();
      text = result.data.text;
    }
    if (!text) return res.status(400).json({ error: "Provide RC text or an RC image." });
    res.json({ text, ...parseRcText(text) });
  } catch (error) {
    next(error);
  }
});

app.post("/api/listing/generate", (req, res) => {
  const { fields, seller } = req.body ?? {};
  if (!fields || typeof fields !== "object") {
    return res.status(400).json({ error: "fields is required." });
  }
  res.json(generateListing({ fields, seller }));
});

app.get("/api/history", (_req, res) => {
  res.json(vehicleHistory.map(({ registration, make, model, year }) =>
    ({ registration, make, model, year })
  ));
});

app.get("/api/history/:registration", (req, res) => {
  const vehicle = findVehicle(req.params.registration);
  if (!vehicle) return res.status(404).json({ error: "Vehicle history not found." });
  res.json(vehicle);
});

app.post("/api/history/query", (req, res) => {
  const { registration, question } = req.body ?? {};
  if (!registration || !question) {
    return res.status(400).json({ error: "registration and question are required." });
  }
  const vehicle = findVehicle(registration);
  res.json({
    registration,
    vehicle: vehicle ? { make: vehicle.make, model: vehicle.model, year: vehicle.year } : null,
    ...answerVehicleQuestion(vehicle, question)
  });
});

app.use((error, _req, res, _next) => {
  console.error(error);
  res.status(500).json({ error: "The server could not complete the request." });
});

const port = Number(process.env.PORT || 4000);
app.listen(port, () => console.log(`AutoTrust API listening on http://localhost:${port}`));
