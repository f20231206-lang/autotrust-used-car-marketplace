import test from "node:test";
import assert from "node:assert/strict";
import { parseRcText } from "../src/rc-parser.js";

test("extracts common RC fields", () => {
  const result = parseRcText(`
    REGISTRATION NO: MH 02 AB 1234
    MAKE: Hyundai
    MODEL: Creta SX
    REGISTRATION DATE: 12/08/2021
    OWNER NAME: Rahul Sharma
    CHASSIS NO: MAL123456789
    ENGINE NO: G4NA123456
  `);

  assert.equal(result.fields.registration, "MH02AB1234");
  assert.equal(result.fields.make, "Hyundai");
  assert.equal(result.fields.model, "Creta SX");
  assert.equal(result.fields.year, "2021");
  assert.equal(result.fields.owner, "Rahul Sharma");
});

test("returns a low-confidence warning for incomplete OCR", () => {
  const result = parseRcText("Registration number MH02AB1234");
  assert.ok(result.confidence < 0.7);
  assert.ok(result.warnings.length > 0);
});
