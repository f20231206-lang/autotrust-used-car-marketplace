import test from "node:test";
import assert from "node:assert/strict";
import { answerVehicleQuestion } from "../src/rag.js";
import { findVehicle } from "../src/vehicle-data.js";

test("answers from grounded vehicle-history documents", () => {
  const result = answerVehicleQuestion(findVehicle("MH02AB1234"), "Was it accident-free?");
  assert.match(result.answer, /No accident repair/i);
  assert.ok(result.citations.length > 0);
  assert.ok(result.confidence > 0.5);
});

test("does not invent an answer for unknown vehicles", () => {
  const result = answerVehicleQuestion(findVehicle("UNKNOWN"), "Was it accident-free?");
  assert.equal(result.missingData, true);
  assert.equal(result.citations.length, 0);
});
