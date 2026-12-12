const clean = (value) => value?.replace(/\s+/g, " ").trim();

const match = (text, patterns) => {
  for (const pattern of patterns) {
    const result = text.match(pattern);
    if (result?.[1]) return clean(result[1]);
  }
  return "";
};

export function parseRcText(rawText) {
  const text = rawText.replace(/\r/g, "\n");
  const registration = match(text, [
    /\b(?:registration|reg(?:istration)?\s*(?:no|number)?)[^\w]*([A-Z]{2}[ -]?\d{1,2}[ -]?[A-Z]{1,3}[ -]?\d{4})\b/i,
    /\b([A-Z]{2}[ -]?\d{1,2}[ -]?[A-Z]{1,3}[ -]?\d{4})\b/i
  ])?.toUpperCase().replace(/\s/g, "");

  const make = match(text, [
    /\b(?:make|manufacturer)[^\w]*([A-Za-z][A-Za-z0-9 &.-]{1,30})/i,
    /\b(Maruti Suzuki|Hyundai|Honda|Tata|Mahindra|Toyota|Kia|Volkswagen|Skoda)\b/i
  ]);
  const model = match(text, [
    /\b(?:model|model\s*name)[^\w]*([A-Za-z0-9][A-Za-z0-9 &.-]{1,40})/i
  ]);
  const year = match(text, [
    /\b(?:registration date|date of registration|year)[^\w]*(?:\d{1,2}[/-]){2}(\d{4})\b/i,
    /\b(?:year|manufacturing year)[^\w]*(\d{4})\b/i
  ]);
  const owner = match(text, [
    /\b(?:owner name|name)[^\w]*([A-Za-z][A-Za-z .'’-]{2,50})/i
  ]);
  const chassis = match(text, [
    /\b(?:chassis|chassis no|chassis number)[^\w]*([A-Z0-9]{8,25})\b/i
  ])?.toUpperCase();
  const engine = match(text, [
    /\b(?:engine|engine no|engine number)[^\w]*([A-Z0-9]{6,25})\b/i
  ])?.toUpperCase();

  const fields = { registration, make, model, year, owner, chassis, engine };
  const found = Object.values(fields).filter(Boolean).length;
  return {
    fields,
    confidence: Math.min(0.98, 0.35 + found * 0.09),
    warnings: found < 4 ? ["Low-confidence OCR. Please review every extracted field."] : []
  };
}
