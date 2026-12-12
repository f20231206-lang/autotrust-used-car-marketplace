const stopWords = new Set(["a", "an", "the", "is", "was", "of", "for", "to", "and", "or", "this", "that", "has", "have", "did"]);

function tokens(value) {
  return value.toLowerCase().match(/[a-z0-9]+/g)?.filter((token) => !stopWords.has(token)) ?? [];
}

export function answerVehicleQuestion(vehicle, question) {
  if (!vehicle) {
    return {
      answer: "No vehicle-history record was found for this registration.",
      confidence: 0,
      citations: [],
      missingData: true
    };
  }

  const questionTokens = new Set(tokens(question));
  const ranked = vehicle.documents
    .map((document) => {
      const documentTokens = tokens(document.text);
      const score = documentTokens.filter((token) => questionTokens.has(token)).length;
      return { document, score };
    })
    .sort((a, b) => b.score - a.score);

  const selected = ranked.filter(({ score }) => score > 0).slice(0, 2);
  if (!selected.length) {
    return {
      answer: "The available records do not contain enough evidence to answer that question.",
      confidence: 0.25,
      citations: [],
      missingData: true
    };
  }

  const evidence = selected.map(({ document }) => document);
  const answer = evidence.map((document) => document.text).join(" ");
  const confidence = Math.min(0.92, 0.55 + selected[0].score * 0.12);
  return {
    answer,
    confidence,
    citations: evidence.map(({ id, source, date }) => ({ id, source, date })),
    missingData: false
  };
}
