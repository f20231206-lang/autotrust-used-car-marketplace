# AutoTrust Used-Car Financing Marketplace

A working prototype for a dual-app used-car financing marketplace:

- **Seller app** (`5173`): RC OCR/parsing, review, and AI-generated listing copy.
- **Lender app** (`5174`): grounded vehicle-history Q&A with citations.
- **API** (`4000`): RC parsing, listing generation, and RAG retrieval.

## Run

```bash
npm install
npm run dev
```

Open:

- Seller: http://localhost:5173
- Lender: http://localhost:5174

The lender app includes two demo vehicles: `MH02AB1234` and `DL8CAF8086`.

## Validate

```bash
npm run check
```

## Prototype boundaries

- OCR uses Tesseract.js and should be reviewed by a human.
- Listing generation is deterministic template-based AI copy, not an external LLM.
- RAG retrieval uses local seeded evidence and is intentionally grounded.
- The lender app is evidence support only and does not make lending decisions.
