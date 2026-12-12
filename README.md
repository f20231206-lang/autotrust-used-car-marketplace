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

## Case-study deck

The [AutoTrust used-car financing case-study deck](AutoTrust_Used_Car_Financing_Case_Study.pptx)
covers the problem hypothesis, market landscape, research plan, user segments,
pain points, MVP prioritisation, system/data flow, wireframes, user journey,
success metrics, monetisation, distribution, risks and validation roadmap.

## Interview demo

1. Open this repository folder in **VS Code**. VS Code is the IDE (Integrated Development Environment) used to edit and run the project.
2. Open a terminal in VS Code and run `npm.cmd install`, then `npm.cmd run dev`.
3. Open the Seller app at http://localhost:5173 and paste RC text or upload an RC image.
4. Review the extracted fields and generate a listing.
5. Open the Lender app at http://localhost:5174.
6. Select `MH02AB1234` or `DL8CAF8086`, ask a vehicle-history question, and show the cited evidence.

Use the [prototype boundaries](#prototype-boundaries) to explain exactly what is implemented and what remains a demonstration or future integration.

## Validate

```bash
npm run check
```

## Prototype boundaries

- OCR uses Tesseract.js and should be reviewed by a human.
- Listing generation is deterministic template-based AI copy, not an external LLM.
- RAG retrieval uses local seeded evidence and is intentionally grounded.
- The lender app is evidence support only and does not make lending decisions.
