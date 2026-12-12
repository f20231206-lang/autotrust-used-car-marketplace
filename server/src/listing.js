export function generateListing({ fields = {}, seller = {} }) {
  const make = fields.make || "Vehicle";
  const model = fields.model || "model";
  const year = fields.year || "year";
  const kilometres = seller.kilometres || "not provided";
  const fuel = seller.fuel || "not provided";
  const owner = seller.ownerCount || "not provided";
  const price = seller.price ? `₹${Number(seller.price).toLocaleString("en-IN")}` : "price on request";

  return {
    headline: `${year} ${make} ${model} — Well-maintained used car`,
    description: `A ${year} ${make} ${model} with ${kilometres} km on the odometer. Fuel type: ${fuel}. Ownership: ${owner} owner(s). Asking price: ${price}. Buyer verification and an independent inspection are recommended before purchase.`,
    highlights: [
      `${year} model`,
      `${kilometres} km`,
      `${fuel} fuel`,
      `${owner} previous owner(s)`
    ],
    disclaimer: "AI-generated copy. Confirm every detail against the RC and inspection report."
  };
}
