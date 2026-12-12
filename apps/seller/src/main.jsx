import React, { useState } from "react";
import { createRoot } from "react-dom/client";
import "./styles.css";

const initialFields = { registration: "", make: "", model: "", year: "", owner: "", chassis: "", engine: "" };

function App() {
  const [fields, setFields] = useState(initialFields);
  const [seller, setSeller] = useState({ kilometres: "", fuel: "Petrol", ownerCount: "1", price: "" });
  const [listing, setListing] = useState(null);
  const [status, setStatus] = useState("");
  const [rcText, setRcText] = useState("");

  const parseRc = async (event) => {
    event.preventDefault();
    setStatus("Parsing RC...");
    const form = new FormData();
    const file = event.currentTarget.rcFile?.files?.[0];
    if (file) form.append("rc", file);
    else form.append("text", rcText);
    try {
      const response = await fetch("/api/rc/parse", { method: "POST", body: form });
      const data = await response.json();
      if (!response.ok) throw new Error(data.error);
      setFields((current) => ({ ...current, ...data.fields }));
      setStatus(data.warnings?.[0] || `Extracted with ${Math.round(data.confidence * 100)}% confidence`);
    } catch (error) {
      setStatus(error.message);
    }
  };

  const generateListing = async () => {
    setStatus("Generating listing...");
    const response = await fetch("/api/listing/generate", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ fields, seller })
    });
    const data = await response.json();
    if (!response.ok) return setStatus(data.error);
    setListing(data);
    setStatus("Listing generated. Review before publishing.");
  };

  const updateField = (key, value) => setFields((current) => ({ ...current, [key]: value }));

  return (
    <main>
      <header>
        <div className="brand">AUTO<span>TRUST</span></div>
        <p>Seller workspace · RC to listing</p>
      </header>
      <section className="hero">
        <div>
          <span className="eyebrow">SELLER APP</span>
          <h1>Turn an RC into a trustworthy listing.</h1>
          <p>Upload a registration certificate, review extracted details, and generate buyer-ready copy.</p>
        </div>
        <div className="metric"><strong>1 click</strong><span>RC extraction</span></div>
      </section>

      <div className="grid">
        <section className="card">
          <h2>1. Parse registration certificate</h2>
          <form onSubmit={parseRc}>
            <label>RC image
              <input name="rcFile" type="file" accept="image/*" />
            </label>
            <div className="or">OR PASTE OCR TEXT</div>
            <textarea value={rcText} onChange={(event) => setRcText(event.target.value)}
              placeholder="Paste text from the RC..." />
            <button type="submit">Parse RC</button>
          </form>
          <p className="status">{status}</p>
        </section>

        <section className="card">
          <h2>2. Review vehicle details</h2>
          <div className="form-grid">
            {Object.keys(initialFields).map((key) =>
              <label key={key}>{key}
                <input value={fields[key]} onChange={(event) => updateField(key, event.target.value)} />
              </label>
            )}
          </div>
        </section>

        <section className="card">
          <h2>3. Add seller details</h2>
          <div className="form-grid">
            <label>Kilometres<input value={seller.kilometres} onChange={(e) => setSeller({ ...seller, kilometres: e.target.value })} /></label>
            <label>Fuel<select value={seller.fuel} onChange={(e) => setSeller({ ...seller, fuel: e.target.value })}><option>Petrol</option><option>Diesel</option><option>CNG</option><option>Electric</option></select></label>
            <label>Owner count<input value={seller.ownerCount} onChange={(e) => setSeller({ ...seller, ownerCount: e.target.value })} /></label>
            <label>Asking price (₹)<input value={seller.price} onChange={(e) => setSeller({ ...seller, price: e.target.value })} /></label>
          </div>
          <button onClick={generateListing}>Generate AI listing</button>
        </section>

        {listing && <section className="card listing">
          <span className="eyebrow">GENERATED LISTING</span>
          <h2>{listing.headline}</h2>
          <p>{listing.description}</p>
          <ul>{listing.highlights.map((item) => <li key={item}>{item}</li>)}</ul>
          <small>{listing.disclaimer}</small>
        </section>}
      </div>
    </main>
  );
}

createRoot(document.getElementById("root")).render(<App />);
