import React, { useEffect, useState } from "react";
import { createRoot } from "react-dom/client";
import "./styles.css";

const suggested = [
  "Was this vehicle accident-free?",
  "How many previous owners?",
  "Is the service history complete?"
];

function App() {
  const [vehicles, setVehicles] = useState([]);
  const [registration, setRegistration] = useState("MH02AB1234");
  const [question, setQuestion] = useState(suggested[0]);
  const [result, setResult] = useState(null);
  const [status, setStatus] = useState("");

  useEffect(() => {
    fetch("/api/history").then((response) => response.json()).then(setVehicles);
  }, []);

  const ask = async (event) => {
    event?.preventDefault();
    setStatus("Retrieving evidence...");
    const response = await fetch("/api/history/query", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ registration, question })
    });
    const data = await response.json();
    if (!response.ok) return setStatus(data.error);
    setResult(data);
    setStatus("");
  };

  return (
    <main>
      <header>
        <div className="brand">AUTO<span>TRUST</span></div>
        <p>Lender workspace · Evidence-led underwriting</p>
      </header>
      <section className="hero">
        <div>
          <span className="eyebrow">LENDER APP</span>
          <h1>Ask the history. See the evidence.</h1>
          <p>Grounded vehicle-history answers for faster, more consistent loan decisions.</p>
        </div>
        <div className="metric"><strong>Evidence</strong><span>not just an answer</span></div>
      </section>

      <div className="layout">
        <aside>
          <h2>Vehicle queue</h2>
          {vehicles.map((vehicle) =>
            <button key={vehicle.registration} className={registration === vehicle.registration ? "active" : ""}
              onClick={() => setRegistration(vehicle.registration)}>
              <strong>{vehicle.registration}</strong>
              <span>{vehicle.make} {vehicle.model} · {vehicle.year}</span>
            </button>
          )}
          <div className="demo-note"><strong>Demo records</strong><span>MH02AB1234 · DL8CAF8086</span></div>
        </aside>

        <section className="workspace">
          <div className="vehicle-title">
            <div><span className="eyebrow">SELECTED VEHICLE</span><h2>{registration}</h2></div>
            <span className="risk">PRELIMINARY</span>
          </div>

          <form onSubmit={ask}>
            <label>Ask a vehicle-history question
              <input value={question} onChange={(event) => setQuestion(event.target.value)} />
            </label>
            <button>Ask AutoTrust</button>
          </form>

          <div className="suggestions">
            {suggested.map((item) => <button key={item} onClick={() => setQuestion(item)}>{item}</button>)}
          </div>

          {status && <p className="status">{status}</p>}
          {result && <article className="answer">
            <div className="answer-head">
              <span>GROUNDED ANSWER</span>
              <strong>{Math.round(result.confidence * 100)}% confidence</strong>
            </div>
            <p>{result.answer}</p>
            {result.missingData && <div className="warning">Not enough evidence for a lending decision.</div>}
            {result.citations?.length > 0 && <div className="citations">
              <strong>Evidence cited</strong>
              {result.citations.map((citation) =>
                <div key={citation.id}><span>{citation.source}</span><small>{citation.date} · {citation.id}</small></div>
              )}
            </div>}
          </article>}

          <div className="decision">
            <strong>Decision guardrail</strong>
            <p>This prototype provides evidence support only. It does not approve or reject a loan and is not a substitute for KYC, fraud, collateral or credit checks.</p>
          </div>
        </section>
      </div>
    </main>
  );
}

createRoot(document.getElementById("root")).render(<App />);
