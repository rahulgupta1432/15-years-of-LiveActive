// Vercel serverless function: POST /api/rsvp
// Validates the RSVP and appends it to a Google Sheet through an Apps Script web app.
// Required environment variables (set in Vercel > Project > Settings > Environment Variables):
//   SHEET_WEBHOOK_URL     the Apps Script web app URL (ends in /exec)
//   SHEET_WEBHOOK_SECRET  the secret printed by setup() in google-apps-script/Code.gs

const DRINKS = ["Alcoholic drinks", "Non-alcoholic drinks"];

// strip control characters and trim
const clean = (v) => String(v == null ? "" : v).replace(/[\u0000-\u001f\u007f]/g, " ").trim();

module.exports = async (req, res) => {
  res.setHeader("Cache-Control", "no-store");

  if (req.method !== "POST") {
    res.setHeader("Allow", "POST");
    return res.status(405).json({ ok: false, error: "Method not allowed" });
  }

  const url = process.env.SHEET_WEBHOOK_URL;
  const secret = process.env.SHEET_WEBHOOK_SECRET;
  if (!url || !secret) {
    console.error("Missing SHEET_WEBHOOK_URL or SHEET_WEBHOOK_SECRET");
    return res.status(500).json({ ok: false, error: "Server is not configured" });
  }

  let body = req.body;
  if (typeof body === "string") {
    try { body = JSON.parse(body); } catch (e) { body = null; }
  }
  if (!body || typeof body !== "object") {
    return res.status(400).json({ ok: false, error: "Invalid request" });
  }

  // Honeypot: bots fill the hidden field. Pretend success, save nothing.
  if (body.website) return res.status(200).json({ ok: true });

  const name = clean(body.name).slice(0, 100);
  const phone = clean(body.phone).slice(0, 20);
  const message = clean(body.message).slice(0, 500);
  const attending = body.attending === "Yes" ? "Yes" : body.attending === "No" ? "No" : null;

  if (name.length < 2) return res.status(400).json({ ok: false, error: "Please enter your name" });
  if (!attending) return res.status(400).json({ ok: false, error: "Please choose if you can attend" });

  let drinks = "";
  if (attending === "Yes") {
    if (!DRINKS.includes(body.drinks)) {
      return res.status(400).json({ ok: false, error: "Please choose a drinks preference" });
    }
    drinks = body.drinks;
  }

  try {
    const r = await fetch(url, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ secret, name, phone, attending, drinks, message }),
      redirect: "follow",
      signal: AbortSignal.timeout(15000)
    });
    const text = await r.text();
    let j = null;
    try { j = JSON.parse(text); } catch (e) { /* not JSON */ }

    if (!r.ok || !j || j.ok !== true) {
      // Log status only, never the guest's details.
      console.error("Sheet webhook failed", r.status, j && j.error);
      // TEMPORARY debug hint (no personal data): remove "detail" once everything works.
      const detail = "google status " + r.status + ", " + (j && j.error ? j.error : "reply was not JSON (check deployment access = Anyone and the /exec URL)");
      return res.status(502).json({ ok: false, error: "Could not save your RSVP", detail });
    }
    return res.status(200).json({ ok: true });
  } catch (e) {
    console.error("Sheet webhook error", e && e.name);
    const detail = "request failed: " + (e && e.name) + (e && e.cause && e.cause.code ? " " + e.cause.code : "");
    return res.status(502).json({ ok: false, error: "Could not save your RSVP", detail });
  }
};


