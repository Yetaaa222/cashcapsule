# Cash Capsule (React + Firebase)

1. `npm install`
2. Firebase console: create a project, enable **Authentication → Email/Password** and **Firestore**, add a Web app.
3. Copy `.env.example` to `.env` and fill in the four values.
4. Paste `firestore.rules` into Firestore → Rules and publish.
5. `npm run dev`

Set the official Mwata colour in `src/styles.css` (`--mwata`).

Data lives under `users/{uid}/` : `envelopes`, `income`, `expenses`, `transfers`, `meta/settings`.
Envelope balance = pct × income pool + transfers in − transfers out − expenses.
