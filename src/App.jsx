import { createContext, useContext, useEffect, useMemo, useRef, useState } from "react";
import { onAuthStateChanged, signInWithEmailAndPassword, createUserWithEmailAndPassword, signOut, updatePassword, sendPasswordResetEmail, sendEmailVerification, EmailAuthProvider, reauthenticateWithCredential, deleteUser } from "firebase/auth";
import * as fs from "firebase/firestore";
import { Bar, BarChart, CartesianGrid, Cell, Pie, PieChart, ResponsiveContainer, Tooltip, XAxis, YAxis } from "recharts";
import { auth, db } from "./firebase";
import logo from "./logo.png";
import { downloadExcel } from "./exportExcel";

const { collection, doc, getDocs, onSnapshot } = fs;
const report = x => window.dispatchEvent(new CustomEvent("app-error", { detail: x.message }));
// saves don't wait for the server; failures show in a banner
const later = fn => (...args) => { fn(...args).catch(report); return Promise.resolve(); };
const addDoc = later(fs.addDoc), updateDoc = later(fs.updateDoc), deleteDoc = later(fs.deleteDoc), setDoc = later(fs.setDoc);

const UI = createContext();
const NAV = { start: "Get Started", dashboard: "Dashboard", envelopes: "Envelopes", income: "Income", expenses: "Expenses", settings: "Settings" };
const DEFAULT_NAV = Object.keys(NAV);
const COLORS = ["#377DFF", "#7C3AED", "#EC4899", "#F59E0B", "#10B981", "#06B6D4", "#EF4444", "#64748B"];
const COLOR_NAMES = ["Blue", "Purple", "Pink", "Amber", "Green", "Cyan", "Red", "Slate"];
const CURRENCIES = { ZMW: "Zambian kwacha", USD: "US dollar", ZAR: "South African rand", GBP: "British pound", EUR: "Euro", BWP: "Botswana pula", MWK: "Malawian kwacha", TZS: "Tanzanian shilling", KES: "Kenyan shilling", CNY: "Chinese yuan" };
const makeMoney = c => new Intl.NumberFormat("en-ZM", { style: "currency", currency: c, currencyDisplay: "narrowSymbol", minimumFractionDigits: 2, maximumFractionDigits: 2 });
let money = makeMoney("ZMW");
const setCurrency = c => { money = makeMoney(CURRENCIES[c] ? c : "ZMW"); };
const symbol = () => money.formatToParts(0).find(p => p.type === "currency").value;
const K = n => money.format(Number(n || 0));
const today = () => new Date().toLocaleDateString("en-CA");
const sum = (a, f) => a.reduce((s, x) => s + f(x), 0);
const col = (uid, n) => collection(db, "users", uid, n);
const ref = (uid, n, id) => doc(db, "users", uid, n, id);
const clean = x => x.message.replace("Firebase: ", "");
const currencyCode = () => money.resolvedOptions().currency;

const TITLES = { income: "Income Report", expenses: "Expense Report", envelopes: "Envelope Report" };
let owner = "";
const titled = t => (owner ? `${t} - ${owner}` : t);
const exportSheet = (kind, header, rows) =>
  downloadExcel(kind, [{ name: TITLES[kind], title: titled(TITLES[kind]), header, rows }], symbol())
    .catch(x => console.error("Export failed", x));

function exportSummary(d, settings) {
  const code = currencyCode();
  const byId = Object.fromEntries(d.rows.map(r => [r.id, r.name]));
  const sheet = (name, header, rows) => ({ name, title: titled(`${name} Report`), header, rows });
  const newest = list => [...list].sort((a, b) => b.date.localeCompare(a.date));
  const expenseRow = x => [x.date, x.description, byId[x.envelopeId] || "Deleted envelope", +x.amount];
  const status = d.rows.map(r => {
    const funded = r.alloc + r.tin - r.tout;
    const used = funded > 0 ? Math.round((r.spent / funded) * 100) : 0;
    const low = settings.lowPct > 0 && funded > 0 && r.bal < (funded * settings.lowPct) / 100;
    return [r.name, r.alloc, r.spent, r.bal, used, r.bal < 0 ? "Overspent" : low ? "Low balance" : "OK"];
  });
  return downloadExcel("cash-capsule-summary", [
    sheet("Overview", ["Item", "Amount", "Currency"], [
      ["Income pool", d.pool, code], ["Total spent", d.spent, code],
      ["Remaining", d.pool - d.spent, code], ["Carried over", d.carried, code],
    ]),
    sheet("Envelope Status", ["Envelope", "Available", "Spent", "Balance", "Used %", "Status"], status),
    sheet("Recent Expenses", ["Date", "Description", "Envelope", "Amount"], newest(d.expenses).slice(0, 5).map(expenseRow)),
    sheet("Transfers", ["Date", "From", "To", "Amount"], newest(d.transfers).map(t => [t.date, byId[t.from] || "Deleted envelope", byId[t.to] || "Deleted envelope", t.amount])),
    sheet("Income", ["Date", "Source", "Amount"], newest(d.income).map(i => [i.date, i.source, +i.amount])),
    sheet("All Expenses", ["Date", "Description", "Envelope", "Amount"], newest(d.expenses).map(expenseRow)),
  ], symbol()).catch(x => console.error("Export failed", x));
}

const periodStart = day => {
  const n = new Date();
  return new Date(n.getFullYear(), n.getMonth() - (n.getDate() < day ? 1 : 0), day).toLocaleDateString("en-CA");
};

async function wipeData(uid) {
  if (!navigator.onLine) throw new Error("Connect to the internet first.");
  for (const n of ["envelopes", "income", "expenses", "transfers"]) {
    const snap = await getDocs(col(uid, n));
    await Promise.all(snap.docs.map(x => fs.deleteDoc(x.ref)));
  }
}
const mustType = v => { if (v.confirm !== "DELETE") throw new Error("Type DELETE in capitals to confirm."); };

function useCol(uid, name) {
  const [rows, setRows] = useState([]);
  useEffect(() => onSnapshot(col(uid, name), s => setRows(s.docs.map(d => ({ id: d.id, ...d.data() }))), report), [uid, name]);
  return rows;
}

function usePage() {
  const get = () => (NAV[location.hash.slice(1)] ? location.hash.slice(1) : "dashboard");
  const [page, set] = useState(get);
  useEffect(() => {
    const on = () => set(get());
    window.addEventListener("hashchange", on);
    return () => window.removeEventListener("hashchange", on);
  }, []);
  return [page, k => { location.hash = k; }];
}

function useAppError() {
  const [error, setError] = useState("");
  useEffect(() => {
    const show = e => setError(e.detail);
    window.addEventListener("app-error", show);
    return () => window.removeEventListener("app-error", show);
  }, []);
  return error;
}

/* ---------- Modals ---------- */
function FormBody({ fields, initial = {}, submitLabel = "Save", onSubmit }) {
  const { close } = useContext(UI);
  const [v, setV] = useState(() => Object.fromEntries(fields.map(f => [f.k, initial[f.k] ?? f.def ?? ""])));
  const [err, setErr] = useState(""), [busy, setBusy] = useState(false);
  const go = async e => {
    e.preventDefault();
    if (busy) return;
    setBusy(true);
    try { await onSubmit(v); close(); } catch (x) { setErr(x.message); setBusy(false); }
  };
  return (
    <form onSubmit={go}>
      {fields.map(f => (
        <label className="f" key={f.k}>{f.label}
          {f.options ? (
            <select value={v[f.k]} required onChange={e => setV({ ...v, [f.k]: e.target.value })}>
              <option value="" disabled>Choose…</option>
              {f.options.map(o => <option key={o.value} value={o.value}>{o.label}</option>)}
            </select>
          ) : (
            <input type={f.type || "text"} step={f.type === "number" ? "0.01" : undefined} min={f.type === "number" ? "0" : undefined}
              value={v[f.k]} required onChange={e => setV({ ...v, [f.k]: e.target.value })} />
          )}
        </label>
      ))}
      {err && <p className="err">{err}</p>}
      <div className="acts"><button type="button" className="btn" onClick={close}>Cancel</button><button className="btn pri" disabled={busy}>{submitLabel}</button></div>
    </form>
  );
}

function Confirm({ message, onYes }) {
  const { close } = useContext(UI);
  return (<>
    <p>{message}</p>
    <div className="acts"><button className="btn" onClick={close}>Cancel</button>
      <button className="btn pri" onClick={async () => { await onYes(); close(); }}>Delete</button></div>
  </>);
}

function TransferForm({ rows }) {
  const { close, uid } = useContext(UI);
  const [from, setFrom] = useState(rows[0].id), [to, setTo] = useState(rows[1].id);
  const [mode, setMode] = useState("amount"), [val, setVal] = useState(""), [err, setErr] = useState("");
  const src = rows.find(r => r.id === from);
  const amount = mode === "amount" ? +val : (src.bal * +val) / 100;
  const go = async e => {
    e.preventDefault();
    if (from === to) return setErr("Choose two different envelopes.");
    if (!(amount > 0)) return setErr("Enter a value above zero.");
    if (amount > src.bal + 0.001) return setErr(`${src.name} only has ${K(src.bal)} available.`);
    await addDoc(col(uid, "transfers"), { from, to, amount: +amount.toFixed(2), mode, date: today(), createdAt: Date.now() });
    close();
  };
  const sel = (v, set) => <select value={v} onChange={e => set(e.target.value)}>{rows.map(r => <option key={r.id} value={r.id}>{r.name} ({K(r.bal)})</option>)}</select>;
  return (
    <form onSubmit={go}>
      <label className="f">From{sel(from, setFrom)}</label>
      <label className="f">To{sel(to, setTo)}</label>
      <div className="seg">
        <button type="button" className={mode === "amount" ? "on" : ""} onClick={() => setMode("amount")}>Amount ({symbol()})</button>
        <button type="button" className={mode === "percent" ? "on" : ""} onClick={() => setMode("percent")}>Percentage of balance</button>
      </div>
      <label className="f">{mode === "amount" ? "Amount" : "Percentage"}
        <input type="number" step="0.01" min="0" value={val} onChange={e => setVal(e.target.value)} required /></label>
      {mode === "percent" && val > 0 && <p className="mute">Moves {K(amount)}</p>}
      {err && <p className="err">{err}</p>}
      <div className="acts"><button type="button" className="btn" onClick={close}>Cancel</button><button className="btn pri">Transfer</button></div>
    </form>
  );
}

/* ---------- Auth ---------- */
function Login() {
  const [email, setEmail] = useState(""), [pw, setPw] = useState(""), [mode, setMode] = useState("in"), [err, setErr] = useState("");
  const signIn = mode === "in";
  const run = async fn => {
    setErr("");
    try { await fn(); } catch (x) { setErr(clean(x)); }
  };
  const go = e => {
    e.preventDefault();
    run(() => (signIn ? signInWithEmailAndPassword : createUserWithEmailAndPassword)(auth, email, pw));
  };
  const reset = () => {
    if (!email) return setErr("Enter your email first.");
    run(async () => { await sendPasswordResetEmail(auth, email); setErr("If that account exists, a reset link is on its way."); });
  };
  return (
    <div className="login">
      <img className="login-logo" src={logo} alt="Mwata" />
      <form className="card login-card page" onSubmit={go}>
        <h2>{signIn ? "Sign in to your account" : "Create your account"}</h2>
        <p className="mute">{signIn ? "Sign in to your Mwata account to get started." : "Set up your Mwata account to get started."}</p>
        <label className="f">Email<input type="email" autoComplete="email" value={email} onChange={e => setEmail(e.target.value)} required /></label>
        <div className="pw-head"><label htmlFor="pw">Password</label>{signIn && <button type="button" className="link" onClick={reset}>Forgot password?</button>}</div>
        <label className="f"><input id="pw" type="password" autoComplete={signIn ? "current-password" : "new-password"} minLength={6} value={pw} onChange={e => setPw(e.target.value)} required /></label>
        {err && <p className="err">{err}</p>}
        <button className="btn pri wide">{signIn ? "Sign in" : "Create account"}</button>
        <p className="mute">{signIn ? "New to Mwata? " : "Have an account? "}
          <button type="button" className="link" onClick={() => setMode(signIn ? "up" : "in")}>{signIn ? "Create an account" : "Sign in"}</button></p>
      </form>
      <p className="mute">One Mwata account for every Mwata product.</p>
    </div>
  );
}

/* ---------- Shell ---------- */
function Shell({ user }) {
  const uid = user.uid;
  const envs = useCol(uid, "envelopes"), income = useCol(uid, "income"), expenses = useCol(uid, "expenses"), transfers = useCol(uid, "transfers");
  const [page, setPage] = usePage(), [modal, setModal] = useState(null);
  const error = useAppError();
  const [settings, setSettings] = useState({ nav: DEFAULT_NAV, showChart: true, showRecent: true, rollover: true, currency: "ZMW", theme: "system", name: "", startDay: 1, lowPct: 20 });
  setCurrency(settings.currency);
  owner = settings.name.trim();
  useEffect(() => {
    const dark = window.matchMedia("(prefers-color-scheme: dark)");
    const apply = () => { document.documentElement.dataset.theme = settings.theme === "system" ? (dark.matches ? "dark" : "light") : settings.theme; };
    apply();
    dark.addEventListener("change", apply);
    return () => dark.removeEventListener("change", apply);
  }, [settings.theme]);
  const dlg = useRef(null);
  useEffect(() => {
    const el = dlg.current;
    if (!el) return;
    if (modal && !el.open) el.showModal();
    if (!modal && el.open) el.close();
  }, [modal]);
  useEffect(() => onSnapshot(doc(db, "users", uid, "meta", "settings"), s => s.exists() && setSettings(p => ({ ...p, ...s.data() })), report), [uid]);

  const d = useMemo(() => {
    const since = periodStart(settings.startDay);
    const [y, m, day] = since.split("-").map(Number);
    const end = new Date(y, m, day).toLocaleDateString("en-CA");
    const now = x => x.date >= since && x.date < end;
    const past = x => settings.rollover && x.date < since;
    const ids = new Set(envs.map(e => e.id));
    const live = transfers.filter(t => ids.has(t.from) && ids.has(t.to));
    const totals = (e, when) => ({
      alloc: sum(income.filter(when), i => (+i.amount * +(i.alloc ? i.alloc[e.id] || 0 : e.pct || 0)) / 100),
      tin: sum(live.filter(t => t.to === e.id && when(t)), t => t.amount),
      tout: sum(live.filter(t => t.from === e.id && when(t)), t => t.amount),
      spent: sum(expenses.filter(x => x.envelopeId === e.id && when(x)), x => +x.amount),
    });
    const rows = envs.map(e => {
      const p = totals(e, past), c = totals(e, now);
      const alloc = p.alloc + p.tin - p.tout - p.spent + c.alloc;
      return { ...e, ...c, alloc, bal: alloc + c.tin - c.tout - c.spent };
    }).sort((a, b) => a.createdAt - b.createdAt);
    const carried = sum(income.filter(past), i => +i.amount) - sum(expenses.filter(past), x => +x.amount);
    const pool = carried + sum(income.filter(now), i => +i.amount);
    const pct = Math.round(sum(envs, e => +e.pct || 0) * 100) / 100;
    return { pool, carried, rows, spent: sum(expenses.filter(now), x => +x.amount), pct, income, expenses, transfers };
  }, [envs, income, expenses, transfers, settings.startDay, settings.rollover]);

  useEffect(() => {
    if (d.pct !== 100) return;
    const split = Object.fromEntries(envs.map(e => [e.id, +e.pct]));
    income.filter(i => !i.alloc).forEach(i => updateDoc(ref(uid, "income", i.id), { alloc: split }));
  }, [d.pct, envs, income, uid]);

  const ui = {
    uid,
    open: (title, node) => setModal({ title, node }),
    close: () => setModal(null),
    confirm: (message, onYes) => setModal({ title: "Are you sure?", node: <Confirm message={message} onYes={onYes} /> }),
    transfer: () => d.rows.length < 2
      ? setModal({ title: "Transfer funds", node: <p>Create at least two envelopes before transferring.</p> })
      : setModal({ title: "Transfer funds", node: <TransferForm rows={d.rows} /> }),
  };
  const order = [...settings.nav.filter(k => NAV[k]), ...DEFAULT_NAV.filter(k => !settings.nav.includes(k))];
  const Page = { start: GetStarted, dashboard: Dashboard, envelopes: Envelopes, income: Income, expenses: Expenses, settings: Settings }[page];

  const [narrow, setNarrow] = useState(() => window.matchMedia("(max-width: 760px)").matches);
  useEffect(() => {
    const mq = window.matchMedia("(max-width: 760px)");
    const update = () => setNarrow(mq.matches);
    mq.addEventListener("change", update);
    return () => mq.removeEventListener("change", update);
  }, []);
  const goTo = k => {
    setPage(k);
    if (narrow) document.getElementById("site-menu")?.hidePopover?.();
  };

  return (
    <UI.Provider value={ui}>
      <div className="shell">
        <nav className="side">
          <img className="logo" src={logo} alt="Mwata" />
          <button type="button" className="btn menu-btn" popovertarget="site-menu">☰ Menu</button>
          <div id="site-menu" className="menu" popover={narrow ? "auto" : undefined}>
            {order.map(k => <button key={k} className={"nav" + (page === k ? " on" : "")}
              aria-current={page === k ? "page" : undefined} onClick={() => goTo(k)}>{NAV[k]}</button>)}
            <button className="nav out" onClick={() => signOut(auth)}>Sign out</button>
          </div>
        </nav>
        <main>{error && <div className="warn" role="alert">{error}</div>}<div className="page" key={page}><Page d={d} go={setPage} settings={settings} user={user} /></div></main>
        <QuickAdd d={d} />
      </div>
      <dialog ref={dlg} className="modal" aria-labelledby="dlg-title" onClose={() => setModal(null)}
        onClick={e => {
          if (e.target !== e.currentTarget) return;
          const r = e.currentTarget.getBoundingClientRect();
          const outside = e.clientX < r.left || e.clientX > r.right || e.clientY < r.top || e.clientY > r.bottom;
          if (outside) setModal(null);
        }}>
        {modal && <>
          <button type="button" className="x" aria-label="Close" onClick={() => setModal(null)}>✕</button>
          <h1 id="dlg-title">{modal.title}</h1>{modal.node}
        </>}
      </dialog>
    </UI.Provider>
  );
}
const Head = ({ title, children }) => <div className="head"><h1>{title}</h1><div className="row">{children}</div></div>;
const Net = ({ r }) => (<>{r.tin > 0 && <span className="up">+{K(r.tin)} </span>}{r.tout > 0 && <span className="down">−{K(r.tout)}</span>}{!r.tin && !r.tout && <span className="mute">—</span>}</>);

const expenseFields = rows => [
  { k: "description", label: "Description" },
  { k: "amount", label: `Amount (${symbol()})`, type: "number" },
  { k: "envelopeId", label: "Envelope", options: rows.map(r => ({ value: r.id, label: r.name })) },
  { k: "date", label: "Date", type: "date", def: today() },
];
const expenseData = v => ({ description: v.description.trim(), amount: +v.amount, envelopeId: v.envelopeId, date: v.date });

function QuickAdd({ d }) {
  const { uid, open } = useContext(UI);
  const add = v => addDoc(col(uid, "expenses"), { ...expenseData(v), createdAt: Date.now() });
  return <button type="button" className="fab" aria-label="Add expense" onClick={() => open("Add expense",
    d.rows.length ? <FormBody fields={expenseFields(d.rows)} submitLabel="Add" onSubmit={add} /> : <p>Create an envelope first.</p>)}>+</button>;
}

function Restore() {
  const { uid, open, close } = useContext(UI);
  const names = ["envelopes", "income", "expenses", "transfers"];
  const restore = async data => {
    close();
    try {
      await wipeData(uid);
      for (const n of names) await Promise.all(data[n].map(({ id, ...v }, i) =>
        fs.setDoc(ref(uid, n, id), n === "envelopes" ? { createdAt: i, ...v } : v)));
      if (data.settings) await fs.setDoc(doc(db, "users", uid, "meta", "settings"), data.settings);
    } catch (x) { report(x); }
  };
  const pick = async e => {
    const file = e.target.files[0];
    e.target.value = "";
    if (!file) return;
    try {
      const data = JSON.parse(await file.text());
      if (!names.every(n => Array.isArray(data[n]) && data[n].every(x => x.id))) throw new Error("Not a Cash Capsule backup.");
      open("Restore backup", <><p>This replaces all your current data.</p>
        <div className="acts"><button className="btn" onClick={close}>Cancel</button><button className="btn pri" onClick={() => restore(data)}>Replace</button></div></>);
    } catch (x) { open("Couldn't read file", <p>{x.message}</p>); }
  };
  return <label className="f">Restore from backup<input type="file" accept=".json" onChange={pick} /></label>;
}

/* ---------- Pages ---------- */
function GetStarted({ d, go }) {
  const steps = [
    ["Add your income", d.income.length > 0, "income"],
    ["Create your envelopes", d.rows.length > 0, "envelopes"],
    ["Allocate 100% of your income", d.pct === 100, "envelopes"],
    ["Log your first expense", d.expenses.length > 0, "expenses"],
    ["Move money between envelopes", d.transfers.length > 0, "envelopes"],
  ];
  return (<>
    <Head title="Get started" />
    {steps.map(([t, done, to]) => (
      <div className="card step" key={t}><span className={"tick" + (done ? " done" : "")}>{done ? "✓" : ""}</span>
        <span style={{ flex: 1 }}>{t}</span>{!done && <button className="btn sm" onClick={() => go(to)}>Go</button>}</div>
    ))}
  </>);
}

function Dashboard({ d, settings }) {
  const { transfer } = useContext(UI);
  const recent = [...d.expenses].sort((a, b) => b.date.localeCompare(a.date)).slice(0, 5);
  const byId = Object.fromEntries(d.rows.map(r => [r.id, r]));
  const low = d.rows.filter(r => {
    const funded = r.alloc + r.tin - r.tout;
    return settings.lowPct > 0 && funded > 0 && r.bal < (funded * settings.lowPct) / 100;
  });
  return (<>
    <Head title={settings.name ? `Hi, ${settings.name}` : "Dashboard"}><button className="btn" onClick={() => exportSummary(d, settings)}>Download summary</button><button className="btn pri" onClick={transfer}>Transfer</button></Head>
    <div className="grid">
      <div className="card stat"><span className="mute">Income pool</span><b>{K(d.pool)}</b></div>
      <div className="card stat"><span className="mute">Spent</span><b className="down">{K(d.spent)}</b></div>
      <div className="card stat"><span className="mute">Remaining</span><b className="up">{K(d.pool - d.spent)}</b></div>
      <div className="card stat"><span className="mute">Carried over</span><b>{K(d.carried)}</b></div>
    </div>
    {low.length > 0 && <div className="warn">Low balance: {low.map(r => `${r.name} (${K(r.bal)})`).join(", ")}</div>}
    <div className="grid">
            {d.rows.map(r => {
        const funded = r.alloc + r.tin - r.tout;
        const used = funded > 0 ? (r.spent / funded) * 100 : r.spent > 0 || r.bal < 0 ? 100 : 0;
        const health = used >= 85 ? "#dc2626" : used >= 60 ? "#f59e0b" : "#16a34a";
        return (
          <div className="card" key={r.id}>
            <div className="row" style={{ justifyContent: "space-between" }}><span><i className="dot" style={{ background: r.color }} />{r.name}</span><b>{K(r.bal)}</b></div>
            <div className="mute"><Net r={r} /></div>
            <div className="bar"><i style={{ width: Math.min(100, used) + "%", background: health }} /></div>
            <div className="mute" style={{ marginTop: 6, color: health }}>{Math.round(used)}% used</div>
          </div>
        );
      })}
      {!d.rows.length && <div className="card mute">No envelopes yet. Create one from the Envelopes tab.</div>}
    </div>
    {settings.showChart && d.rows.length > 0 && (
      <div className="card chart"><ResponsiveContainer><BarChart data={d.rows.map(r => ({ name: r.name, Spent: r.spent, Balance: Math.max(r.bal, 0) }))}>
        <CartesianGrid strokeDasharray="3 3" vertical={false} /><XAxis dataKey="name" /><YAxis /><Tooltip formatter={K} />
        <Bar dataKey="Spent" fill="#b91c1c" radius={[4, 4, 0, 0]} /><Bar dataKey="Balance" fill="#15803d" radius={[4, 4, 0, 0]} />
      </BarChart></ResponsiveContainer></div>
    )}
    {settings.showRecent && (<><h3 style={{ margin: "20px 0 10px" }}>Recent expenses</h3>
      <table><tbody>{recent.map(x => <tr key={x.id}><td>{x.date}</td><td>{x.description}</td>
        <td><i className="dot" style={{ background: byId[x.envelopeId]?.color }} />{byId[x.envelopeId]?.name}</td><td className="num down">−{K(x.amount)}</td></tr>)}
        {!recent.length && <tr><td className="mute">Nothing logged yet.</td></tr>}</tbody></table></>)}
  </>);
}

function Envelopes({ d }) {
  const { uid, open, confirm, transfer } = useContext(UI);
  const fields = [
    { k: "name", label: "Name" },
    { k: "pct", label: "Share of income (%)", type: "number" },
    { k: "color", label: "Colour", options: COLORS.map((c, i) => ({ value: c, label: COLOR_NAMES[i] })), def: COLORS[d.rows.length % COLORS.length] },
  ];
  const save = id => async v => {
    const pct = +v.pct, others = d.pct - (id ? +d.rows.find(r => r.id === id).pct : 0);
    if (pct < 0 || others + pct > 100.001) throw new Error(`Allocations can't exceed 100%. You have ${(100 - others).toFixed(2)}% left.`);
    const data = { name: v.name.trim(), pct, color: v.color };
    id ? await updateDoc(ref(uid, "envelopes", id), data) : await addDoc(col(uid, "envelopes"), { ...data, createdAt: Date.now() });
  };
  const nameOf = id => d.rows.find(r => r.id === id)?.name || "Deleted envelope";
  return (<>
    <Head title="Envelopes">
      <button className="btn" onClick={transfer}>Transfer</button>
      <button className="btn pri" onClick={() => open("Create envelope", <FormBody fields={fields} submitLabel="Create" onSubmit={save(null)} />)}>Create envelope</button>
      <button className="btn" disabled={!d.rows.length} onClick={() => exportSheet("envelopes",
        ["Envelope", "Share %", "Available", "Transferred in", "Transferred out", "Spent", "Balance", "Currency"],
        d.rows.map(r => [r.name, +r.pct, r.alloc, r.tin, r.tout, r.spent, r.bal, currencyCode()]))}>Export Excel</button>
    </Head>
    {d.pct !== 100 && d.rows.length > 0 && <div className="warn">{d.pct < 100 ? `${(100 - d.pct).toFixed(2)}% of your income is unallocated.` : "Allocations exceed 100%."}</div>}
    <table>
      <thead><tr><th>Envelope</th><th className="num">Available</th><th className="num">Transfers</th><th className="num">Spent</th><th className="num">Balance</th><th /></tr></thead>
      <tbody>{d.rows.map(r => (
        <tr key={r.id}>
          <td><i className="dot" style={{ background: r.color }} />{r.name}</td>
          <td className="num">{K(r.alloc)} <span className="mute">({+r.pct}%)</span></td>
          <td className="num"><Net r={r} /></td>
          <td className="num">{K(r.spent)}</td>
          <td className={"num " + (r.bal < 0 ? "down" : "")}><b>{K(r.bal)}</b></td>
          <td className="num"><div className="row" style={{ justifyContent: "flex-end" }}>
            <button className="btn sm" onClick={() => open("Edit envelope", <FormBody fields={fields} initial={r} onSubmit={save(r.id)} />)}>Edit</button>
            <button className="btn sm bad" onClick={() => confirm(`Delete "${r.name}"? Its expenses stay in your history.`, () => deleteDoc(ref(uid, "envelopes", r.id)))}>Delete</button></div></td>
        </tr>))}
        {!d.rows.length && <tr><td colSpan="6" className="mute">No envelopes yet. Create your first one.</td></tr>}</tbody>
    </table>
    {d.transfers.length > 0 && (<>
      <h3 style={{ margin: "20px 0 10px" }}>Transfer history</h3>
      <table><tbody>{[...d.transfers].sort((a, b) => b.createdAt - a.createdAt).map(t => (
        <tr key={t.id}><td>{t.date}</td><td>{nameOf(t.from)} → {nameOf(t.to)}</td><td className="num">{K(t.amount)}</td>
          <td className="num"><button className="btn sm bad" onClick={() => confirm("Delete this transfer and reverse it?", () => deleteDoc(ref(uid, "transfers", t.id)))}>Undo</button></td></tr>))}
      </tbody></table></>)}
  </>);
}

function Income({ d }) {
  const { uid, open, confirm } = useContext(UI);
  const fields = [{ k: "source", label: "Source" }, { k: "amount", label: `Amount (${symbol()})`, type: "number" }, { k: "date", label: "Date", type: "date", def: today() }];
  const save = id => async v => {
    const data = { source: v.source.trim(), amount: +v.amount, date: v.date };
    id ? await updateDoc(ref(uid, "income", id), data) : await addDoc(col(uid, "income"), { ...data, createdAt: Date.now() });
  };
  const monthly = Object.entries(d.income.reduce((m, i) => ({ ...m, [i.date.slice(0, 7)]: (m[i.date.slice(0, 7)] || 0) + +i.amount }), {}))
    .sort().map(([month, Income]) => ({ month, Income }));
  const sorted = [...d.income].sort((a, b) => b.date.localeCompare(a.date));
  const slices = d.rows.filter(r => r.alloc > 0);
  return (<>
    <Head title="Income"><button className="btn pri" onClick={() => open("Add income", <FormBody fields={fields} submitLabel="Add" onSubmit={save(null)} />)}>Add income</button>
      <button className="btn" disabled={!sorted.length} onClick={() => exportSheet("income",
        ["Date", "Source", "Amount", "Currency"],
        sorted.map(i => [i.date, i.source, +i.amount, currencyCode()]))}>Export Excel</button></Head>
    <div className="grid">
      <div className="card"><div className="mute">Monthly income</div><div className="chart"><ResponsiveContainer><BarChart data={monthly}>
        <CartesianGrid strokeDasharray="3 3" vertical={false} /><XAxis dataKey="month" /><YAxis /><Tooltip formatter={K} /><Bar dataKey="Income" fill="#377DFF" radius={[4, 4, 0, 0]} /></BarChart></ResponsiveContainer></div></div>
      <div className="card"><div className="mute">Allocation by envelope</div><div className="chart"><ResponsiveContainer><PieChart>
        <Pie data={slices} dataKey="alloc" nameKey="name" innerRadius={50}>{slices.map(r => <Cell key={r.id} fill={r.color} />)}</Pie><Tooltip formatter={K} /></PieChart></ResponsiveContainer></div></div>
    </div>
    <table><thead><tr><th>Date</th><th>Source</th><th className="num">Amount</th><th /></tr></thead>
      <tbody>{sorted.map(i => (
        <tr key={i.id}><td>{i.date}</td><td>{i.source}</td><td className="num up">+{K(i.amount)}</td>
          <td className="num"><div className="row" style={{ justifyContent: "flex-end" }}>
            <button className="btn sm" onClick={() => open("Edit income", <FormBody fields={fields} initial={i} onSubmit={save(i.id)} />)}>Edit</button>
            <button className="btn sm bad" onClick={() => confirm("Delete this income entry? Envelope balances will update.", () => deleteDoc(ref(uid, "income", i.id)))}>Delete</button></div></td></tr>))}
        {!sorted.length && <tr><td colSpan="4" className="mute">No income logged yet.</td></tr>}</tbody></table>
  </>);
}

function Expenses({ d }) {
  const { uid, open, confirm } = useContext(UI);
  const [page, setPage] = useState(0), [q, setQ] = useState(""), PER = 8;
  const byId = Object.fromEntries(d.rows.map(r => [r.id, r]));
  const fields = expenseFields(d.rows);
  const save = id => async v => {
    const data = expenseData(v);
    id ? await updateDoc(ref(uid, "expenses", id), data) : await addDoc(col(uid, "expenses"), { ...data, createdAt: Date.now() });
  };
  const sorted = d.expenses.filter(x => `${x.description} ${byId[x.envelopeId]?.name || ""} ${x.date}`.toLowerCase().includes(q.toLowerCase()))
    .sort((a, b) => b.date.localeCompare(a.date) || b.createdAt - a.createdAt);
  const pages = Math.max(1, Math.ceil(sorted.length / PER)), cur = Math.min(page, pages - 1);
  return (<>
    <Head title="Expenses">
      <button className="btn pri" onClick={() => open("Add expense", d.rows.length
        ? <FormBody fields={fields} submitLabel="Add" onSubmit={save(null)} />
        : <p>Create an envelope first so the expense has somewhere to go.</p>)}>Add expense</button>
      <button className="btn" disabled={!sorted.length} onClick={() => exportSheet("expenses",
        ["Date", "Description", "Envelope", "Amount", "Currency"],
        sorted.map(x => [x.date, x.description, byId[x.envelopeId]?.name || "Deleted envelope", +x.amount, currencyCode()]))}>Export Excel</button></Head>
    <label className="f">Search<input type="search" value={q} onChange={e => { setQ(e.target.value); setPage(0); }} /></label>
    <table><thead><tr><th>Date</th><th>Description</th><th>Envelope</th><th className="num">Amount</th><th /></tr></thead>
      <tbody>{sorted.slice(cur * PER, cur * PER + PER).map(x => (
        <tr key={x.id}><td>{x.date}</td><td>{x.description}</td>
          <td>{byId[x.envelopeId] ? <><i className="dot" style={{ background: byId[x.envelopeId].color }} />{byId[x.envelopeId].name}</> : <span className="mute">Deleted envelope</span>}</td>
          <td className="num down">−{K(x.amount)}</td>
          <td className="num"><div className="row" style={{ justifyContent: "flex-end" }}>
            <button className="btn sm" onClick={() => open("Edit expense", <FormBody fields={fields} initial={x} onSubmit={save(x.id)} />)}>Edit</button>
            <button className="btn sm bad" onClick={() => confirm(`Delete "${x.description}"?`, () => deleteDoc(ref(uid, "expenses", x.id)))}>Delete</button></div></td></tr>))}
        {!sorted.length && <tr><td colSpan="5" className="mute">{q ? "No matches." : "No expenses logged yet."}</td></tr>}</tbody></table>
    {pages > 1 && <div className="pager"><button className="btn sm" disabled={cur === 0} onClick={() => setPage(cur - 1)}>Previous</button>
      <span className="mute">Page {cur + 1} of {pages}</span><button className="btn sm" disabled={cur >= pages - 1} onClick={() => setPage(cur + 1)}>Next</button></div>}
  </>);
}

function Settings({ d, settings, user }) {
  const { uid, open } = useContext(UI);
  const [draft, setDraft] = useState(settings), [pw, setPw] = useState("");
  useEffect(() => setDraft(settings), [settings]);
  const move = (i, dir) => { const n = [...draft.nav]; const j = i + dir; if (j < 0 || j >= n.length) return;[n[i], n[j]] = [n[j], n[i]]; setDraft({ ...draft, nav: n }); };
  const save = async () => {
    try {
      await setDoc(doc(db, "users", uid, "meta", "settings"), draft, { merge: true });
      if (pw) { await updatePassword(auth.currentUser, pw); setPw(""); }
      open("Saved", <p>Your settings were saved.</p>);
    } catch (x) {
      open("Couldn't save", <p>{x.code === "auth/requires-recent-login" ? "To change your password, sign out, sign in again and retry." : x.message}</p>);
    }
  };
  const set = (k, v) => setDraft({ ...draft, [k]: v });
  const backup = () => {
    const data = { settings, envelopes: d.rows.map(({ id, name, pct, color, createdAt }) => ({ id, name, pct, color, createdAt })), income: d.income, expenses: d.expenses, transfers: d.transfers };
    const a = document.createElement("a");
    a.href = URL.createObjectURL(new Blob([JSON.stringify(data, null, 2)], { type: "application/json" }));
    a.download = `cash-capsule-backup-${today()}.json`;
    a.click();
    URL.revokeObjectURL(a.href);
  };
  const verify = async () => {
    try { await sendEmailVerification(auth.currentUser); open("Email sent", <p>Check your inbox for the verification link.</p>); }
    catch (x) { open("Couldn't send", <p>{clean(x)}</p>); }
  };
  const confirmField = { k: "confirm", label: "Type DELETE to confirm" };
  const reset = () => open("Reset all data", <FormBody fields={[confirmField]} submitLabel="Reset" onSubmit={async v => { mustType(v); await wipeData(uid); }} />);
  const remove = () => open("Delete account", <FormBody fields={[{ k: "password", label: "Your password", type: "password" }, confirmField]} submitLabel="Delete account"
    onSubmit={async v => {
      mustType(v);
      await reauthenticateWithCredential(auth.currentUser, EmailAuthProvider.credential(user.email, v.password));
      await wipeData(uid);
      await fs.deleteDoc(doc(db, "users", uid, "meta", "settings"));
      await deleteUser(auth.currentUser);
    }} />);
  return (<>
    <Head title="Settings" />
    <section className="sect"><h3>Profile and appearance</h3>
      <label className="f">Profile name<input maxLength={40} value={draft.name} onChange={e => set("name", e.target.value)} /></label>
      <label className="f">Theme<select value={draft.theme} onChange={e => set("theme", e.target.value)}>
        <option value="system">System</option><option value="light">Light</option><option value="dark">Dark</option></select></label></section>
    <section className="sect"><h3>Budgeting</h3>
      <label className="f">Budget month starts on day
        <select value={draft.startDay} onChange={e => set("startDay", +e.target.value)}>
          {Array.from({ length: 28 }, (_, i) => <option key={i} value={i + 1}>{i + 1}</option>)}</select></label>
      <label className="f">Low balance alert
        <select value={draft.lowPct} onChange={e => set("lowPct", +e.target.value)}>
          <option value={0}>Off</option>{[10, 20, 30, 50].map(n => <option key={n} value={n}>Below {n}%</option>)}</select></label></section>
    <section className="sect"><h3>Currency</h3>
      <label className="f">Display currency (amounts are not converted)
        <select value={draft.currency} onChange={e => set("currency", e.target.value)}>
          {Object.entries(CURRENCIES).map(([c, n]) => <option key={c} value={c}>{c}: {n}</option>)}
        </select></label></section>
    <section className="sect"><h3>Dashboard preferences</h3>
      <label className="pref">Show spending chart<input type="checkbox" checked={draft.showChart} onChange={e => set("showChart", e.target.checked)} /></label>
      <label className="pref">Show recent expenses<input type="checkbox" checked={draft.showRecent} onChange={e => set("showRecent", e.target.checked)} /></label>
      <label className="pref">Roll leftovers into next month<input type="checkbox" checked={draft.rollover} onChange={e => set("rollover", e.target.checked)} /></label></section>
    <section className="sect"><h3>Side panel order</h3>
      {draft.nav.map((k, i) => <div className="pref" key={k}><span>{NAV[k]}</span>
        <span className="row"><button className="btn sm" disabled={i === 0} onClick={() => move(i, -1)}>Up</button><button className="btn sm" disabled={i === draft.nav.length - 1} onClick={() => move(i, 1)}>Down</button></span></div>)}
      <button className="btn sm" style={{ marginTop: 10 }} onClick={() => set("nav", DEFAULT_NAV)}>Reset order</button></section>
    <section className="sect"><h3>Account</h3>
      <p className="mute">{user.email}</p>
      <label className="f">New password (leave blank to keep)
        <input type="password" autoComplete="new-password" minLength={6} value={pw} onChange={e => setPw(e.target.value)} /></label>
      {user.emailVerified ? <p className="mute">Email verified</p> : <button className="btn sm" onClick={verify}>Verify email</button>}</section>
    <section className="sect"><h3>Your data</h3>
      <div className="row"><button className="btn sm" onClick={backup}>Download backup</button>
        <button className="btn sm bad" onClick={reset}>Reset data</button>
        <button className="btn sm bad" onClick={remove}>Delete account</button></div>
      <Restore /></section>
    <div className="savebar"><button className="btn pri" onClick={save}>Save changes</button></div>
  </>);
}

export default function App() {
  const [user, setUser] = useState(undefined);
  useEffect(() => onAuthStateChanged(auth, setUser), []);
  if (user === undefined) return <div className="center mute">Loading…</div>;
  return user ? <Shell user={user} /> : <Login />;
}