import { createContext, useContext, useEffect, useMemo, useRef, useState } from "react";
import { onAuthStateChanged, signInWithEmailAndPassword, createUserWithEmailAndPassword, signOut, updatePassword, sendPasswordResetEmail, sendEmailVerification, EmailAuthProvider, reauthenticateWithCredential, deleteUser } from "firebase/auth";
import * as fs from "firebase/firestore";
import { Bar, BarChart, CartesianGrid, Cell, Pie, PieChart, ResponsiveContainer, Tooltip, XAxis, YAxis } from "recharts";
import { auth, db } from "./firebase";
import logo from "./logo.png";
import { downloadExcel } from "./exportExcel";

const { collection, doc, getDocs, onSnapshot } = fs;

const reportError = error => {
  console.error(error);
  const detail = error.code ? "Couldn't load or save your data. Check your connection and try again." : error.message;
  window.dispatchEvent(new CustomEvent("app-error", { detail }));
};

// Writes don't wait for the server; failures show up in a banner instead
const inBackground = write => (...args) => {
  write(...args).catch(reportError);
  return Promise.resolve();
};
const addDoc = inBackground(fs.addDoc);
const updateDoc = inBackground(fs.updateDoc);
const deleteDoc = inBackground(fs.deleteDoc);
const setDoc = inBackground(fs.setDoc);

const AppContext = createContext();
const NAV = { start: "Get Started", dashboard: "Dashboard", envelopes: "Envelopes", income: "Income", expenses: "Expenses", settings: "Settings" };
const DEFAULT_NAV = Object.keys(NAV);
const COLLECTIONS = ["envelopes", "income", "expenses", "transfers"];
const COLORS = ["#377DFF", "#7C3AED", "#EC4899", "#F59E0B", "#10B981", "#06B6D4", "#EF4444", "#64748B"];
const COLOR_NAMES = ["Blue", "Purple", "Pink", "Amber", "Green", "Cyan", "Red", "Slate"];
const CURRENCIES = { ZMW: "Zambian kwacha", USD: "US dollar", ZAR: "South African rand", GBP: "British pound", EUR: "Euro", BWP: "Botswana pula", MWK: "Malawian kwacha", TZS: "Tanzanian shilling", KES: "Kenyan shilling", CNY: "Chinese yuan" };

const createFormatter = currency => new Intl.NumberFormat("en-ZM", { style: "currency", currency, currencyDisplay: "narrowSymbol", minimumFractionDigits: 2, maximumFractionDigits: 2 });
let formatter = createFormatter("ZMW");
const setCurrency = code => { formatter = createFormatter(CURRENCIES[code] ? code : "ZMW"); };
const currencyCode = () => formatter.resolvedOptions().currency;
const currencySymbol = () => formatter.formatToParts(0).find(part => part.type === "currency").value;
const formatMoney = amount => formatter.format(Number(amount || 0));

// en-CA gives YYYY-MM-DD in local time
const today = () => new Date().toLocaleDateString("en-CA");
const sum = (items, getValue) => items.reduce((total, item) => total + getValue(item), 0);
const userCollection = (uid, name) => collection(db, "users", uid, name);
const userDoc = (uid, name, id) => doc(db, "users", uid, name, id);
const settingsDoc = uid => doc(db, "users", uid, "meta", "settings");

const authErrorMessage = error => ({
  "auth/invalid-credential": "Incorrect email or password.",
  "auth/wrong-password": "Incorrect email or password.",
  "auth/user-not-found": "Incorrect email or password.",
  "auth/email-already-in-use": "Couldn't create the account. Try signing in or resetting your password.",
  "auth/invalid-email": "Enter a valid email address.",
  "auth/weak-password": "Choose a stronger password.",
  "auth/too-many-requests": "Too many attempts. Please wait a while and try again.",
  "auth/network-request-failed": "No connection. Check your internet and try again.",
}[error.code] || "Something went wrong. Please try again.");

const REPORT_TITLES = { income: "Income Report", expenses: "Expense Report", envelopes: "Envelope Report" };
let ownerName = "";
const withOwner = title => (ownerName ? `${title} - ${ownerName}` : title);

const exportSheet = (kind, header, rows) =>
  downloadExcel(kind, [{ name: REPORT_TITLES[kind], title: withOwner(REPORT_TITLES[kind]), header, rows }], currencySymbol())
    .catch(error => console.error("Export failed", error));

function exportSummary(budget, settings) {
  const code = currencyCode();
  const envelopeNames = Object.fromEntries(budget.rows.map(row => [row.id, row.name]));
  const envelopeName = id => envelopeNames[id] || "Deleted envelope";
  const sheet = (name, header, rows) => ({ name, title: withOwner(`${name} Report`), header, rows });
  const newestFirst = list => [...list].sort((a, b) => b.date.localeCompare(a.date));
  const expenseRow = expense => [expense.date, expense.description, envelopeName(expense.envelopeId), +expense.amount];

  const statusRows = budget.rows.map(row => {
    const funded = row.alloc + row.tin - row.tout;
    const used = funded > 0 ? Math.round((row.spent / funded) * 100) : 0;
    const isLow = settings.lowPct > 0 && funded > 0 && row.bal < (funded * settings.lowPct) / 100;
    return [row.name, row.alloc, row.spent, row.bal, used, row.bal < 0 ? "Overspent" : isLow ? "Low balance" : "OK"];
  });

  return downloadExcel("cash-capsule-summary", [
    sheet("Overview", ["Item", "Amount", "Currency"], [
      ["Income pool", budget.pool, code],
      ["Total spent", budget.spent, code],
      ["Remaining", budget.pool - budget.spent, code],
      ["Carried over", budget.carried, code],
    ]),
    sheet("Envelope Status", ["Envelope", "Available", "Spent", "Balance", "Used %", "Status"], statusRows),
    sheet("Recent Expenses", ["Date", "Description", "Envelope", "Amount"], newestFirst(budget.expenses).slice(0, 5).map(expenseRow)),
    sheet("Transfers", ["Date", "From", "To", "Amount"], newestFirst(budget.transfers).map(t => [t.date, envelopeName(t.from), envelopeName(t.to), t.amount])),
    sheet("Income", ["Date", "Source", "Amount"], newestFirst(budget.income).map(entry => [entry.date, entry.source, +entry.amount])),
    sheet("All Expenses", ["Date", "Description", "Envelope", "Amount"], newestFirst(budget.expenses).map(expenseRow)),
  ], currencySymbol()).catch(error => console.error("Export failed", error));
}

// Before the start day, we're still in the month that began last calendar month
const periodStart = startDay => {
  const now = new Date();
  const monthsBack = now.getDate() < startDay ? 1 : 0;
  return new Date(now.getFullYear(), now.getMonth() - monthsBack, startDay).toLocaleDateString("en-CA");
};

async function wipeData(uid) {
  if (!navigator.onLine) throw new Error("Connect to the internet first.");
  for (const name of COLLECTIONS) {
    const snapshot = await getDocs(userCollection(uid, name));
    await Promise.all(snapshot.docs.map(docSnap => fs.deleteDoc(docSnap.ref)));
  }
}

const requireDeleteConfirmation = values => {
  if (values.confirm !== "DELETE") throw new Error("Type DELETE in capitals to confirm.");
};

function useUserCollection(uid, name) {
  const [rows, setRows] = useState([]);
  useEffect(() => onSnapshot(
    userCollection(uid, name),
    snapshot => setRows(snapshot.docs.map(d => ({ id: d.id, ...d.data() }))),
    reportError
  ), [uid, name]);
  return rows;
}

function useHashPage() {
  const readHash = () => (NAV[location.hash.slice(1)] ? location.hash.slice(1) : "dashboard");
  const [page, setPage] = useState(readHash);
  useEffect(() => {
    const onHashChange = () => setPage(readHash());
    window.addEventListener("hashchange", onHashChange);
    return () => window.removeEventListener("hashchange", onHashChange);
  }, []);
  return [page, key => { location.hash = key; }];
}

function useAppError() {
  const [error, setError] = useState("");
  useEffect(() => {
    const showError = event => setError(event.detail);
    window.addEventListener("app-error", showError);
    return () => window.removeEventListener("app-error", showError);
  }, []);
  return error;
}

/* Modals */

function FormBody({ fields, initial = {}, submitLabel = "Save", onSubmit }) {
  const { close } = useContext(AppContext);
  const [values, setValues] = useState(() => Object.fromEntries(fields.map(f => [f.k, initial[f.k] ?? f.def ?? ""])));
  const [err, setErr] = useState(""), [busy, setBusy] = useState(false);
  const setValue = (key, value) => setValues({ ...values, [key]: value });

  const handleSubmit = async e => {
    e.preventDefault();
    if (busy) return;
    setBusy(true);
    try {
      await onSubmit(values);
      close();
    } catch (error) {
      setErr(error.code ? authErrorMessage(error) : error.message);
      setBusy(false);
    }
  };

  return (
    <form onSubmit={handleSubmit}>
      {fields.map(f => (
        <label className="f" key={f.k}>{f.label}
          {f.options ? (
            <select value={values[f.k]} required onChange={e => setValue(f.k, e.target.value)}>
              <option value="" disabled>Choose…</option>
              {f.options.map(o => <option key={o.value} value={o.value}>{o.label}</option>)}
            </select>
          ) : (
            <input type={f.type || "text"} step={f.type === "number" ? "0.01" : undefined} min={f.type === "number" ? "0" : undefined}
              value={values[f.k]} required onChange={e => setValue(f.k, e.target.value)} />
          )}
        </label>
      ))}
      {err && <p className="err">{err}</p>}
      <div className="acts"><button type="button" className="btn" onClick={close}>Cancel</button><button className="btn pri" disabled={busy}>{submitLabel}</button></div>
    </form>
  );
}

function Confirm({ message, onYes }) {
  const { close } = useContext(AppContext);
  return (<>
    <p>{message}</p>
    <div className="acts"><button className="btn" onClick={close}>Cancel</button>
      <button className="btn pri" onClick={async () => { await onYes(); close(); }}>Delete</button></div>
  </>);
}

function TransferForm({ rows }) {
  const { close, uid } = useContext(AppContext);
  const [from, setFrom] = useState(rows[0].id), [to, setTo] = useState(rows[1].id);
  const [mode, setMode] = useState("amount"), [value, setValue] = useState(""), [err, setErr] = useState("");
  const source = rows.find(r => r.id === from);
  const amount = mode === "amount" ? +value : (source.bal * +value) / 100;

  const handleSubmit = async e => {
    e.preventDefault();
    if (from === to) return setErr("Choose two different envelopes.");
    if (!(amount > 0)) return setErr("Enter a value above zero.");
    // Small tolerance for floating point rounding
    if (amount > source.bal + 0.001) return setErr(`${source.name} only has ${formatMoney(source.bal)} available.`);
    await addDoc(userCollection(uid, "transfers"), { from, to, amount: +amount.toFixed(2), mode, date: today(), createdAt: Date.now() });
    close();
  };

  const envelopeSelect = (selected, onSelect) => (
    <select value={selected} onChange={e => onSelect(e.target.value)}>
      {rows.map(r => <option key={r.id} value={r.id}>{r.name} ({formatMoney(r.bal)})</option>)}
    </select>
  );

  return (
    <form onSubmit={handleSubmit}>
      <label className="f">From{envelopeSelect(from, setFrom)}</label>
      <label className="f">To{envelopeSelect(to, setTo)}</label>
      <div className="seg">
        <button type="button" className={mode === "amount" ? "on" : ""} onClick={() => setMode("amount")}>Amount ({currencySymbol()})</button>
        <button type="button" className={mode === "percent" ? "on" : ""} onClick={() => setMode("percent")}>Percentage of balance</button>
      </div>
      <label className="f">{mode === "amount" ? "Amount" : "Percentage"}
        <input type="number" step="0.01" min="0" value={value} onChange={e => setValue(e.target.value)} required /></label>
      {mode === "percent" && value > 0 && <p className="mute">Moves {formatMoney(amount)}</p>}
      {err && <p className="err">{err}</p>}
      <div className="acts"><button type="button" className="btn" onClick={close}>Cancel</button><button className="btn pri">Transfer</button></div>
    </form>
  );
}

/* Auth */

function Login() {
  const [email, setEmail] = useState(""), [password, setPassword] = useState(""), [mode, setMode] = useState("in"), [message, setMessage] = useState("");
  const isSignIn = mode === "in";

  const attempt = async action => {
    setMessage("");
    try { await action(); } catch (error) { setMessage(authErrorMessage(error)); }
  };
  const handleSubmit = e => {
    e.preventDefault();
    attempt(() => (isSignIn ? signInWithEmailAndPassword : createUserWithEmailAndPassword)(auth, email, password));
  };
  const resetPassword = () => {
    if (!email) return setMessage("Enter your email first.");
    attempt(async () => {
      await sendPasswordResetEmail(auth, email);
      setMessage("If that account exists, a reset link is on its way.");
    });
  };

  return (
    <div className="login">
      <img className="login-logo" src={logo} alt="Mwata" />
      <form className="card login-card page" onSubmit={handleSubmit}>
        <h2>{isSignIn ? "Sign in to your account" : "Create your account"}</h2>
        <p className="mute">{isSignIn ? "Sign in to your Mwata account to get started." : "Set up your Mwata account to get started."}</p>
        <label className="f">Email<input type="email" autoComplete="email" value={email} onChange={e => setEmail(e.target.value)} required /></label>
        <div className="pw-head"><label htmlFor="pw">Password</label>{isSignIn && <button type="button" className="link" onClick={resetPassword}>Forgot password?</button>}</div>
        <label className="f"><input id="pw" type="password" autoComplete={isSignIn ? "current-password" : "new-password"} minLength={6} value={password} onChange={e => setPassword(e.target.value)} required /></label>
        {message && <p className="err">{message}</p>}
        <button className="btn pri wide">{isSignIn ? "Sign in" : "Create account"}</button>
        <p className="mute">{isSignIn ? "New to Mwata? " : "Have an account? "}
          <button type="button" className="link" onClick={() => setMode(isSignIn ? "up" : "in")}>{isSignIn ? "Create an account" : "Sign in"}</button></p>
      </form>
      <p className="mute">One Mwata account for every Mwata product.</p>
    </div>
  );
}

/* Shell */

function Shell({ user }) {
  const uid = user.uid;
  const envelopes = useUserCollection(uid, "envelopes");
  const income = useUserCollection(uid, "income");
  const expenses = useUserCollection(uid, "expenses");
  const transfers = useUserCollection(uid, "transfers");
  const [page, setPage] = useHashPage();
  const [modal, setModal] = useState(null);
  const error = useAppError();
  const [settings, setSettings] = useState({ nav: DEFAULT_NAV, showChart: true, showRecent: true, rollover: true, currency: "ZMW", theme: "system", name: "", startDay: 1, lowPct: 20 });
  setCurrency(settings.currency);
  ownerName = settings.name.trim();

  useEffect(() => {
    const darkQuery = window.matchMedia("(prefers-color-scheme: dark)");
    const applyTheme = () => {
      document.documentElement.dataset.theme = settings.theme === "system" ? (darkQuery.matches ? "dark" : "light") : settings.theme;
    };
    applyTheme();
    darkQuery.addEventListener("change", applyTheme);
    return () => darkQuery.removeEventListener("change", applyTheme);
  }, [settings.theme]);

  const dialogRef = useRef(null);
  useEffect(() => {
    const dialog = dialogRef.current;
    if (!dialog) return;
    if (modal && !dialog.open) dialog.showModal();
    if (!modal && dialog.open) dialog.close();
  }, [modal]);

  useEffect(() => onSnapshot(
    settingsDoc(uid),
    snapshot => snapshot.exists() && setSettings(prev => ({ ...prev, ...snapshot.data() })),
    reportError
  ), [uid]);

  const budget = useMemo(() => {
    const since = periodStart(settings.startDay);
    // month is 1-based here but 0-based in Date, so this is one month after `since`
    const [year, month, day] = since.split("-").map(Number);
    const end = new Date(year, month, day).toLocaleDateString("en-CA");
    const isCurrent = entry => entry.date >= since && entry.date < end;
    const isPast = entry => settings.rollover && entry.date < since;

    // Ignore transfers involving deleted envelopes
    const envelopeIds = new Set(envelopes.map(env => env.id));
    const validTransfers = transfers.filter(t => envelopeIds.has(t.from) && envelopeIds.has(t.to));

    const totalsFor = (env, inPeriod) => ({
      alloc: sum(income.filter(inPeriod), entry => (+entry.amount * +(entry.alloc ? entry.alloc[env.id] || 0 : env.pct || 0)) / 100),
      tin: sum(validTransfers.filter(t => t.to === env.id && inPeriod(t)), t => t.amount),
      tout: sum(validTransfers.filter(t => t.from === env.id && inPeriod(t)), t => t.amount),
      spent: sum(expenses.filter(x => x.envelopeId === env.id && inPeriod(x)), x => +x.amount),
    });

    const rows = envelopes.map(env => {
      const past = totalsFor(env, isPast);
      const current = totalsFor(env, isCurrent);
      // Leftovers from earlier periods are added to this period's allocation
      const alloc = past.alloc + past.tin - past.tout - past.spent + current.alloc;
      return { ...env, ...current, alloc, bal: alloc + current.tin - current.tout - current.spent };
    }).sort((a, b) => a.createdAt - b.createdAt);

    const carried = sum(income.filter(isPast), entry => +entry.amount) - sum(expenses.filter(isPast), x => +x.amount);
    const pool = carried + sum(income.filter(isCurrent), entry => +entry.amount);
    const spent = sum(expenses.filter(isCurrent), x => +x.amount);
    const pct = Math.round(sum(envelopes, env => +env.pct || 0) * 100) / 100;

    return { pool, carried, rows, spent, pct, income, expenses, transfers };
  }, [envelopes, income, expenses, transfers, settings.startDay, settings.rollover]);

  // At 100% allocated, lock in the split so later changes don't rewrite history
  useEffect(() => {
    if (budget.pct !== 100) return;
    const split = Object.fromEntries(envelopes.map(env => [env.id, +env.pct]));
    income.filter(entry => !entry.alloc).forEach(entry => updateDoc(userDoc(uid, "income", entry.id), { alloc: split }));
  }, [budget.pct, envelopes, income, uid]);

  const context = {
    uid,
    open: (title, node) => setModal({ title, node }),
    close: () => setModal(null),
    confirm: (message, onYes) => setModal({ title: "Are you sure?", node: <Confirm message={message} onYes={onYes} /> }),
    transfer: () => budget.rows.length < 2
      ? setModal({ title: "Transfer funds", node: <p>Create at least two envelopes before transferring.</p> })
      : setModal({ title: "Transfer funds", node: <TransferForm rows={budget.rows} /> }),
  };

  // Saved order first, then any pages missing from it
  const navOrder = [...settings.nav.filter(k => NAV[k]), ...DEFAULT_NAV.filter(k => !settings.nav.includes(k))];
  const Page = { start: GetStarted, dashboard: Dashboard, envelopes: Envelopes, income: Income, expenses: Expenses, settings: Settings }[page];

  const [isNarrow, setIsNarrow] = useState(() => window.matchMedia("(max-width: 760px)").matches);
  useEffect(() => {
    const query = window.matchMedia("(max-width: 760px)");
    const update = () => setIsNarrow(query.matches);
    query.addEventListener("change", update);
    return () => query.removeEventListener("change", update);
  }, []);

  const goTo = key => {
    setPage(key);
    if (isNarrow) document.getElementById("site-menu")?.hidePopover?.();
  };

  const closeOnBackdropClick = e => {
    if (e.target !== e.currentTarget) return;
    const box = e.currentTarget.getBoundingClientRect();
    const outside = e.clientX < box.left || e.clientX > box.right || e.clientY < box.top || e.clientY > box.bottom;
    if (outside) setModal(null);
  };

  return (
    <AppContext.Provider value={context}>
      <div className="shell">
        <nav className="side">
          <img className="logo" src={logo} alt="Mwata" />
          <button type="button" className="btn menu-btn" popovertarget="site-menu">☰ Menu</button>
          <div id="site-menu" className="menu" popover={isNarrow ? "auto" : undefined}>
            {navOrder.map(k => <button key={k} className={"nav" + (page === k ? " on" : "")}
              aria-current={page === k ? "page" : undefined} onClick={() => goTo(k)}>{NAV[k]}</button>)}
            <button className="nav out" onClick={() => signOut(auth)}>Sign out</button>
          </div>
        </nav>
        <main>{error && <div className="warn" role="alert">{error}</div>}<div className="page" key={page}><Page budget={budget} go={setPage} settings={settings} user={user} /></div></main>
        {page === "dashboard" && <QuickAdd budget={budget} />}
      </div>
      <dialog ref={dialogRef} className="modal" aria-labelledby="dlg-title" onClose={() => setModal(null)} onClick={closeOnBackdropClick}>
        {modal && <>
          <button type="button" className="x" aria-label="Close" onClick={() => setModal(null)}>✕</button>
          <h1 id="dlg-title">{modal.title}</h1>{modal.node}
        </>}
      </dialog>
    </AppContext.Provider>
  );
}

const Head = ({ title, children }) => <div className="head"><h1>{title}</h1><div className="row">{children}</div></div>;
const Net = ({ r }) => (<>{r.tin > 0 && <span className="up">+{formatMoney(r.tin)} </span>}{r.tout > 0 && <span className="down">−{formatMoney(r.tout)}</span>}{!r.tin && !r.tout && <span className="mute">—</span>}</>);

const expenseFields = rows => [
  { k: "description", label: "Description" },
  { k: "amount", label: `Amount (${currencySymbol()})`, type: "number" },
  { k: "envelopeId", label: "Envelope", options: rows.map(r => ({ value: r.id, label: r.name })) },
  { k: "date", label: "Date", type: "date", def: today() },
];
const toExpense = values => ({ description: values.description.trim(), amount: +values.amount, envelopeId: values.envelopeId, date: values.date });

function QuickAdd({ budget }) {
  const { uid, open } = useContext(AppContext);
  const addExpense = values => addDoc(userCollection(uid, "expenses"), { ...toExpense(values), createdAt: Date.now() });
  return <button type="button" className="fab" aria-label="Add expense" onClick={() => open("Add expense",
    budget.rows.length ? <FormBody fields={expenseFields(budget.rows)} submitLabel="Add" onSubmit={addExpense} /> : <p>Create an envelope first.</p>)}>+</button>;
}

function Restore() {
  const { uid, open, close } = useContext(AppContext);

  const restore = async data => {
    close();
    try {
      await wipeData(uid);
      // These use fs.setDoc directly because we want to wait for each write
      for (const name of COLLECTIONS) {
        await Promise.all(data[name].map(({ id, ...values }, i) =>
          fs.setDoc(userDoc(uid, name, id), name === "envelopes" ? { createdAt: i, ...values } : values)));
      }
      if (data.settings) await fs.setDoc(settingsDoc(uid), data.settings);
    } catch (error) {
      reportError(error);
    }
  };

  const pickFile = async e => {
    const file = e.target.files[0];
    // Clear the input so the same file can be picked again
    e.target.value = "";
    if (!file) return;
    try {
      const data = JSON.parse(await file.text());
      const isBackup = COLLECTIONS.every(name => Array.isArray(data[name]) && data[name].every(item => item.id));
      if (!isBackup) throw new Error("Not a Cash Capsule backup.");
      open("Restore backup", <><p>This replaces all your current data.</p>
        <div className="acts"><button className="btn" onClick={close}>Cancel</button><button className="btn pri" onClick={() => restore(data)}>Replace</button></div></>);
    } catch (error) {
      open("Couldn't read file", <p>{error.message}</p>);
    }
  };

  return <label className="f">Restore from backup<input type="file" accept=".json" onChange={pickFile} /></label>;
}

/* Pages */

function GetStarted({ budget, go }) {
  const steps = [
    ["Add your income", budget.income.length > 0, "income"],
    ["Create your envelopes", budget.rows.length > 0, "envelopes"],
    ["Allocate 100% of your income", budget.pct === 100, "envelopes"],
    ["Log your first expense", budget.expenses.length > 0, "expenses"],
    ["Move money between envelopes", budget.transfers.length > 0, "envelopes"],
  ];
  return (<>
    <Head title="Get started" />
    {steps.map(([label, done, target]) => (
      <div className="card step" key={label}><span className={"tick" + (done ? " done" : "")}>{done ? "✓" : ""}</span>
        <span style={{ flex: 1 }}>{label}</span>{!done && <button className="btn sm" onClick={() => go(target)}>Go</button>}</div>
    ))}
  </>);
}

function Dashboard({ budget, settings }) {
  const { transfer } = useContext(AppContext);
  const recent = [...budget.expenses].sort((a, b) => b.date.localeCompare(a.date)).slice(0, 5);
  const envelopeById = Object.fromEntries(budget.rows.map(r => [r.id, r]));
  const lowEnvelopes = budget.rows.filter(r => {
    const funded = r.alloc + r.tin - r.tout;
    return settings.lowPct > 0 && funded > 0 && r.bal < (funded * settings.lowPct) / 100;
  });

  return (<>
    <Head title={settings.name ? `Hi, ${settings.name}` : "Dashboard"}><button className="btn" onClick={() => exportSummary(budget, settings)}>Download summary</button><button className="btn pri" onClick={transfer}>Transfer</button></Head>
    <div className="grid">
      <div className="card stat"><span className="mute">Income pool</span><b>{formatMoney(budget.pool)}</b></div>
      <div className="card stat"><span className="mute">Spent</span><b className="down">{formatMoney(budget.spent)}</b></div>
      <div className="card stat"><span className="mute">Remaining</span><b className="up">{formatMoney(budget.pool - budget.spent)}</b></div>
      <div className="card stat"><span className="mute">Carried over</span><b>{formatMoney(budget.carried)}</b></div>
    </div>
    {lowEnvelopes.length > 0 && <div className="warn">Low balance: {lowEnvelopes.map(r => `${r.name} (${formatMoney(r.bal)})`).join(", ")}</div>}
    <div className="grid">
      {budget.rows.map(r => {
        const funded = r.alloc + r.tin - r.tout;
        const used = funded > 0 ? (r.spent / funded) * 100 : r.spent > 0 || r.bal < 0 ? 100 : 0;
        const healthColor = used >= 85 ? "#dc2626" : used >= 60 ? "#f59e0b" : "#16a34a";
        return (
          <div className="card" key={r.id}>
            <div className="row" style={{ justifyContent: "space-between" }}><span><i className="dot" style={{ background: r.color }} />{r.name}</span><b>{formatMoney(r.bal)}</b></div>
            <div className="mute"><Net r={r} /></div>
            <div className="bar"><i style={{ width: Math.min(100, used) + "%", background: healthColor }} /></div>
            <div className="mute" style={{ marginTop: 6, color: healthColor }}>{Math.round(used)}% used</div>
          </div>
        );
      })}
      {!budget.rows.length && <div className="card mute">No envelopes yet. Create one from the Envelopes tab.</div>}
    </div>
    {settings.showChart && budget.rows.length > 0 && (
      <div className="card chart"><ResponsiveContainer><BarChart data={budget.rows.map(r => ({ name: r.name, Spent: r.spent, Balance: Math.max(r.bal, 0) }))}>
        <CartesianGrid strokeDasharray="3 3" vertical={false} /><XAxis dataKey="name" /><YAxis /><Tooltip formatter={formatMoney} />
        <Bar dataKey="Spent" fill="#b91c1c" radius={[4, 4, 0, 0]} /><Bar dataKey="Balance" fill="#15803d" radius={[4, 4, 0, 0]} />
      </BarChart></ResponsiveContainer></div>
    )}
    {settings.showRecent && (<><h3 style={{ margin: "20px 0 10px" }}>Recent expenses</h3>
      <table><tbody>{recent.map(x => <tr key={x.id}><td>{x.date}</td><td>{x.description}</td>
        <td><i className="dot" style={{ background: envelopeById[x.envelopeId]?.color }} />{envelopeById[x.envelopeId]?.name}</td><td className="num down">−{formatMoney(x.amount)}</td></tr>)}
        {!recent.length && <tr><td className="mute">Nothing logged yet.</td></tr>}</tbody></table></>)}
  </>);
}

function Envelopes({ budget }) {
  const { uid, open, confirm, transfer } = useContext(AppContext);
  const fields = [
    { k: "name", label: "Name" },
    { k: "pct", label: "Share of income (%)", type: "number" },
    { k: "color", label: "Colour", options: COLORS.map((c, i) => ({ value: c, label: COLOR_NAMES[i] })), def: COLORS[budget.rows.length % COLORS.length] },
  ];

  const save = id => async values => {
    const pct = +values.pct;
    const others = budget.pct - (id ? +budget.rows.find(r => r.id === id).pct : 0);
    if (pct < 0 || others + pct > 100.001) throw new Error(`Allocations can't exceed 100%. You have ${(100 - others).toFixed(2)}% left.`);
    const data = { name: values.name.trim(), pct, color: values.color };
    id ? await updateDoc(userDoc(uid, "envelopes", id), data) : await addDoc(userCollection(uid, "envelopes"), { ...data, createdAt: Date.now() });
  };
  const nameOf = id => budget.rows.find(r => r.id === id)?.name || "Deleted envelope";

  return (<>
    <Head title="Envelopes">
      <button className="btn" onClick={transfer}>Transfer</button>
      <button className="btn pri" onClick={() => open("Create envelope", <FormBody fields={fields} submitLabel="Create" onSubmit={save(null)} />)}>Create envelope</button>
      <button className="btn" disabled={!budget.rows.length} onClick={() => exportSheet("envelopes",
        ["Envelope", "Share %", "Available", "Transferred in", "Transferred out", "Spent", "Balance", "Currency"],
        budget.rows.map(r => [r.name, +r.pct, r.alloc, r.tin, r.tout, r.spent, r.bal, currencyCode()]))}>Export Excel</button>
    </Head>
    {budget.pct !== 100 && budget.rows.length > 0 && <div className="warn">{budget.pct < 100 ? `${(100 - budget.pct).toFixed(2)}% of your income is unallocated.` : "Allocations exceed 100%."}</div>}
    <table>
      <thead><tr><th>Envelope</th><th className="num">Available</th><th className="num">Transfers</th><th className="num">Spent</th><th className="num">Balance</th><th /></tr></thead>
      <tbody>{budget.rows.map(r => (
        <tr key={r.id}>
          <td><i className="dot" style={{ background: r.color }} />{r.name}</td>
          <td className="num">{formatMoney(r.alloc)} <span className="mute">({+r.pct}%)</span></td>
          <td className="num"><Net r={r} /></td>
          <td className="num">{formatMoney(r.spent)}</td>
          <td className={"num " + (r.bal < 0 ? "down" : "")}><b>{formatMoney(r.bal)}</b></td>
          <td className="num"><div className="row" style={{ justifyContent: "flex-end" }}>
            <button className="btn sm" onClick={() => open("Edit envelope", <FormBody fields={fields} initial={r} onSubmit={save(r.id)} />)}>Edit</button>
            <button className="btn sm bad" onClick={() => confirm(`Delete "${r.name}"? Its expenses stay in your history.`, () => deleteDoc(userDoc(uid, "envelopes", r.id)))}>Delete</button></div></td>
        </tr>))}
        {!budget.rows.length && <tr><td colSpan="6" className="mute">No envelopes yet. Create your first one.</td></tr>}</tbody>
    </table>
    {budget.transfers.length > 0 && (<>
      <h3 style={{ margin: "20px 0 10px" }}>Transfer history</h3>
      <table><tbody>{[...budget.transfers].sort((a, b) => b.createdAt - a.createdAt).map(t => (
        <tr key={t.id}><td>{t.date}</td><td>{nameOf(t.from)} → {nameOf(t.to)}</td><td className="num">{formatMoney(t.amount)}</td>
          <td className="num"><button className="btn sm bad" onClick={() => confirm("Delete this transfer and reverse it?", () => deleteDoc(userDoc(uid, "transfers", t.id)))}>Undo</button></td></tr>))}
      </tbody></table></>)}
  </>);
}

function Income({ budget }) {
  const { uid, open, confirm } = useContext(AppContext);
  const fields = [{ k: "source", label: "Source" }, { k: "amount", label: `Amount (${currencySymbol()})`, type: "number" }, { k: "date", label: "Date", type: "date", def: today() }];

  const save = id => async values => {
    const data = { source: values.source.trim(), amount: +values.amount, date: values.date };
    id ? await updateDoc(userDoc(uid, "income", id), data) : await addDoc(userCollection(uid, "income"), { ...data, createdAt: Date.now() });
  };

  const totalsByMonth = budget.income.reduce((totals, entry) => {
    const month = entry.date.slice(0, 7);
    return { ...totals, [month]: (totals[month] || 0) + +entry.amount };
  }, {});
  const monthly = Object.entries(totalsByMonth).sort().map(([month, Income]) => ({ month, Income }));
  const sorted = [...budget.income].sort((a, b) => b.date.localeCompare(a.date));
  const slices = budget.rows.filter(r => r.alloc > 0);

  return (<>
    <Head title="Income"><button className="btn pri" onClick={() => open("Add income", <FormBody fields={fields} submitLabel="Add" onSubmit={save(null)} />)}>Add income</button>
      <button className="btn" disabled={!sorted.length} onClick={() => exportSheet("income",
        ["Date", "Source", "Amount", "Currency"],
        sorted.map(i => [i.date, i.source, +i.amount, currencyCode()]))}>Export Excel</button></Head>
    <div className="grid">
      <div className="card"><div className="mute">Monthly income</div><div className="chart"><ResponsiveContainer><BarChart data={monthly}>
        <CartesianGrid strokeDasharray="3 3" vertical={false} /><XAxis dataKey="month" /><YAxis /><Tooltip formatter={formatMoney} /><Bar dataKey="Income" fill="#377DFF" radius={[4, 4, 0, 0]} /></BarChart></ResponsiveContainer></div></div>
      <div className="card"><div className="mute">Allocation by envelope</div><div className="chart"><ResponsiveContainer><PieChart>
        <Pie data={slices} dataKey="alloc" nameKey="name" innerRadius={50}>{slices.map(r => <Cell key={r.id} fill={r.color} />)}</Pie><Tooltip formatter={formatMoney} /></PieChart></ResponsiveContainer></div></div>
    </div>
    <table><thead><tr><th>Date</th><th>Source</th><th className="num">Amount</th><th /></tr></thead>
      <tbody>{sorted.map(i => (
        <tr key={i.id}><td>{i.date}</td><td>{i.source}</td><td className="num up">+{formatMoney(i.amount)}</td>
          <td className="num"><div className="row" style={{ justifyContent: "flex-end" }}>
            <button className="btn sm" onClick={() => open("Edit income", <FormBody fields={fields} initial={i} onSubmit={save(i.id)} />)}>Edit</button>
            <button className="btn sm bad" onClick={() => confirm("Delete this income entry? Envelope balances will update.", () => deleteDoc(userDoc(uid, "income", i.id)))}>Delete</button></div></td></tr>))}
        {!sorted.length && <tr><td colSpan="4" className="mute">No income logged yet.</td></tr>}</tbody></table>
  </>);
}

function Expenses({ budget }) {
  const { uid, open, confirm } = useContext(AppContext);
  const [page, setPage] = useState(0), [query, setQuery] = useState("");
  const PER_PAGE = 8;
  const envelopeById = Object.fromEntries(budget.rows.map(r => [r.id, r]));
  const fields = expenseFields(budget.rows);

  const save = id => async values => {
    const data = toExpense(values);
    id ? await updateDoc(userDoc(uid, "expenses", id), data) : await addDoc(userCollection(uid, "expenses"), { ...data, createdAt: Date.now() });
  };

  const matches = budget.expenses
    .filter(x => `${x.description} ${envelopeById[x.envelopeId]?.name || ""} ${x.date}`.toLowerCase().includes(query.toLowerCase()))
    .sort((a, b) => b.date.localeCompare(a.date) || b.createdAt - a.createdAt);
  const pageCount = Math.max(1, Math.ceil(matches.length / PER_PAGE));
  // Deleting can leave us past the last page
  const currentPage = Math.min(page, pageCount - 1);

  return (<>
    <Head title="Expenses">
      <button className="btn pri" onClick={() => open("Add expense", budget.rows.length
        ? <FormBody fields={fields} submitLabel="Add" onSubmit={save(null)} />
        : <p>Create an envelope first so the expense has somewhere to go.</p>)}>Add expense</button>
      <button className="btn" disabled={!matches.length} onClick={() => exportSheet("expenses",
        ["Date", "Description", "Envelope", "Amount", "Currency"],
        matches.map(x => [x.date, x.description, envelopeById[x.envelopeId]?.name || "Deleted envelope", +x.amount, currencyCode()]))}>Export Excel</button></Head>
    <label className="f">Search<input type="search" value={query} onChange={e => { setQuery(e.target.value); setPage(0); }} /></label>
    <table><thead><tr><th>Date</th><th>Description</th><th>Envelope</th><th className="num">Amount</th><th /></tr></thead>
      <tbody>{matches.slice(currentPage * PER_PAGE, currentPage * PER_PAGE + PER_PAGE).map(x => (
        <tr key={x.id}><td>{x.date}</td><td>{x.description}</td>
          <td>{envelopeById[x.envelopeId] ? <><i className="dot" style={{ background: envelopeById[x.envelopeId].color }} />{envelopeById[x.envelopeId].name}</> : <span className="mute">Deleted envelope</span>}</td>
          <td className="num down">−{formatMoney(x.amount)}</td>
          <td className="num"><div className="row" style={{ justifyContent: "flex-end" }}>
            <button className="btn sm" onClick={() => open("Edit expense", <FormBody fields={fields} initial={x} onSubmit={save(x.id)} />)}>Edit</button>
            <button className="btn sm bad" onClick={() => confirm(`Delete "${x.description}"?`, () => deleteDoc(userDoc(uid, "expenses", x.id)))}>Delete</button></div></td></tr>))}
        {!matches.length && <tr><td colSpan="5" className="mute">{query ? "No matches." : "No expenses logged yet."}</td></tr>}</tbody></table>
    {pageCount > 1 && <div className="pager"><button className="btn sm" disabled={currentPage === 0} onClick={() => setPage(currentPage - 1)}>Previous</button>
      <span className="mute">Page {currentPage + 1} of {pageCount}</span><button className="btn sm" disabled={currentPage >= pageCount - 1} onClick={() => setPage(currentPage + 1)}>Next</button></div>}
  </>);
}

function Settings({ budget, settings, user }) {
  const { uid, open } = useContext(AppContext);
  const [draft, setDraft] = useState(settings), [password, setPassword] = useState("");
  useEffect(() => setDraft(settings), [settings]);
  const update = (key, value) => setDraft({ ...draft, [key]: value });

  const move = (index, direction) => {
    const nav = [...draft.nav];
    const target = index + direction;
    if (target < 0 || target >= nav.length) return;
    [nav[index], nav[target]] = [nav[target], nav[index]];
    setDraft({ ...draft, nav });
  };

  const save = async () => {
    try {
      await setDoc(settingsDoc(uid), draft, { merge: true });
      if (password) {
        await updatePassword(auth.currentUser, password);
        setPassword("");
      }
      open("Saved", <p>Your settings were saved.</p>);
    } catch (error) {
      open("Couldn't save", <p>{error.code === "auth/requires-recent-login" ? "To change your password, sign out, sign in again and retry." : authErrorMessage(error)}</p>);
    }
  };

  const downloadBackup = () => {
    // Keep only the stored envelope fields, not the calculated totals
    const envelopes = budget.rows.map(({ id, name, pct, color, createdAt }) => ({ id, name, pct, color, createdAt }));
    const data = { settings, envelopes, income: budget.income, expenses: budget.expenses, transfers: budget.transfers };
    const link = document.createElement("a");
    link.href = URL.createObjectURL(new Blob([JSON.stringify(data, null, 2)], { type: "application/json" }));
    link.download = `cash-capsule-backup-${today()}.json`;
    link.click();
    URL.revokeObjectURL(link.href);
  };

  const verifyEmail = async () => {
    try {
      await sendEmailVerification(auth.currentUser);
      open("Email sent", <p>Check your inbox for the verification link.</p>);
    } catch (error) {
      open("Couldn't send", <p>{authErrorMessage(error)}</p>);
    }
  };

  const confirmField = { k: "confirm", label: "Type DELETE to confirm" };

  const resetData = () => open("Reset all data", <FormBody fields={[confirmField]} submitLabel="Reset" onSubmit={async values => {
    requireDeleteConfirmation(values);
    await wipeData(uid);
  }} />);

  const deleteAccount = () => open("Delete account", <FormBody fields={[{ k: "password", label: "Your password", type: "password" }, confirmField]} submitLabel="Delete account"
    onSubmit={async values => {
      requireDeleteConfirmation(values);
      await reauthenticateWithCredential(auth.currentUser, EmailAuthProvider.credential(user.email, values.password));
      await wipeData(uid);
      await fs.deleteDoc(settingsDoc(uid));
      await deleteUser(auth.currentUser);
    }} />);

  return (<>
    <Head title="Settings" />
    <section className="sect"><h3>Profile and appearance</h3>
      <label className="f">Profile name<input maxLength={40} value={draft.name} onChange={e => update("name", e.target.value)} /></label>
      <label className="f">Theme<select value={draft.theme} onChange={e => update("theme", e.target.value)}>
        <option value="system">System</option><option value="light">Light</option><option value="dark">Dark</option></select></label></section>
    <section className="sect"><h3>Budgeting</h3>
      <label className="f">Budget month starts on day
        <select value={draft.startDay} onChange={e => update("startDay", +e.target.value)}>
          {Array.from({ length: 28 }, (_, i) => <option key={i} value={i + 1}>{i + 1}</option>)}</select></label>
      <label className="f">Low balance alert
        <select value={draft.lowPct} onChange={e => update("lowPct", +e.target.value)}>
          <option value={0}>Off</option>{[10, 20, 30, 50].map(n => <option key={n} value={n}>Below {n}%</option>)}</select></label></section>
    <section className="sect"><h3>Currency</h3>
      <label className="f">Display currency (amounts are not converted)
        <select value={draft.currency} onChange={e => update("currency", e.target.value)}>
          {Object.entries(CURRENCIES).map(([code, label]) => <option key={code} value={code}>{code}: {label}</option>)}
        </select></label></section>
    <section className="sect"><h3>Dashboard preferences</h3>
      <label className="pref">Show spending chart<input type="checkbox" checked={draft.showChart} onChange={e => update("showChart", e.target.checked)} /></label>
      <label className="pref">Show recent expenses<input type="checkbox" checked={draft.showRecent} onChange={e => update("showRecent", e.target.checked)} /></label>
      <label className="pref">Roll leftovers into next month<input type="checkbox" checked={draft.rollover} onChange={e => update("rollover", e.target.checked)} /></label></section>
    <section className="sect"><h3>Side panel order</h3>
      {draft.nav.map((k, i) => <div className="pref" key={k}><span>{NAV[k]}</span>
        <span className="row"><button className="btn sm" disabled={i === 0} onClick={() => move(i, -1)}>Up</button><button className="btn sm" disabled={i === draft.nav.length - 1} onClick={() => move(i, 1)}>Down</button></span></div>)}
      <button className="btn sm" style={{ marginTop: 10 }} onClick={() => update("nav", DEFAULT_NAV)}>Reset order</button></section>
    <section className="sect"><h3>Account</h3>
      <p className="mute">{user.email}</p>
      <label className="f">New password (leave blank to keep)
        <input type="password" autoComplete="new-password" minLength={6} value={password} onChange={e => setPassword(e.target.value)} /></label>
      {user.emailVerified ? <p className="mute">Email verified</p> : <button className="btn sm" onClick={verifyEmail}>Verify email</button>}</section>
    <section className="sect"><h3>Your data</h3>
      <div className="row"><button className="btn sm" onClick={downloadBackup}>Download backup</button>
        <button className="btn sm bad" onClick={resetData}>Reset data</button>
        <button className="btn sm bad" onClick={deleteAccount}>Delete account</button></div>
      <Restore /></section>
    <div className="savebar"><button className="btn pri" onClick={save}>Save changes</button></div>
  </>);
}

export default function App() {
  // undefined while Firebase is still checking, null when signed out
  const [user, setUser] = useState(undefined);
  useEffect(() => onAuthStateChanged(auth, setUser), []);
  if (user === undefined) return <div className="center mute">Loading…</div>;
  return user ? <Shell user={user} /> : <Login />;
}