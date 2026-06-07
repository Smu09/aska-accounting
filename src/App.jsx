import { useState, useCallback, useRef } from "react";
import * as XLSX from "xlsx";

// ─── CONSTANTS ─────────────────────────────────────────────────────────────────
// Dynamic FY — auto-generates based on current date
// After 31 March, new FY starts. FY list from 2018-19 to current+1
function generateFYList() {
  const now = new Date();
  const year = now.getFullYear();
  const month = now.getMonth() + 1; // 1-12
  // Current FY: if month >= 4 (April), FY is year-(year+1), else (year-1)-year
  const fyStartYear = month >= 4 ? year : year - 1;
  const list = [];
  for (let y = 2018; y <= fyStartYear + 1; y++) {
    const short = String(y + 1).slice(-2);
    list.push(`${y}-${short}`);
  }
  return list;
}
const FY_LIST = generateFYList();
const CURRENT_FY = (() => {
  const now = new Date();
  const year = now.getFullYear();
  const month = now.getMonth() + 1;
  const fyStart = month >= 4 ? year : year - 1;
  return `${fyStart}-${String(fyStart + 1).slice(-2)}`;
})();
const GST_SLABS = ["0%","5%","12%","18%","28%","Exempt"];
const ENTITY_TYPES = ["Proprietorship","Partnership","LLP","Private Limited","Public Limited","Trust","Other"];

const DEFAULT_REVENUE_HEADS = [
  { id:"rh1", name:"Rent from IOCL", amount:"", rcm:false },
  { id:"rh2", name:"Tanker Hire Charges", amount:"", rcm:true },
];
const DEFAULT_EXPENSES = [
  "Salary & Wages","Rent","Electricity Charges","Telephone & Internet",
  "Printing & Stationery","Repair & Maintenance","Travelling & Conveyance",
  "Advertisement","Insurance","Audit Fees","Legal & Professional Charges",
  "Bank Charges","Miscellaneous Expenses"
];
const DEFAULT_OTHER_INCOME = ["Interest Income","Discount Received","Commission Income","Other Income"];
const DEFAULT_DEP_ASSETS = [
  { name:"Furniture & Fittings", rate:0.10 },
  { name:"Plant & Machinery", rate:0.15 },
  { name:"Computers", rate:0.40 },
  { name:"Motor Vehicle", rate:0.15 },
  { name:"Office Equipment", rate:0.15 },
];

// ─── STORAGE ───────────────────────────────────────────────────────────────────
const STORAGE_KEY = "aska_v3";
function loadDB() {
  try { const r = localStorage.getItem(STORAGE_KEY); return r ? JSON.parse(r) : { clients:[] }; }
  catch { return { clients:[] }; }
}
function saveDB(db) { localStorage.setItem(STORAGE_KEY, JSON.stringify(db)); }
const uid = () => `${Date.now()}-${Math.random().toString(36).slice(2,7)}`;

// ─── FORMULA EVALUATOR ─────────────────────────────────────────────────────────
// Supports: =100+50, =1000*18%, =5000-200, =10000/4, =100+200+300
function evalFormula(raw) {
  if (raw === "" || raw === null || raw === undefined) return 0;
  const s = String(raw).trim();
  if (!s.startsWith("=")) { const n = parseFloat(s); return isFinite(n) ? n : 0; }
  // Safe math parser — no eval/Function needed
  try {
    let expr = s.slice(1).trim();
    // Replace X% with *(X/100) or standalone X% -> X/100
    expr = expr.replace(/(\d+(?:\.\d+)?)%/g, "($1/100)");
    return safeMath(expr);
  } catch { return 0; }
}

function safeMath(expr) {
  // Tokenize and evaluate: handles +,-,*,/,() and numbers
  expr = expr.replace(/\s+/g, "");
  let pos = 0;
  function peek() { return expr[pos]; }
  function consume() { return expr[pos++]; }
  function parseExpr() {
    let left = parseTerm();
    while (pos < expr.length && (peek() === "+" || peek() === "-")) {
      const op = consume();
      const right = parseTerm();
      left = op === "+" ? left + right : left - right;
    }
    return left;
  }
  function parseTerm() {
    let left = parseFactor();
    while (pos < expr.length && (peek() === "*" || peek() === "/")) {
      const op = consume();
      const right = parseFactor();
      left = op === "*" ? left * right : (right !== 0 ? left / right : 0);
    }
    return left;
  }
  function parseFactor() {
    if (peek() === "(") {
      consume(); // (
      const val = parseExpr();
      if (peek() === ")") consume(); // )
      return val;
    }
    if (peek() === "-") { consume(); return -parseFactor(); }
    let numStr = "";
    while (pos < expr.length && /[\d.]/.test(peek())) numStr += consume();
    return numStr ? parseFloat(numStr) : 0;
  }
  const result = parseExpr();
  return isFinite(result) ? parseFloat(result.toFixed(2)) : 0;
}

// ─── FORMULA INPUT COMPONENT ───────────────────────────────────────────────────
// Shows raw text while editing, shows formatted number when not focused
// Accepts formulas like =100+50*18%
function FInput({ value, onChange, placeholder = "0.00", style = {} }) {
  const [focused, setFocused] = useState(false);
  const [localVal, setLocalVal] = useState(String(value ?? ""));
  const inputRef = useRef();

  // When parent value changes externally, sync if not focused
  const displayVal = focused
    ? localVal
    : (value === "" || value === null || value === undefined || value === 0)
      ? ""
      : (() => {
          const n = evalFormula(String(value));
          return n === 0 ? "" : n.toLocaleString("en-IN", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
        })();

  const handleFocus = () => {
    setFocused(true);
    setLocalVal(String(value ?? ""));
  };

  const handleChange = (e) => {
    setLocalVal(e.target.value);
  };

  const handleBlur = () => {
    setFocused(false);
    const evaluated = evalFormula(localVal);
    // Store the raw string if it's a formula, else store the evaluated number
    const toStore = localVal.startsWith("=") ? localVal : evaluated;
    onChange(toStore);
    setLocalVal(String(toStore));
  };

  const handleKeyDown = (e) => {
    if (e.key === "Enter") inputRef.current?.blur();
  };

  return (
    <div className="finput-wrap" style={style}>
      <input
        ref={inputRef}
        className={`finput ${localVal.toString().startsWith("=") && focused ? "formula-mode" : ""}`}
        value={displayVal}
        onFocus={handleFocus}
        onChange={handleChange}
        onBlur={handleBlur}
        onKeyDown={handleKeyDown}
        placeholder={placeholder}
      />
      {focused && localVal.toString().startsWith("=") && (
        <div className="formula-preview">
          = {evalFormula(localVal).toLocaleString("en-IN", { minimumFractionDigits: 2 })}
        </div>
      )}
    </div>
  );
}

// ─── BLANK YEAR DATA ───────────────────────────────────────────────────────────
function blankYearData(fy) {
  return {
    fy,
    pl: {
      revenueHeads: DEFAULT_REVENUE_HEADS.map(h => ({ ...h, id: uid() })),
      otherIncome: DEFAULT_OTHER_INCOME.map(n => ({ id: uid(), name: n, amount: "" })),
      openingStock: "",
      purchaseBifurcation: [],
      freight: "",
      closingStock: "",               // manually editable (or auto from bifurcation)
      closingStockBifurcation: [],    // optional breakdown
      closingStockMode: "manual",     // "manual" | "auto"
      expenses: DEFAULT_EXPENSES.map(n => ({ id: uid(), name: n, amount: "" })),
      taxExpenses: { currentTax: "", deferredTax: "", excessShortTax: "" },
    },
    taxComp: {
      disallowedExpenses: [],
      otherAdditions: [],
      otherDeductions: [],
      advanceTaxPaid: "",
      tdsTcsPaid: "",
      selfAssessmentTax: "",
    },
    dep: {
      assets: DEFAULT_DEP_ASSETS.map(a => ({
        ...a, id: uid(),
        openingWDV: "", addAbove180: "", addBelow180: "", sale: "",
      })),
    },
    bs: {
      capital: {
        openingCapital: "",
        additions: [
          { id: uid(), name: "Net Profit", amount: "", auto: true },
          { id: uid(), name: "Interest from Savings A/c", amount: "" },
          { id: uid(), name: "FD Interest", amount: "" },
          { id: uid(), name: "LIC Receipt", amount: "" },
          { id: uid(), name: "PPF Interest", amount: "" },
          { id: uid(), name: "LTCG", amount: "" },
          { id: uid(), name: "STCG", amount: "" },
          { id: uid(), name: "Dividend", amount: "" },
        ],
        deductions: [
          { id: uid(), name: "Drawings", amount: "" },
          { id: uid(), name: "Health Insurance", amount: "" },
          { id: uid(), name: "Self Assessment Tax", amount: "" },
          { id: uid(), name: "LIC Premium", amount: "" },
        ],
      },
      // Loans split into Secured & Unsecured
      securedLoans: [],
      unsecuredLoans: [],
      // Sundry Creditors with party-wise bifurcation
      sundryCreditors: { total: "", parties: [], mode: "direct" },
      // Other Payables
      otherPayables: [],
      // Sundry Debtors with party-wise bifurcation
      sundryDebtors: { total: "", parties: [], mode: "direct" },
      // Tax Recoverable
      tds: "", tcs: "", gstInput: "", advanceTax: "",
      // Banks
      banks: [],
      cash: "",
      // Other Non-Current Assets — now a list
      otherNonCurrentAssets: [],
      investments: "",
      otherAssets: [],
      udin: "", date: "", propName: "",
    },
  };
}

// ─── CALC HELPERS ──────────────────────────────────────────────────────────────
const v = (x) => evalFormula(x); // shorthand

function calcDep(assets) {
  let totalDep = 0;
  const updated = assets.map(a => {
    const openingWDV = v(a.openingWDV);
    const addAbove180 = v(a.addAbove180);
    const addBelow180 = v(a.addBelow180);
    const sale = v(a.sale);
    const totalBlock = openingWDV + addAbove180 + addBelow180 - sale;
    const depAbove = (openingWDV + addAbove180) * (a.rate || 0);
    const depBelow = addBelow180 * (a.rate || 0) * 0.5;
    const totalDepA = depAbove + depBelow;
    const closingWDV = Math.max(0, totalBlock - totalDepA);
    totalDep += totalDepA;
    return { ...a, _totalBlock: totalBlock, _depAbove: depAbove, _depBelow: depBelow, _totalDep: totalDepA, _closingWDV: closingWDV };
  });
  return { assets: updated, totalDep };
}

function calcPL(pl, itDep) {
  const totalRevenue = (pl.revenueHeads || []).reduce((s, r) => s + v(r.amount), 0);
  const otherInc = (pl.otherIncome || []).reduce((s, r) => s + v(r.amount), 0);
  const totalIncome = totalRevenue + otherInc;
  const totalPurchase = (pl.purchaseBifurcation || []).reduce((s, r) => s + v(r.amount), 0);
  // Closing stock: if auto mode, sum bifurcation; else use manual entry
  const closingStock = pl.closingStockMode === "auto"
    ? (pl.closingStockBifurcation || []).reduce((s, r) => s + v(r.amount), 0)
    : v(pl.closingStock);
  const cogs = v(pl.openingStock) + totalPurchase + v(pl.freight) - closingStock;
  const totalOtherExp = (pl.expenses || []).reduce((s, r) => s + v(r.amount), 0);
  const totalExp = cogs + totalOtherExp + itDep;
  const pbt = totalIncome - totalExp;
  const taxTotal = v(pl.taxExpenses?.currentTax) + v(pl.taxExpenses?.deferredTax) + v(pl.taxExpenses?.excessShortTax);
  const netProfit = pbt - taxTotal;
  const rcmTotal = (pl.revenueHeads || []).filter(r => r.rcm).reduce((s, r) => s + v(r.amount), 0);
  return { totalRevenue, otherInc, totalIncome, cogs, totalOtherExp, totalExp, pbt, taxTotal, netProfit, rcmTotal, closingStock };
}

function calcCapital(bs, netProfit) {
  const additions = (bs.capital.additions || []).map(a =>
    (a.auto && a.name === "Net Profit") ? { ...a, amount: netProfit } : a
  );
  const totalAdd = additions.reduce((s, a) => s + v(a.amount), 0);
  const totalDed = (bs.capital.deductions || []).reduce((s, a) => s + v(a.amount), 0);
  const closingCapital = v(bs.capital.openingCapital) + totalAdd - totalDed;
  return { additions, totalAdd, totalDed, closingCapital };
}

function calcLoan(l) {
  const ob = v(l.openingBalance);
  const interest = ob * (v(l.interestRate) / 100);
  const closing = ob + interest - v(l.repayment);
  return { ...l, _interest: interest, _closing: closing };
}

function carryForward(prevData, newFY) {
  const nd = blankYearData(newFY);
  if (!prevData) return nd;
  const { assets: ca } = calcDep(prevData.dep.assets);
  nd.dep.assets = ca.map(a => ({ ...a, id: uid(), openingWDV: a._closingWDV || 0, addAbove180: "", addBelow180: "", sale: "" }));
  const { totalDep: pd } = calcDep(prevData.dep.assets);
  const prevPL = calcPL(prevData.pl, pd);
  const prevCap = calcCapital(prevData.bs, prevPL.netProfit);
  nd.bs.capital.openingCapital = prevCap.closingCapital;
  // Carry loans
  const prevSec = (prevData.bs.securedLoans || []).map(l => calcLoan(l));
  const prevUnsec = (prevData.bs.unsecuredLoans || []).map(l => calcLoan(l));
  nd.bs.securedLoans = prevSec.map(l => ({ ...l, id: uid(), openingBalance: l._closing, repayment: "", interestRate: l.interestRate }));
  nd.bs.unsecuredLoans = prevUnsec.map(l => ({ ...l, id: uid(), openingBalance: l._closing, repayment: "", interestRate: l.interestRate }));
  // Carry banks (balance resets, name preserved)
  nd.bs.banks = (prevData.bs.banks || []).map(b => ({ ...b, id: uid(), balance: "" }));
  // Carry revenue head structure (amounts reset)
  nd.pl.revenueHeads = (prevData.pl.revenueHeads || []).map(h => ({ ...h, id: uid(), amount: "" }));
  // Opening stock = prev closing stock
  nd.pl.openingStock = prevPL.closingStock;
  return nd;
}

const fmt = n => {
  const num = typeof n === "number" ? n : evalFormula(n);
  return num.toLocaleString("en-IN", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
};
const fmtN = n => {
  const num = typeof n === "number" ? n : evalFormula(n);
  return num === 0 ? "-" : num.toLocaleString("en-IN", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
};

// ─── PARTY BIFURCATION COMPONENT ───────────────────────────────────────────────
function PartyBifurcation({ data, onChange, label }) {
  // data = { total: "", parties: [], mode: "direct"|"party" }
  const autoTotal = (data.parties || []).reduce((s, p) => s + v(p.amount), 0);

  const toggleMode = () => onChange({ ...data, mode: data.mode === "direct" ? "party" : "direct" });
  const addParty = () => onChange({ ...data, parties: [...(data.parties || []), { id: uid(), name: "", amount: "" }] });
  const removeParty = id => onChange({ ...data, parties: data.parties.filter(p => p.id !== id) });
  const updParty = (id, k, val) => onChange({ ...data, parties: data.parties.map(p => p.id === id ? { ...p, [k]: val } : p) });

  const displayTotal = data.mode === "party" ? autoTotal : v(data.total);

  return (
    <div className="party-bif-box">
      <div className="party-bif-header">
        <span className="party-bif-label">{label}</span>
        <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
          <span className="party-bif-total">₹{fmt(displayTotal)}</span>
          <button className={`mode-toggle ${data.mode === "party" ? "active" : ""}`} onClick={toggleMode}>
            {data.mode === "party" ? "Party-wise ✓" : "+ Add Party-wise"}
          </button>
        </div>
      </div>
      {data.mode === "direct" ? (
        <div className="bs-row">
          <label>Total Amount</label>
          <FInput value={data.total} onChange={val => onChange({ ...data, total: val })} />
        </div>
      ) : (
        <>
          {(data.parties || []).length === 0 && <div className="bifur-empty">No parties added yet.</div>}
          {(data.parties || []).map(p => (
            <div key={p.id} className="expense-row">
              <input className="exp-name-input" value={p.name} onChange={e => updParty(p.id, "name", e.target.value)} placeholder="Party name..." />
              <FInput value={p.amount} onChange={val => updParty(p.id, "amount", val)} />
              <button className="btn-remove-sm" onClick={() => removeParty(p.id)}>✕</button>
            </div>
          ))}
          <button className="btn-add-sm" onClick={addParty}>+ Add Party</button>
        </>
      )}
    </div>
  );
}

// ─── LOAN SECTION ──────────────────────────────────────────────────────────────
function LoanSection({ securedLoans, unsecuredLoans, onChange }) {
  const updSec = (id, k, val) => onChange({ securedLoans: securedLoans.map(l => l.id === id ? { ...l, [k]: val } : l), unsecuredLoans });
  const updUnsec = (id, k, val) => onChange({ securedLoans, unsecuredLoans: unsecuredLoans.map(l => l.id === id ? { ...l, [k]: val } : l) });
  const addSec = () => onChange({ securedLoans: [...securedLoans, { id: uid(), name: "", openingBalance: "", interestRate: "", repayment: "" }], unsecuredLoans });
  const addUnsec = () => onChange({ securedLoans, unsecuredLoans: [...unsecuredLoans, { id: uid(), name: "", openingBalance: "", interestRate: "", repayment: "" }] });
  const remSec = id => onChange({ securedLoans: securedLoans.filter(l => l.id !== id), unsecuredLoans });
  const remUnsec = id => onChange({ securedLoans, unsecuredLoans: unsecuredLoans.filter(l => l.id !== id) });

  const secCalc = securedLoans.map(l => calcLoan(l));
  const unsecCalc = unsecuredLoans.map(l => calcLoan(l));
  const totalSec = secCalc.reduce((s, l) => s + l._closing, 0);
  const totalUnsec = unsecCalc.reduce((s, l) => s + l._closing, 0);

  const LoanCard = ({ loan, calc, onUpd, onRem }) => (
    <div className="loan-box">
      <div className="loan-row">
        <input className="exp-name-input" value={loan.name} onChange={e => onUpd(loan.id, "name", e.target.value)} placeholder="Bank / Lender name..." />
        <button className="btn-remove-sm" onClick={() => onRem(loan.id)}>✕</button>
      </div>
      <div className="loan-grid">
        <div><label>Opening Balance</label><FInput value={loan.openingBalance} onChange={val => onUpd(loan.id, "openingBalance", val)} /></div>
        <div><label>Interest Rate %</label><FInput value={loan.interestRate} onChange={val => onUpd(loan.id, "interestRate", val)} placeholder="e.g. 12.5" /></div>
        <div><label>Repayment</label><FInput value={loan.repayment} onChange={val => onUpd(loan.id, "repayment", val)} /></div>
        <div><label>Interest (auto)</label><span className="auto-val amber">₹{fmt(calc._interest)}</span></div>
        <div><label>Closing (auto)</label><span className="auto-val green">₹{fmt(calc._closing)}</span></div>
      </div>
    </div>
  );

  return (
    <div className="section">
      <div className="section-header">
        <span>Loans & Borrowings</span>
        <span className="sec-badge">Total: ₹{fmt(totalSec + totalUnsec)}</span>
      </div>
      {/* Secured */}
      <div className="loan-type-header secured">
        <span>🔒 Secured Loans</span>
        <span className="loan-type-total">₹{fmt(totalSec)}</span>
      </div>
      {secCalc.map((calc, i) => (
        <LoanCard key={calc.id} loan={securedLoans[i]} calc={calc} onUpd={updSec} onRem={remSec} />
      ))}
      <button className="btn-add-sm" style={{ marginBottom: 14 }} onClick={addSec}>+ Add Secured Loan</button>

      {/* Unsecured */}
      <div className="loan-type-header unsecured">
        <span>🤝 Unsecured Loans</span>
        <span className="loan-type-total">₹{fmt(totalUnsec)}</span>
      </div>
      {unsecCalc.map((calc, i) => (
        <LoanCard key={calc.id} loan={unsecuredLoans[i]} calc={calc} onUpd={updUnsec} onRem={remUnsec} />
      ))}
      <button className="btn-add-sm" onClick={addUnsec}>+ Add Unsecured Loan</button>
    </div>
  );
}

// ─── REVENUE HEADS ─────────────────────────────────────────────────────────────
function RevenueHeadsEditor({ heads, onChange }) {
  const total = heads.reduce((s, h) => s + v(h.amount), 0);
  const rcmTotal = heads.filter(h => h.rcm).reduce((s, h) => s + v(h.amount), 0);
  const add = () => onChange([...heads, { id: uid(), name: "", amount: "", rcm: false }]);
  const remove = id => onChange(heads.filter(h => h.id !== id));
  const upd = (id, k, val) => onChange(heads.map(h => h.id === id ? { ...h, [k]: val } : h));

  return (
    <div className="rev-box">
      <div className="rev-header">
        <span className="rev-title">Revenue / Income Heads</span>
        <div style={{ display: "flex", gap: 10, alignItems: "center" }}>
          {rcmTotal > 0 && <span className="rcm-total-badge">RCM: ₹{fmt(rcmTotal)}</span>}
          <span className="rev-total">Total: ₹{fmt(total)}</span>
        </div>
      </div>
      <div className="rev-col-headers">
        <span style={{ flex: 1 }}>Income Head Name</span>
        <span style={{ width: 90, textAlign: "center" }}>RCM</span>
        <span style={{ width: 130, textAlign: "right" }}>Amount (₹)</span>
        <span style={{ width: 30 }}></span>
      </div>
      {heads.length === 0 && <div className="bifur-empty">No revenue heads. Add below.</div>}
      {heads.map(h => (
        <div key={h.id} className="rev-row">
          <input className="rev-name-input" value={h.name} onChange={e => upd(h.id, "name", e.target.value)} placeholder="e.g. Rent from IOCL..." />
          <button className={`rcm-toggle ${h.rcm ? "active" : ""}`} onClick={() => upd(h.id, "rcm", !h.rcm)}>
            {h.rcm ? "RCM ✓" : "RCM —"}
          </button>
          <FInput value={h.amount} onChange={val => upd(h.id, "amount", val)} />
          <button className="btn-remove-sm" onClick={() => remove(h.id)}>✕</button>
        </div>
      ))}
      {rcmTotal > 0 && (
        <div className="rcm-info-bar">
          <span>⚠️ RCM liable income: ₹{fmt(rcmTotal)}</span>
          <span className="rcm-note">Shown in Taxable Income computation</span>
        </div>
      )}
      <button className="btn-add-sm" style={{ marginTop: 8 }} onClick={add}>+ Add Revenue Head</button>
    </div>
  );
}

// ─── BIFURCATION EDITOR ────────────────────────────────────────────────────────
function BifurcationEditor({ title, items, onChange, showGST = true }) {
  const total = items.reduce((s, r) => s + v(r.amount), 0);
  const addGST = () => onChange([...items, { id: uid(), label: "", type: "gst", rate: "18%", amount: "" }]);
  const addCustom = () => onChange([...items, { id: uid(), label: "", type: "custom", rate: "", amount: "" }]);
  const addDirect = () => onChange([...items, { id: uid(), label: title + " A/c", type: "direct", rate: "", amount: "" }]);
  const remove = id => onChange(items.filter(i => i.id !== id));
  const upd = (id, k, val) => onChange(items.map(i => i.id === id ? { ...i, [k]: val } : i));

  return (
    <div className="bifur-box">
      <div className="bifur-header">
        <span className="bifur-title">{title}</span>
        <span className="bifur-total">Total: ₹{fmt(total)}</span>
      </div>
      {items.length === 0 && <div className="bifur-empty">No entries. Choose type below.</div>}
      {items.map(item => (
        <div key={item.id} className="bifur-row">
          <input className="bifur-label-input" value={item.label} onChange={e => upd(item.id, "label", e.target.value)} placeholder="Label..." />
          {showGST && item.type === "gst" && (
            <select className="bifur-select" value={item.rate} onChange={e => upd(item.id, "rate", e.target.value)}>
              {GST_SLABS.map(s => <option key={s} value={s}>{s}</option>)}
            </select>
          )}
          {item.type === "custom" && <span className="bifur-type-badge">Custom</span>}
          {item.type === "direct" && <span className="bifur-type-badge direct">Direct</span>}
          <FInput value={item.amount} onChange={val => upd(item.id, "amount", val)} />
          <button className="btn-remove-sm" onClick={() => remove(item.id)}>✕</button>
        </div>
      ))}
      <div className="bifur-actions">
        {showGST && <button className="btn-add-sm gst" onClick={addGST}>+ GST Slab</button>}
        <button className="btn-add-sm custom" onClick={addCustom}>+ Custom</button>
        <button className="btn-add-sm direct" onClick={addDirect}>+ Direct</button>
      </div>
    </div>
  );
}

// ─── CLOSING STOCK SECTION ─────────────────────────────────────────────────────
function ClosingStockSection({ pl, onChange }) {
  const bifTotal = (pl.closingStockBifurcation || []).reduce((s, r) => s + v(r.amount), 0);
  const mode = pl.closingStockMode || "manual";

  return (
    <div className="closing-stock-box">
      <div className="closing-stock-header">
        <span className="bifur-title">Closing Stock</span>
        <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
          <span className="bifur-total">₹{fmt(mode === "auto" ? bifTotal : v(pl.closingStock))}</span>
          <button
            className={`mode-toggle ${mode === "auto" ? "active" : ""}`}
            onClick={() => onChange({ ...pl, closingStockMode: mode === "auto" ? "manual" : "auto" })}
          >
            {mode === "auto" ? "Auto (from bifur.) ✓" : "Switch to Auto"}
          </button>
        </div>
      </div>

      {mode === "manual" ? (
        <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 8 }}>
          <label style={{ fontSize: 12, color: "#8b949e" }}>Closing Stock Amount</label>
          <FInput value={pl.closingStock} onChange={val => onChange({ ...pl, closingStock: val })} />
          <span style={{ fontSize: 11, color: "#4f7cff" }}>Enter manually or use bifurcation below</span>
        </div>
      ) : (
        <div style={{ fontSize: 12, color: "#2ecc71", marginBottom: 8 }}>
          Auto-calculated from bifurcation below: ₹{fmt(bifTotal)}
        </div>
      )}

      <BifurcationEditor
        title="Closing Stock Bifurcation (optional)"
        items={pl.closingStockBifurcation || []}
        onChange={val => onChange({ ...pl, closingStockBifurcation: val })}
        showGST={true}
      />
    </div>
  );
}

// ─── TAXABLE INCOME ────────────────────────────────────────────────────────────
function TaxableIncomeSection({ taxComp, plCalc, itDep, entityType, onChange }) {
  const netProfitBooks = plCalc.netProfit;
  const disallowed = (taxComp.disallowedExpenses || []).reduce((s, r) => s + v(r.amount), 0);
  const otherAdd = (taxComp.otherAdditions || []).reduce((s, r) => s + v(r.amount), 0);
  const otherDed = (taxComp.otherDeductions || []).reduce((s, r) => s + v(r.amount), 0);
  const businessIncome = netProfitBooks + itDep + disallowed + otherAdd - itDep - otherDed;
  // Correct: add book dep back = itDep (same source here), less IT dep = itDep, so they cancel → just adjustments
  const adjustedIncome = netProfitBooks + disallowed + otherAdd - otherDed;
  const isCompany = ["Private Limited", "Public Limited", "LLP"].includes(entityType);
  const taxRate = isCompany ? 0.22 : 0.30;
  const taxRateLabel = isCompany ? "22% (Sec 115BAA)" : entityType === "Partnership" ? "30% (Firm)" : "Slab Rate (Ind.)";
  const taxPayable = adjustedIncome > 0 ? adjustedIncome * taxRate : 0;
  const tdsAdv = v(taxComp.advanceTaxPaid) + v(taxComp.tdsTcsPaid) + v(taxComp.selfAssessmentTax);
  const netTax = taxPayable - tdsAdv;

  const upd = (k, val) => onChange({ ...taxComp, [k]: val });
  const addItem = key => upd(key, [...(taxComp[key] || []), { id: uid(), name: "", amount: "" }]);
  const removeItem = (key, id) => upd(key, (taxComp[key] || []).filter(i => i.id !== id));
  const updItem = (key, id, k, val) => upd(key, (taxComp[key] || []).map(i => i.id === id ? { ...i, [k]: val } : i));

  return (
    <div className="taxcomp-wrap">
      <div className="taxcomp-header">
        <span className="taxcomp-title">📋 Computation of Taxable Income</span>
        <span className="taxcomp-year">As per Income Tax Act, 1961</span>
      </div>
      <div className="taxcomp-table">
        <div className="tc-row base"><span className="tc-label">Net Profit as per Books</span><span className="tc-amt green">₹{fmt(netProfitBooks)}</span></div>

        <div className="tc-section-head add">ADD: Additions</div>
        <div className="tc-row sub"><span className="tc-label">Add: Depreciation as per Books (add back)</span><span className="tc-amt amber">₹{fmt(itDep)}</span></div>
        {(taxComp.disallowedExpenses || []).map(d => (
          <div key={d.id} className="tc-row sub editable">
            <input className="tc-name-input" value={d.name} onChange={e => updItem("disallowedExpenses", d.id, "name", e.target.value)} placeholder="Disallowed expense (Sec 40A, 40(a)(ia)...)..." />
            <div style={{ display: "flex", gap: 6 }}><FInput value={d.amount} onChange={val => updItem("disallowedExpenses", d.id, "amount", val)} /><button className="btn-remove-sm" onClick={() => removeItem("disallowedExpenses", d.id)}>✕</button></div>
          </div>
        ))}
        <button className="tc-add-btn" onClick={() => addItem("disallowedExpenses")}>+ Add Disallowed Expense</button>
        {plCalc.rcmTotal > 0 && (
          <div className="tc-row sub rcm-line">
            <span className="tc-label"><span className="rcm-badge-inline">RCM</span> Income under Reverse Charge</span>
            <span className="tc-amt amber">₹{fmt(plCalc.rcmTotal)}</span>
          </div>
        )}
        {(taxComp.otherAdditions || []).map(d => (
          <div key={d.id} className="tc-row sub editable">
            <input className="tc-name-input" value={d.name} onChange={e => updItem("otherAdditions", d.id, "name", e.target.value)} placeholder="Other addition..." />
            <div style={{ display: "flex", gap: 6 }}><FInput value={d.amount} onChange={val => updItem("otherAdditions", d.id, "amount", val)} /><button className="btn-remove-sm" onClick={() => removeItem("otherAdditions", d.id)}>✕</button></div>
          </div>
        ))}
        <button className="tc-add-btn" onClick={() => addItem("otherAdditions")}>+ Add Other Addition</button>
        <div className="tc-divider" />

        <div className="tc-section-head ded">LESS: Deductions</div>
        <div className="tc-row sub"><span className="tc-label">Less: Depreciation as per IT Act (WDV) — auto</span><span className="tc-amt red">₹{fmt(itDep)}</span></div>
        {(taxComp.otherDeductions || []).map(d => (
          <div key={d.id} className="tc-row sub editable">
            <input className="tc-name-input" value={d.name} onChange={e => updItem("otherDeductions", d.id, "name", e.target.value)} placeholder="Deduction (Sec 80C, 80D, 10(26)...)..." />
            <div style={{ display: "flex", gap: 6 }}><FInput value={d.amount} onChange={val => updItem("otherDeductions", d.id, "amount", val)} /><button className="btn-remove-sm" onClick={() => removeItem("otherDeductions", d.id)}>✕</button></div>
          </div>
        ))}
        <button className="tc-add-btn" onClick={() => addItem("otherDeductions")}>+ Add Deduction</button>
        <div className="tc-divider" />

        <div className="tc-row total-row"><span className="tc-label bold">Taxable Business Income</span><span className={`tc-amt bold ${adjustedIncome >= 0 ? "green" : "red"}`}>₹{fmt(adjustedIncome)}</span></div>
        <div className="tc-divider" />

        <div className="tc-section-head tax">TAX CALCULATION</div>
        <div className="tc-row sub"><span className="tc-label">Tax on Business Income ({taxRateLabel})</span><span className="tc-amt amber">₹{fmt(taxPayable)}</span></div>
        <div className="tc-divider" />

        <div className="tc-section-head ded">LESS: Tax Already Paid</div>
        <div className="tc-row sub editable"><span className="tc-label">Advance Tax Paid</span><FInput value={taxComp.advanceTaxPaid} onChange={val => upd("advanceTaxPaid", val)} /></div>
        <div className="tc-row sub editable"><span className="tc-label">TDS / TCS (26AS)</span><FInput value={taxComp.tdsTcsPaid} onChange={val => upd("tdsTcsPaid", val)} /></div>
        <div className="tc-row sub editable"><span className="tc-label">Self Assessment Tax Paid</span><FInput value={taxComp.selfAssessmentTax} onChange={val => upd("selfAssessmentTax", val)} /></div>
        <div className="tc-divider" />

        <div className={`tc-row final-row ${netTax >= 0 ? "payable" : "refund"}`}>
          <span className="tc-label bold">{netTax >= 0 ? "Tax Payable" : "Tax Refundable"}</span>
          <span className={`tc-amt bold ${netTax >= 0 ? "red" : "green"}`}>₹{fmt(Math.abs(netTax))}<span className="tc-flag">{netTax >= 0 ? "PAYABLE" : "REFUND"}</span></span>
        </div>
      </div>
    </div>
  );
}

// ─── PL EDITOR ─────────────────────────────────────────────────────────────────
function PLEditor({ pl, dep, taxComp, entityType, onPLChange, onTaxChange }) {
  const { totalDep: itDep } = calcDep(dep.assets);
  const plCalc = calcPL(pl, itDep);
  const upd = (k, val) => onPLChange({ ...pl, [k]: val });

  return (
    <div className="pl-editor">
      {/* INCOME */}
      <div className="section">
        <div className="section-header" style={{ color: "#2ecc71" }}>
          <span>Income / Revenue Side</span>
          <span className="sec-badge">Total Income: ₹{fmt(plCalc.totalIncome)}</span>
        </div>
        <RevenueHeadsEditor heads={pl.revenueHeads || []} onChange={v => upd("revenueHeads", v)} />
        <div className="sub-section">
          <div className="sub-header">Other Income</div>
          {pl.otherIncome.map(inc => (
            <div key={inc.id} className="expense-row">
              <input className="exp-name-input" value={inc.name} onChange={e => upd("otherIncome", pl.otherIncome.map(i => i.id === inc.id ? { ...i, name: e.target.value } : i))} />
              <FInput value={inc.amount} onChange={val => upd("otherIncome", pl.otherIncome.map(i => i.id === inc.id ? { ...i, amount: val } : i))} />
              <button className="btn-remove-sm" onClick={() => upd("otherIncome", pl.otherIncome.filter(i => i.id !== inc.id))}>✕</button>
            </div>
          ))}
          <button className="btn-add-sm" onClick={() => upd("otherIncome", [...pl.otherIncome, { id: uid(), name: "", amount: "" }])}>+ Add Income Head</button>
        </div>
      </div>

      {/* COGS */}
      <div className="section">
        <div className="section-header" style={{ color: "#e67e22" }}>
          <span>Cost of Goods Sold / Trading Account</span>
          <span className="sec-badge">COGS: ₹{fmt(plCalc.cogs)}</span>
        </div>
        <div className="cogs-grid">
          <div className="cogs-item">
            <label>Opening Stock</label>
            <FInput value={pl.openingStock} onChange={val => upd("openingStock", val)} />
            <span className="cogs-note">Auto from prev year</span>
          </div>
          <div className="cogs-item">
            <label>Freight / Cartage Inward</label>
            <FInput value={pl.freight} onChange={val => upd("freight", val)} />
          </div>
        </div>
        <BifurcationEditor title="Purchases" items={pl.purchaseBifurcation} onChange={val => upd("purchaseBifurcation", val)} showGST={true} />
        <ClosingStockSection pl={pl} onChange={newPL => onPLChange(newPL)} />
      </div>

      {/* EXPENSES */}
      <div className="section">
        <div className="section-header" style={{ color: "#e74c3c" }}>
          <span>Other Expenses</span>
          <span className="sec-badge">Total: ₹{fmt(plCalc.totalOtherExp + itDep)}</span>
        </div>
        {pl.expenses.map(exp => (
          <div key={exp.id} className="expense-row">
            <input className="exp-name-input" value={exp.name} onChange={e => upd("expenses", pl.expenses.map(ex => ex.id === exp.id ? { ...ex, name: e.target.value } : ex))} />
            <FInput value={exp.amount} onChange={val => upd("expenses", pl.expenses.map(ex => ex.id === exp.id ? { ...ex, amount: val } : ex))} />
            <button className="btn-remove-sm" onClick={() => upd("expenses", pl.expenses.filter(ex => ex.id !== exp.id))}>✕</button>
          </div>
        ))}
        <div className="expense-row">
          <span className="exp-name-input dep-label">Depreciation (IT Act — auto from chart)</span>
          <span className="dep-auto-val">₹{fmt(itDep)}</span>
        </div>
        <button className="btn-add-sm" onClick={() => upd("expenses", [...pl.expenses, { id: uid(), name: "", amount: "" }])}>+ Add Expense</button>
      </div>

      {/* TAX */}
      <div className="section">
        <div className="section-header">Tax Expenses (Books)</div>
        <div className="tax-grid">
          <div><label>Current Tax</label><FInput value={pl.taxExpenses?.currentTax} onChange={val => upd("taxExpenses", { ...pl.taxExpenses, currentTax: val })} /></div>
          <div><label>Deferred Tax</label><FInput value={pl.taxExpenses?.deferredTax} onChange={val => upd("taxExpenses", { ...pl.taxExpenses, deferredTax: val })} /></div>
          <div><label>Excess / Short Provision</label><FInput value={pl.taxExpenses?.excessShortTax} onChange={val => upd("taxExpenses", { ...pl.taxExpenses, excessShortTax: val })} /></div>
        </div>
      </div>

      {/* P&L SUMMARY */}
      <div className="pl-summary-box">
        <div className="pl-sum-title">P&L Summary</div>
        <div className="pl-sum-grid">
          <span>Revenue from Operations</span><span className="green">₹{fmt(plCalc.totalRevenue)}</span>
          <span>Other Income</span><span className="green">₹{fmt(plCalc.otherInc)}</span>
          <span className="bold">Total Income</span><span className="green bold">₹{fmt(plCalc.totalIncome)}</span>
          <span>COGS</span><span className="red">₹{fmt(plCalc.cogs)}</span>
          <span>Closing Stock</span><span className="green">₹{fmt(plCalc.closingStock)}</span>
          <span>Other Expenses</span><span className="red">₹{fmt(plCalc.totalOtherExp)}</span>
          <span>Depreciation (IT Act)</span><span className="red">₹{fmt(itDep)}</span>
          <span className="bold">Total Expenses</span><span className="red bold">₹{fmt(plCalc.totalExp)}</span>
          <span className="bold">Profit Before Tax</span><span className={`bold ${plCalc.pbt >= 0 ? "green" : "red"}`}>₹{fmt(plCalc.pbt)}</span>
          <span>Tax (Books)</span><span className="red">₹{fmt(plCalc.taxTotal)}</span>
          <span className="bold">Net Profit / (Loss)</span><span className={`bold ${plCalc.netProfit >= 0 ? "green" : "red"}`}>₹{fmt(plCalc.netProfit)}</span>
        </div>
      </div>

      {/* TAXABLE INCOME */}
      <TaxableIncomeSection taxComp={taxComp} plCalc={plCalc} itDep={itDep} entityType={entityType} onChange={onTaxChange} />
    </div>
  );
}

// ─── DEP CHART ─────────────────────────────────────────────────────────────────
function DepChart({ dep, onChange }) {
  const { assets, totalDep } = calcDep(dep.assets);
  const updA = (id, k, val) => onChange({ ...dep, assets: dep.assets.map(a => a.id === id ? { ...a, [k]: val } : a) });
  const addA = () => onChange({ ...dep, assets: [...dep.assets, { id: uid(), name: "", rate: 0.15, openingWDV: "", addAbove180: "", addBelow180: "", sale: "" }] });
  const removeA = id => onChange({ ...dep, assets: dep.assets.filter(a => a.id !== id) });

  return (
    <div className="section">
      <div className="section-header">
        <span>Depreciation Chart — IT Act (WDV Method)</span>
        <span className="dep-total-badge">Total Dep: ₹{fmt(totalDep)}</span>
      </div>
      <div className="dep-table-wrap">
        <table className="dep-table">
          <thead>
            <tr>
              <th style={{ textAlign: "left" }}>Asset Name</th><th>Rate%</th>
              <th>Opening WDV</th><th>Add &gt;180d</th><th>Add &lt;180d</th><th>Sale/Adj</th>
              <th>Total Block</th><th>Dep Full</th><th>Dep Half</th><th>Total Dep</th><th>Closing WDV</th><th></th>
            </tr>
          </thead>
          <tbody>
            {assets.map(a => (
              <tr key={a.id}>
                <td><input className="dep-name-input" value={a.name} onChange={e => updA(a.id, "name", e.target.value)} placeholder="Asset name" /></td>
                <td><input type="number" className="dep-rate-input" value={Math.round(a.rate * 100)} onChange={e => updA(a.id, "rate", (parseFloat(e.target.value) || 0) / 100)} />%</td>
                <td><FInput value={a.openingWDV} onChange={val => updA(a.id, "openingWDV", val)} /></td>
                <td><FInput value={a.addAbove180} onChange={val => updA(a.id, "addAbove180", val)} /></td>
                <td><FInput value={a.addBelow180} onChange={val => updA(a.id, "addBelow180", val)} /></td>
                <td><FInput value={a.sale} onChange={val => updA(a.id, "sale", val)} /></td>
                <td className="calc-cell">{fmtN(a._totalBlock)}</td>
                <td className="calc-cell">{fmtN(a._depAbove)}</td>
                <td className="calc-cell">{fmtN(a._depBelow)}</td>
                <td className="calc-cell dep-highlight">{fmtN(a._totalDep)}</td>
                <td className="calc-cell closing-wdv">{fmtN(a._closingWDV)}</td>
                <td><button className="btn-remove-sm" onClick={() => removeA(a.id)}>✕</button></td>
              </tr>
            ))}
          </tbody>
          <tfoot>
            <tr className="dep-total-row">
              <td colSpan={9} style={{ textAlign: "right", fontWeight: 700 }}>Total Depreciation</td>
              <td className="dep-highlight" style={{ fontWeight: 700 }}>{fmt(totalDep)}</td>
              <td></td><td></td>
            </tr>
          </tfoot>
        </table>
      </div>
      <button className="btn-add-asset" onClick={addA}>+ Add Asset</button>
    </div>
  );
}

// ─── BS EDITOR ─────────────────────────────────────────────────────────────────
function BSEditor({ bs, pl, dep, entityType, entity, onChange }) {
  const { assets: ca, totalDep } = calcDep(dep.assets);
  const netFixedAssets = ca.reduce((s, a) => s + (a._closingWDV || 0), 0);
  const plCalc = calcPL(pl, totalDep);
  const capCalc = calcCapital(bs, plCalc.netProfit);
  const secCalc = (bs.securedLoans || []).map(l => calcLoan(l));
  const unsecCalc = (bs.unsecuredLoans || []).map(l => calcLoan(l));
  const u = (k, val) => onChange({ ...bs, [k]: val });

  const totalSecClose = secCalc.reduce((s, l) => s + l._closing, 0);
  const totalUnsecClose = unsecCalc.reduce((s, l) => s + l._closing, 0);
  const creditorTotal = bs.sundryCreditors.mode === "party"
    ? (bs.sundryCreditors.parties || []).reduce((s, p) => s + v(p.amount), 0)
    : v(bs.sundryCreditors.total);
  const debtorTotal = bs.sundryDebtors.mode === "party"
    ? (bs.sundryDebtors.parties || []).reduce((s, p) => s + v(p.amount), 0)
    : v(bs.sundryDebtors.total);
  const totalOtherPay = (bs.otherPayables || []).reduce((s, p) => s + v(p.amount), 0);
  const totalBanks = (bs.banks || []).reduce((s, b) => s + v(b.balance), 0);
  const totalOtherNCA = (bs.otherNonCurrentAssets || []).reduce((s, a) => s + v(a.amount), 0);

  const totalLiab = capCalc.closingCapital + totalSecClose + totalUnsecClose + creditorTotal + totalOtherPay;
  const totalAssets = netFixedAssets + v(bs.investments) + totalOtherNCA +
    plCalc.closingStock + debtorTotal +
    v(bs.tds) + v(bs.tcs) + v(bs.gstInput) + v(bs.advanceTax) +
    totalBanks + v(bs.cash) +
    (bs.otherAssets || []).reduce((s, a) => s + v(a.amount), 0);
  const diff = totalLiab - totalAssets;

  // Capital helpers
  const updCapAdd = (id, k, val) => u("capital", { ...bs.capital, additions: bs.capital.additions.map(a => a.id === id ? { ...a, [k]: val } : a) });
  const updCapDed = (id, k, val) => u("capital", { ...bs.capital, deductions: bs.capital.deductions.map(d => d.id === id ? { ...d, [k]: val } : d) });

  return (
    <div className="bs-editor">
      <div className="bs-balance-bar" style={{ background: Math.abs(diff) < 1 ? "#1a3a2a" : "#3a1a1a", borderColor: Math.abs(diff) < 1 ? "#2ecc71" : "#e74c3c" }}>
        <span style={{ fontWeight: 700 }}>Balance Sheet Check</span>
        <span>Liabilities: ₹{fmt(totalLiab)}</span>
        <span>Assets: ₹{fmt(totalAssets)}</span>
        <span style={{ color: Math.abs(diff) < 1 ? "#2ecc71" : "#e74c3c", fontWeight: 700 }}>
          {Math.abs(diff) < 1 ? "✓ BALANCED" : `Difference: ₹${fmt(Math.abs(diff))}`}
        </span>
      </div>

      <div className="bs-two-col">
        {/* ── LIABILITIES ── */}
        <div className="bs-col">
          <div className="col-header liab">EQUITY & LIABILITIES</div>

          {/* Capital */}
          <div className="section">
            <div className="section-header">Owner's Capital Account</div>
            <div className="bs-row"><label>Opening Capital</label><FInput value={bs.capital.openingCapital} onChange={val => u("capital", { ...bs.capital, openingCapital: val })} /></div>
            <div className="sub-header green-text">Additions (+)</div>
            {bs.capital.additions.map(a => (
              <div key={a.id} className="expense-row">
                <input className="exp-name-input" value={a.name} onChange={e => updCapAdd(a.id, "name", e.target.value)} />
                {(a.auto && a.name === "Net Profit")
                  ? <span className="auto-val green">₹{fmt(plCalc.netProfit)} (auto)</span>
                  : <FInput value={a.amount} onChange={val => updCapAdd(a.id, "amount", val)} />}
                {!a.auto && <button className="btn-remove-sm" onClick={() => u("capital", { ...bs.capital, additions: bs.capital.additions.filter(x => x.id !== a.id) })}>✕</button>}
              </div>
            ))}
            <button className="btn-add-sm" onClick={() => u("capital", { ...bs.capital, additions: [...bs.capital.additions, { id: uid(), name: "", amount: "" }] })}>+ Add</button>
            <div className="sub-header red-text mt8">Deductions (−)</div>
            {bs.capital.deductions.map(d => (
              <div key={d.id} className="expense-row">
                <input className="exp-name-input" value={d.name} onChange={e => updCapDed(d.id, "name", e.target.value)} />
                <FInput value={d.amount} onChange={val => updCapDed(d.id, "amount", val)} />
                <button className="btn-remove-sm" onClick={() => u("capital", { ...bs.capital, deductions: bs.capital.deductions.filter(x => x.id !== d.id) })}>✕</button>
              </div>
            ))}
            <button className="btn-add-sm" onClick={() => u("capital", { ...bs.capital, deductions: [...bs.capital.deductions, { id: uid(), name: "", amount: "" }] })}>+ Add</button>
            <div className="closing-cap-display">Closing Capital: <strong>₹{fmt(capCalc.closingCapital)}</strong></div>
          </div>

          {/* Loans */}
          <LoanSection
            securedLoans={bs.securedLoans || []}
            unsecuredLoans={bs.unsecuredLoans || []}
            onChange={({ securedLoans, unsecuredLoans }) => onChange({ ...bs, securedLoans, unsecuredLoans })}
          />

          {/* Sundry Creditors */}
          <div className="section">
            <div className="section-header">Sundry Creditors / Trade Payables</div>
            <PartyBifurcation data={bs.sundryCreditors} onChange={val => u("sundryCreditors", val)} label="Sundry Creditors" />
          </div>

          {/* Other Payables */}
          <div className="section">
            <div className="section-header">Other Current Liabilities</div>
            {(bs.otherPayables || []).map((p, i) => (
              <div key={i} className="expense-row">
                <input className="exp-name-input" value={p.name} onChange={e => { const arr = [...bs.otherPayables]; arr[i] = { ...arr[i], name: e.target.value }; u("otherPayables", arr); }} />
                <FInput value={p.amount} onChange={val => { const arr = [...bs.otherPayables]; arr[i] = { ...arr[i], amount: val }; u("otherPayables", arr); }} />
                <button className="btn-remove-sm" onClick={() => u("otherPayables", bs.otherPayables.filter((_, j) => j !== i))}>✕</button>
              </div>
            ))}
            <button className="btn-add-sm" onClick={() => u("otherPayables", [...(bs.otherPayables || []), { name: "", amount: "" }])}>+ Add</button>
          </div>
        </div>

        {/* ── ASSETS ── */}
        <div className="bs-col">
          <div className="col-header asset">ASSETS</div>

          <div className="section">
            <div className="section-header">Fixed Assets — Net Block (auto from Dep Chart)</div>
            <div className="auto-val-display">₹{fmt(netFixedAssets)}</div>
          </div>

          <div className="section">
            <div className="section-header">Non-Current Assets</div>
            <div className="bs-row"><label>Investments</label><FInput value={bs.investments} onChange={val => u("investments", val)} /></div>
            {/* Other Non-Current Assets — now a list */}
            <div className="sub-header" style={{ marginTop: 10 }}>Other Non-Current Assets</div>
            {(bs.otherNonCurrentAssets || []).map((a, i) => (
              <div key={i} className="expense-row">
                <input className="exp-name-input" value={a.name} onChange={e => { const arr = [...bs.otherNonCurrentAssets]; arr[i] = { ...arr[i], name: e.target.value }; u("otherNonCurrentAssets", arr); }} placeholder="Asset name (e.g. Security Deposit, Goodwill...)" />
                <FInput value={a.amount} onChange={val => { const arr = [...bs.otherNonCurrentAssets]; arr[i] = { ...arr[i], amount: val }; u("otherNonCurrentAssets", arr); }} />
                <button className="btn-remove-sm" onClick={() => u("otherNonCurrentAssets", bs.otherNonCurrentAssets.filter((_, j) => j !== i))}>✕</button>
              </div>
            ))}
            <button className="btn-add-sm" onClick={() => u("otherNonCurrentAssets", [...(bs.otherNonCurrentAssets || []), { name: "", amount: "" }])}>+ Add Non-Current Asset</button>
            {totalOtherNCA > 0 && <div style={{ textAlign: "right", fontSize: 11, color: "#f0c040", marginTop: 4 }}>Total: ₹{fmt(totalOtherNCA)}</div>}
          </div>

          <div className="section">
            <div className="section-header">Inventories (auto from P&L Closing Stock)</div>
            <div className="auto-val-display green">₹{fmt(plCalc.closingStock)}</div>
          </div>

          {/* Sundry Debtors */}
          <div className="section">
            <div className="section-header">Trade Receivables / Sundry Debtors</div>
            <PartyBifurcation data={bs.sundryDebtors} onChange={val => u("sundryDebtors", val)} label="Sundry Debtors" />
          </div>

          <div className="section">
            <div className="section-header">Tax Recoverable</div>
            <div className="tax-grid">
              <div><label>TDS Receivable</label><FInput value={bs.tds} onChange={val => u("tds", val)} /></div>
              <div><label>TCS Receivable</label><FInput value={bs.tcs} onChange={val => u("tcs", val)} /></div>
              <div><label>GST Input Credit</label><FInput value={bs.gstInput} onChange={val => u("gstInput", val)} /></div>
              <div><label>Advance Tax / ITR Paid</label><FInput value={bs.advanceTax} onChange={val => u("advanceTax", val)} /></div>
            </div>
          </div>

          <div className="section">
            <div className="section-header">Cash & Bank <span className="total-inline">Total: ₹{fmt(totalBanks + v(bs.cash))}</span></div>
            <div className="bs-row"><label>Cash in Hand</label><FInput value={bs.cash} onChange={val => u("cash", val)} /></div>
            {(bs.banks || []).map(bank => (
              <div key={bank.id} className="expense-row">
                <input className="exp-name-input" value={bank.name} onChange={e => u("banks", bs.banks.map(b => b.id === bank.id ? { ...b, name: e.target.value } : b))} placeholder="Bank name & A/c no." />
                <FInput value={bank.balance} onChange={val => u("banks", bs.banks.map(b => b.id === bank.id ? { ...b, balance: val } : b))} />
                <button className="btn-remove-sm" onClick={() => u("banks", bs.banks.filter(b => b.id !== bank.id))}>✕</button>
              </div>
            ))}
            <button className="btn-add-sm" onClick={() => u("banks", [...(bs.banks || []), { id: uid(), name: "", balance: "" }])}>+ Add Bank</button>
          </div>

          <div className="section">
            <div className="section-header">Other Current Assets</div>
            {(bs.otherAssets || []).map((a, i) => (
              <div key={i} className="expense-row">
                <input className="exp-name-input" value={a.name} onChange={e => { const arr = [...bs.otherAssets]; arr[i] = { ...arr[i], name: e.target.value }; u("otherAssets", arr); }} />
                <FInput value={a.amount} onChange={val => { const arr = [...bs.otherAssets]; arr[i] = { ...arr[i], amount: val }; u("otherAssets", arr); }} />
                <button className="btn-remove-sm" onClick={() => u("otherAssets", bs.otherAssets.filter((_, j) => j !== i))}>✕</button>
              </div>
            ))}
            <button className="btn-add-sm" onClick={() => u("otherAssets", [...(bs.otherAssets || []), { name: "", amount: "" }])}>+ Add</button>
          </div>
        </div>
      </div>

      {/* SIGNATURE */}
      <div className="section" style={{ marginTop: 16 }}>
        <div className="section-header">Signature Details</div>
        <div className="sig-grid">
          <div><label>UDIN Number</label><input className="sig-input" value={bs.udin || ""} onChange={e => u("udin", e.target.value)} placeholder="Enter UDIN" /></div>
          <div><label>Date of Signing</label><input className="sig-input" type="date" value={bs.date || ""} onChange={e => u("date", e.target.value)} /></div>
          <div><label>Proprietor / Partner Name</label><input className="sig-input" value={bs.propName || entity?.propName || ""} onChange={e => u("propName", e.target.value)} /></div>
        </div>
      </div>
    </div>
  );
}

// ─── ENTITY FORM ───────────────────────────────────────────────────────────────
function EntityForm({ entity, onSave, onCancel }) {
  const [form, setForm] = useState(entity || { id: uid(), code: "", name: "", pan: "", gstin: "", address: "", propName: "", entityType: "Proprietorship", yearData: {} });
  const u = (k, val) => setForm(f => ({ ...f, [k]: val }));
  return (
    <div className="modal-overlay">
      <div className="modal-box">
        <div className="modal-header">{entity ? "Edit Client" : "New Client"}</div>
        <div className="form-grid">
          <div><label>Client Code *</label><input className="form-input" value={form.code} onChange={e => u("code", e.target.value)} /></div>
          <div><label>Business Name *</label><input className="form-input" value={form.name} onChange={e => u("name", e.target.value)} /></div>
          <div><label>PAN *</label><input className="form-input upper" value={form.pan} onChange={e => u("pan", e.target.value.toUpperCase())} maxLength={10} /></div>
          <div><label>GSTIN</label><input className="form-input upper" value={form.gstin} onChange={e => u("gstin", e.target.value.toUpperCase())} /></div>
          <div><label>Proprietor / Partner Name</label><input className="form-input" value={form.propName} onChange={e => u("propName", e.target.value)} /></div>
          <div><label>Entity Type</label><select className="form-input" value={form.entityType} onChange={e => u("entityType", e.target.value)}>{ENTITY_TYPES.map(t => <option key={t}>{t}</option>)}</select></div>
          <div className="full-width"><label>Address</label><textarea className="form-input" rows={2} value={form.address} onChange={e => u("address", e.target.value)} /></div>
        </div>
        <div className="modal-actions">
          <button className="btn-cancel" onClick={onCancel}>Cancel</button>
          <button className="btn-save" onClick={() => { if (!form.code || !form.name || !form.pan) return alert("Code, Name & PAN required!"); onSave(form); }}>Save Client</button>
        </div>
      </div>
    </div>
  );
}

// ─── YEAR SELECTOR MODAL ───────────────────────────────────────────────────────
function YearSelectorModal({ client, onSelect, onCancel }) {
  const [selFY, setSelFY] = useState(CURRENT_FY);
  const hasData = fy => !!(client.yearData && client.yearData[fy]);

  return (
    <div className="modal-overlay">
      <div className="modal-box" style={{ maxWidth: 480 }}>
        <div className="modal-header">Select Financial Year</div>
        <div style={{ fontSize: 13, color: "#8b949e", marginBottom: 16 }}>
          Client: <strong style={{ color: "#e6edf3" }}>{client.name}</strong>
        </div>
        <div className="fy-grid">
          {FY_LIST.map(fy => (
            <button
              key={fy}
              className={`fy-big-btn ${selFY === fy ? "active" : ""} ${hasData(fy) ? "has-data" : ""}`}
              onClick={() => setSelFY(fy)}
            >
              <span className="fy-big-label">FY {fy}</span>
              {hasData(fy) && <span className="fy-data-dot">Data ✓</span>}
              {!hasData(fy) && <span className="fy-new-dot">New</span>}
            </button>
          ))}
        </div>
        <div className="modal-actions" style={{ marginTop: 20 }}>
          <button className="btn-cancel" onClick={onCancel}>Cancel</button>
          <button className="btn-save" onClick={() => onSelect(selFY)}>
            {hasData(selFY) ? "Open FY " + selFY : "Create FY " + selFY}
          </button>
        </div>
      </div>
    </div>
  );
}

// ─── MAIN APP ──────────────────────────────────────────────────────────────────

// ═══ EXPORT ENGINE ═══
// ═══════════════════════════════════════════════════════════════════════════════
// ASKA ACCOUNTING SUITE — EXCEL EXPORT ENGINE (Phase 3)
// Pure browser-based Excel generation using SheetJS (xlsx library)
// No backend, no server — works 100% in browser
// ═══════════════════════════════════════════════════════════════════════════════


// ─── SHEET BUILDER HELPER ─────────────────────────────────────────────────────
// Returns array of row arrays — each cell is {v, t, s(style)}
class SheetBuilder {
  constructor(name) {
    this.name = name;
    this.rows = [];
    this.merges = [];
    this.colWidths = [];
  }

  setColWidths(widths) { this.colWidths = widths; }

  // Add a row, return row index
  addRow(cells) {
    this.rows.push(cells);
    return this.rows.length - 1;
  }

  blank(n = 1) { for (let i = 0; i < n; i++) this.rows.push([]); }

  // Add merge: row, colStart (0-indexed), colEnd (0-indexed)
  merge(row, c1, c2) {
    this.merges.push({ s: { r: row, c: c1 }, e: { r: row, c: c2 } });
  }

  build() {
    const ws = {};
    const range = { s: { r: 0, c: 0 }, e: { r: 0, c: 0 } };

    this.rows.forEach((row, ri) => {
      row.forEach((cell, ci) => {
        if (!cell) return;
        const addr = XLSX.utils.encode_cell({ r: ri, c: ci });
        ws[addr] = { v: cell.v ?? "", t: cell.t ?? "s", z: cell.z };
        if (ri > range.e.r) range.e.r = ri;
        if (ci > range.e.c) range.e.c = ci;
      });
    });

    ws["!ref"] = XLSX.utils.encode_range(range);
    if (this.merges.length) ws["!merges"] = this.merges;
    if (this.colWidths.length) ws["!cols"] = this.colWidths.map(w => ({ wpx: w }));
    return ws;
  }
}

// ─── PREV YEAR CALC HELPER ───────────────────────────────────────────────────
function getPrevFigures(prevData) {
  if (!prevData) return {};
  const pl   = prevData.pl  || {};
  const dep  = prevData.dep || {};
  const bs   = prevData.bs  || {};
  const { assets: ca, totalDep: itDep } = calcDep(dep.assets || []);
  const plc  = calcPL(pl, itDep);
  const capc = calcCapital(bs, plc.netProfit);
  const netFixed = ca.reduce((s, a) => s + (a._cw || 0), 0);
  const secLoans   = (bs.securedLoans   || []).map(calcLoan);
  const unsecLoans = (bs.unsecuredLoans || []).map(calcLoan);
  const totalSec   = secLoans.reduce((s,l)=>s+l._closing, 0);
  const totalUnsec = unsecLoans.reduce((s,l)=>s+l._closing, 0);
  const credData   = bs.sundryCreditors || {};
  const credTotal  = credData.mode==="party"
    ? (credData.parties||[]).reduce((s,p)=>s+v(p.amount),0) : v(credData.total);
  const debData   = bs.sundryDebtors || {};
  const debTotal  = debData.mode==="party"
    ? (debData.parties||[]).reduce((s,p)=>s+v(p.amount),0) : v(debData.total);
  const otherPay  = (bs.otherPayables||[]).reduce((s,p)=>s+v(p.amount),0);
  const cashBank  = (bs.banks||[]).reduce((s,b)=>s+v(b.balance),0) + v(bs.cash);
  const otherCAT  = v(bs.tds)+v(bs.tcs)+v(bs.gstInput)+v(bs.advanceTax)+(bs.otherAssets||[]).reduce((s,a)=>s+v(a.amount),0);
  const otherNCA  = (Array.isArray(bs.otherNonCurrentAssets)?bs.otherNonCurrentAssets:[]).reduce((s,a)=>s+v(a.amount),0);
  const invest    = v(bs.investments);
  const inventory = plc.closingStock;
  const totalLiab  = capc.closingCap + totalSec + totalUnsec + credTotal + otherPay;
  const totalAssets = netFixed + invest + otherNCA + inventory + debTotal + cashBank + otherCAT;
  return {
    // BS figures
    capital: capc.closingCap,
    totalSec, totalUnsec, totalLoans: totalSec+totalUnsec,
    credTotal, otherPay, totalLiab,
    netFixed, invest, otherNCA, inventory, debTotal, cashBank, otherCAT, totalAssets,
    // PL figures
    totalRev: plc.totalRev, otherInc: plc.otherInc, totalInc: plc.totalInc,
    cogs: plc.cogs, openingStock: plc.openingStock, totalPur: plc.totalPur,
    freight: plc.freight, closingStock: plc.closingStock,
    totalOtherExp: plc.totalOtherExp, itDep,
    totalExp: plc.totalExp, pbt: plc.pbt, taxTotal: plc.taxTotal, netProfit: plc.netProfit,
    // Capital detail
    openingCap: capc.openingCap, totalAdd: capc.totalAdd, totalDed: capc.totalDed,
    // Loans detail for Working
    secLoans, unsecLoans,
    // Cash detail
    cash: v(bs.cash), banks: bs.banks||[],
    // Other current assets detail
    tds: v(bs.tds), tcs: v(bs.tcs), gstInput: v(bs.gstInput), advanceTax: v(bs.advanceTax),
  };
}

// ─── BUILD BS SHEET ───────────────────────────────────────────────────────────
function buildBS(data, entity, fy, prevFY, prevData) {
  const sb = new SheetBuilder("BS");
  sb.setColWidths([30, 320, 80, 130, 130]);

  const pl = data.pl || {};
  const dep = data.dep || {};
  const bs = data.bs || {};
  const { assets: ca, totalDep: itDep } = calcDep(dep.assets || []);
  const plc = calcPL(pl, itDep);
  const capc = calcCapital(bs, plc.netProfit);
  const netFixed = ca.reduce((s, a) => s + (a._cw || 0), 0);
  const secLoans = (bs.securedLoans || []).map(calcLoan);
  const unsecLoans = (bs.unsecuredLoans || []).map(calcLoan);
  const totalSec = secLoans.reduce((s, l) => s + l._closing, 0);
  const totalUnsec = unsecLoans.reduce((s, l) => s + l._closing, 0);
  const totalLoans = totalSec + totalUnsec;
  const credData = bs.sundryCreditors || {};
  const credTotal = credData.mode === "party"
    ? (credData.parties || []).reduce((s, p) => s + v(p.amount), 0)
    : v(credData.total);
  const debData = bs.sundryDebtors || {};
  const debTotal = debData.mode === "party"
    ? (debData.parties || []).reduce((s, p) => s + v(p.amount), 0)
    : v(debData.total);
  const otherPay = (bs.otherPayables || []).reduce((s, p) => s + v(p.amount), 0);
  const cashBank = (bs.banks || []).reduce((s, b) => s + v(b.balance), 0) + v(bs.cash);
  const otherCATotal = v(bs.tds)+v(bs.tcs)+v(bs.gstInput)+v(bs.advanceTax)+(bs.otherAssets||[]).reduce((s,a)=>s+v(a.amount),0);
  const otherNCAList = Array.isArray(bs.otherNonCurrentAssets) ? bs.otherNonCurrentAssets : [];
  const otherNCA = otherNCAList.reduce((s, a) => s + v(a.amount), 0);
  const invest = v(bs.investments);
  const inventory = plc.closingStock;
  const totalLiab = capc.closingCap + totalLoans + credTotal + otherPay;
  const totalAssets = netFixed + invest + otherNCA + inventory + debTotal + cashBank + otherCATotal;
  const fyYear = fy ? fy.split("-")[1] : "";
  const prevFYYear = prevFY ? prevFY.split("-")[1] : "";

  // ── Previous year figures ──────────────────────────────────────────────────
  const py = getPrevFigures(prevData);

  const S = (val) => ({ v: val, t: "s" });
  const N = (val) => ({ v: (val && val !== 0) ? val : null, t: "n", z: '#,##0.00;(#,##0.00);"-"' });

  let r;

  r = sb.addRow([S(""), S(entity.name || ""), S(""), S(""), S("")]);  sb.merge(r, 0, 4);
  r = sb.addRow([S(""), S(`Prop: ${entity.propName || ""}`), S(""), S(""), S("")]);  sb.merge(r, 0, 4);
  r = sb.addRow([S(""), S(`GSTIN: ${entity.gstin || ""}`), S(""), S(""), S("")]);  sb.merge(r, 0, 4);
  r = sb.addRow([S(""), S(entity.address || ""), S(""), S(""), S("")]);  sb.merge(r, 0, 4);
  r = sb.addRow([S(""), S(`Balance Sheet as at 31st March, ${fyYear}`), S(""), S(""), S("")]);  sb.merge(r, 0, 4);
  sb.blank();

  r = sb.addRow([S(""), S("Particulars"), S("Note No."), S(`As at 31st March, ${fyYear}`), S(prevFYYear ? `As at 31st March, ${prevFYYear}` : "Previous Year")]);
  sb.blank();

  // A. EQUITY & LIABILITIES
  r = sb.addRow([S("A."), S("EQUITY AND LIABILITIES"), S(""), S(""), S("")]);  sb.merge(r, 1, 4);
  r = sb.addRow([S("1."), S("Owner's Funds"), S(""), S(""), S("")]);
  r = sb.addRow([S(""), S("  (a) Owner's Capital Account"), S("3"), N(capc.closingCap), N(py.capital)]);
  r = sb.addRow([S(""), S("  (b) Reserves and Surplus"), S("4"), N(null), N(null)]);
  sb.blank();

  r = sb.addRow([S("2."), S("Non-Current Liabilities"), S(""), S(""), S("")]);
  r = sb.addRow([S(""), S("  (a) Long-term Borrowings (Secured)"), S("5a"), N(totalSec), N(py.totalSec)]);
  r = sb.addRow([S(""), S("  (b) Long-term Borrowings (Unsecured)"), S("5b"), N(totalUnsec), N(py.totalUnsec)]);
  sb.blank();

  r = sb.addRow([S("3."), S("Current Liabilities"), S(""), S(""), S("")]);
  r = sb.addRow([S(""), S("  (a) Short-term Borrowings"), S("6"), N(null), N(null)]);
  r = sb.addRow([S(""), S("  (b) Trade Payables (Sundry Creditors)"), S("7"), N(credTotal), N(py.credTotal)]);
  r = sb.addRow([S(""), S("  (c) Other Current Liabilities"), S("8"), N(otherPay), N(py.otherPay)]);
  r = sb.addRow([S(""), S("  (d) Short-term Provisions"), S("9"), N(null), N(null)]);
  sb.blank();

  r = sb.addRow([S(""), S("TOTAL"), S(""), N(totalLiab), N(py.totalLiab)]);
  sb.blank(); sb.blank();

  // B. ASSETS
  r = sb.addRow([S("B."), S("ASSETS"), S(""), S(""), S("")]);  sb.merge(r, 1, 4);
  r = sb.addRow([S("1."), S("Non-Current Assets"), S(""), S(""), S("")]);
  r = sb.addRow([S(""), S("  (a) Property, Plant & Equipment (Net Block)"), S("10"), N(netFixed), N(py.netFixed)]);
  r = sb.addRow([S(""), S("  (b) Investments"), S("11"), N(invest), N(py.invest)]);
  r = sb.addRow([S(""), S("  (c) Other Non-Current Assets"), S("12"), N(otherNCA), N(py.otherNCA)]);
  sb.blank();

  r = sb.addRow([S("2."), S("Current Assets"), S(""), S(""), S("")]);
  r = sb.addRow([S(""), S("  (a) Inventories / Closing Stock"), S("13"), N(inventory), N(py.inventory)]);
  r = sb.addRow([S(""), S("  (b) Trade Receivables (Sundry Debtors)"), S("14"), N(debTotal), N(py.debTotal)]);
  r = sb.addRow([S(""), S("  (c) Cash & Cash Equivalents"), S("15"), N(cashBank), N(py.cashBank)]);
  r = sb.addRow([S(""), S("  (d) Other Current Assets (TDS/TCS/GST/Adv Tax)"), S("16"), N(otherCATotal), N(py.otherCAT)]);
  sb.blank();

  r = sb.addRow([S(""), S("TOTAL"), S(""), N(totalAssets), N(py.totalAssets)]);
  sb.blank();

  const diff = totalLiab - totalAssets;
  r = sb.addRow([S(""), S("Balance Check (Difference — should be zero)"), S(""), N(diff), S("")]);
  sb.blank(); sb.blank();

  r = sb.addRow([S(""), S("Summary of Significant Accounting Policies — Notes 1-2"), S(""), S(""), S("")]);  sb.merge(r, 1, 4);
  r = sb.addRow([S(""), S("The accompanying notes form an integral part of the financial statements."), S(""), S(""), S("")]);  sb.merge(r, 1, 4);
  r = sb.addRow([S(""), S("In terms of our report of even date annexed."), S(""), S(""), S("")]);  sb.merge(r, 1, 4);
  sb.blank(); sb.blank();

  r = sb.addRow([S(""), S("For M/s ASKA & Associates"), S(""), S(`For ${entity.name || ""}`), S("")]);
  r = sb.addRow([S(""), S("Chartered Accountants"), S(""), S(""), S("")]);
  sb.blank(); sb.blank(); sb.blank();
  const propName = bs.propName || entity.propName || "";
  r = sb.addRow([S(""), S("CA Ashish Kumar"), S(""), S(propName), S("")]);
  r = sb.addRow([S(""), S("(Partner)"), S(""), S("(Proprietor / Partner)"), S("")]);
  r = sb.addRow([S(""), S("Membership No. 438283"), S(""), S(""), S("")]);
  r = sb.addRow([S(""), S("Firm Registration No. 022074C"), S(""), S(""), S("")]);
  r = sb.addRow([S(""), S(`UDIN: ${bs.udin || ""}`), S(""), S(""), S("")]);
  r = sb.addRow([S(""), S("Place: Arrah"), S(""), S("Place: Arrah"), S("")]);
  r = sb.addRow([S(""), S(`Date: ${bs.date || ""}`), S(""), S(`Date: ${bs.date || ""}`), S("")]);

  return sb.build();
}

// ─── BUILD PL SHEET ───────────────────────────────────────────────────────────
function buildPL(data, entity, fy, prevFY, prevData) {
  const sb = new SheetBuilder("PL");
  sb.setColWidths([30, 330, 75, 130, 130]);

  const pl = data.pl || {};
  const dep = data.dep || {};
  const bs = data.bs || {};
  const { totalDep: itDep } = calcDep(dep.assets || []);
  const plc = calcPL(pl, itDep);
  const fyYear = fy ? fy.split("-")[1] : "";
  const prevYear = prevFY ? prevFY.split("-")[1] : "";

  // ── Previous year figures ─────────────────────────────────────────────────
  const py = getPrevFigures(prevData);

  const S = (val) => ({ v: val, t: "s" });
  const N = (val) => ({ v: (val && val !== 0) ? val : null, t: "n", z: '#,##0.00;(#,##0.00);"-"' });

  let r;

  r = sb.addRow([S(""), S(entity.name || ""), S(""), S(""), S("")]);  sb.merge(r, 0, 4);
  r = sb.addRow([S(""), S(`Prop: ${entity.propName || ""}`), S(""), S(""), S("")]);  sb.merge(r, 0, 4);
  r = sb.addRow([S(""), S(`Statement of Profit & Loss for the year ended 31st March, ${fyYear}`), S(""), S(""), S("")]);  sb.merge(r, 0, 4);
  sb.blank();

  r = sb.addRow([S(""), S("Particulars"), S("Note No."), S(`Year ended 31.03.${fyYear}`), S(prevYear ? `Year ended 31.03.${prevYear}` : "Previous Year")]);
  sb.blank();

  // 1. INCOME
  r = sb.addRow([S("1."), S("INCOME"), S(""), S(""), S("")]);  sb.merge(r, 1, 4);
  r = sb.addRow([S(""), S("  (a) Revenue from Operations (Net)"), S("17"), N(plc.totalRev), N(py.totalRev)]);
  for (const h of (pl.revenueHeads || [])) {
    const amt = v(h.amount);
    if (amt) sb.addRow([S(""), S(`        ${h.name}${h.rcm ? "  [RCM]" : ""}`), S(""), N(amt), S("")]);
  }
  r = sb.addRow([S(""), S("  (b) Other Income"), S("18"), N(plc.otherInc), N(py.otherInc)]);
  for (const inc of (pl.otherIncome || [])) {
    const amt = v(inc.amount);
    if (amt) sb.addRow([S(""), S(`        ${inc.name}`), S(""), N(amt), S("")]);
  }
  sb.blank();
  r = sb.addRow([S(""), S("Total Income"), S(""), N(plc.totalInc), N(py.totalInc)]);
  sb.blank();

  // 2. EXPENSES
  r = sb.addRow([S("2."), S("EXPENSES"), S(""), S(""), S("")]);  sb.merge(r, 1, 4);
  r = sb.addRow([S(""), S("  (a) Cost of Goods Sold"), S("19"), N(plc.cogs), N(py.cogs)]);
  sb.addRow([S(""), S("        Opening Stock"), S(""), N(plc.openingStock), S("")]);
  for (const pur of (pl.purchaseBifurcation || [])) {
    const amt = v(pur.amount);
    if (amt) {
      let lbl = pur.label || "";
      if (pur.type === "gst") lbl += ` (${pur.rate})`;
      sb.addRow([S(""), S(`        Purchase — ${lbl}`), S(""), N(amt), S("")]);
    }
  }
  if (plc.freight) sb.addRow([S(""), S("        Freight / Cartage Inward"), S(""), N(plc.freight), S("")]);
  sb.addRow([S(""), S("        Less: Closing Stock"), S(""), N(-plc.closingStock), S("")]);
  sb.blank();

  for (const exp of (pl.expenses || [])) {
    const amt = v(exp.amount);
    if (amt) sb.addRow([S(""), S(`  ${exp.name}`), S(""), N(amt), S("")]);
  }
  r = sb.addRow([S(""), S("  (d) Depreciation & Amortisation (IT Act)"), S("22"), N(itDep), N(py.itDep)]);
  sb.blank();

  const tx = pl.taxExpenses || {};
  const taxTotal = v(tx.currentTax) + v(tx.deferredTax) + v(tx.excessShortTax);
  if (taxTotal) {
    sb.addRow([S(""), S("  Tax Expenses:"), S(""), S(""), S("")]);
    if (v(tx.currentTax)) sb.addRow([S(""), S("    Current Tax"), S(""), N(v(tx.currentTax)), S("")]);
    if (v(tx.deferredTax)) sb.addRow([S(""), S("    Deferred Tax"), S(""), N(v(tx.deferredTax)), S("")]);
    if (v(tx.excessShortTax)) sb.addRow([S(""), S("    Excess/Short Provision"), S(""), N(v(tx.excessShortTax)), S("")]);
    sb.blank();
  }

  r = sb.addRow([S(""), S("Total Expenses"), S(""), N(plc.totalExp), N(py.totalExp)]);
  sb.blank();

  r = sb.addRow([S("3."), S("Profit / (Loss) Before Exceptional Items and Tax  (1 - 2)"), S(""), N(plc.pbt), N(py.pbt)]);
  r = sb.addRow([S(""), S("Exceptional Items"), S(""), N(null), N(null)]);
  sb.blank();

  r = sb.addRow([S("7."), S("Profit Before Tax"), S(""), N(plc.pbt), N(py.pbt)]);
  sb.blank();

  r = sb.addRow([S("9."), S("PROFIT / (LOSS) FOR THE YEAR  (Net Profit)"), S(""), N(plc.netProfit), N(py.netProfit)]);
  sb.blank(); sb.blank();

  // Signatures
  r = sb.addRow([S(""), S("For M/s ASKA & Associates"), S(""), S(`For ${entity.name || ""}`), S("")]);
  r = sb.addRow([S(""), S("Chartered Accountants"), S(""), S(""), S("")]);
  sb.blank(); sb.blank(); sb.blank();
  r = sb.addRow([S(""), S("CA Ashish Kumar"), S(""), S(""), S("")]);
  r = sb.addRow([S(""), S("(Partner)"), S(""), S(""), S("")]);
  r = sb.addRow([S(""), S("Membership No. 438283"), S(""), S(""), S("")]);
  r = sb.addRow([S(""), S("Firm Registration No. 022074C"), S(""), S(""), S("")]);
  r = sb.addRow([S(""), S(`UDIN: ${data.bs?.udin || ""}`), S(""), S(""), S("")]);
  r = sb.addRow([S(""), S("Place: Arrah"), S(""), S(""), S("")]);
  r = sb.addRow([S(""), S(`Date: ${data.bs?.date || ""}`), S(""), S(""), S("")]);

  return sb.build();
}

// ─── BUILD DEP SHEET ──────────────────────────────────────────────────────────
function buildDEP(data, entity, fy) {
  const sb = new SheetBuilder("DEP");
  sb.setColWidths([30, 210, 55, 105, 105, 105, 105, 105, 105, 105, 105, 105]);

  const { assets: ca, totalDep } = calcDep((data.dep || {}).assets || []);
  const fyYear = fy ? fy.split("-")[1] : "";

  const S = (val) => ({ v: val, t: "s" });
  const N = (val) => ({ v: (val && val !== 0) ? val : null, t: "n", z: '#,##0.00;(#,##0.00);"-"' });

  let r;
  r = sb.addRow([S(""), S(entity.name || ""), ...Array(10).fill(S(""))]);
  sb.merge(r, 0, 11);
  r = sb.addRow([S(""), S(`Depreciation Chart as per Income Tax Act, 1961  —  FY ${fy}`), ...Array(10).fill(S(""))]);
  sb.merge(r, 0, 11);
  r = sb.addRow([S(""), S("(Amount in Rs.)"), ...Array(10).fill(S(""))]);
  sb.merge(r, 0, 11);
  sb.blank();

  // Headers
  r = sb.addRow([
    S(""), S("PARTICULARS"), S("RATE %"),
    S("OPENING WDV (01 Apr)"),
    S("ADDITION > 180 days"), S("ADDITION < 180 days"),
    S("SALE / ADJ"), S("TOTAL BLOCK"),
    S("DEP (FULL)"), S("DEP (HALF)"),
    S("TOTAL DEP"), S("NET WDV (31 Mar)")
  ]);

  let tbAll = 0, daAll = 0, dbAll = 0, twdvAll = 0;

  for (const a of ca) {
    sb.addRow([
      S(""), S(a.name || ""), S(`${((a.rate || 0) * 100).toFixed(0)}%`),
      N(v(a.openingWDV)), N(v(a.addAbove180)), N(v(a.addBelow180)),
      N(v(a.sale)), N(a._tb),
      N(a._da), N(a._db), N(a._td), N(a._cw)
    ]);
    tbAll += a._tb; daAll += a._da; dbAll += a._db; twdvAll += a._cw;
  }

  sb.blank();
  sb.addRow([
    S(""), S("TOTAL"), S(""), S(""), S(""), S(""), S(""),
    N(tbAll), N(daAll), N(dbAll), N(totalDep), N(twdvAll)
  ]);

  return sb.build();
}

// ─── BUILD WORKING SHEET ──────────────────────────────────────────────────────
function buildWorking(data, entity, fy, prevData) {
  const sb = new SheetBuilder("WORKING");
  sb.setColWidths([30, 310, 60, 130, 130]);

  const pl = data.pl || {};
  const bs = data.bs || {};
  const dep = data.dep || {};
  const taxComp = data.taxComp || {};
  const { totalDep: itDep } = calcDep(dep.assets || []);
  const plc = calcPL(pl, itDep);
  const capc = calcCapital(bs, plc.netProfit);
  const secLoans = (bs.securedLoans || []).map(calcLoan);
  const unsecLoans = (bs.unsecuredLoans || []).map(calcLoan);
  const py = getPrevFigures(prevData);

  const S = (val) => ({ v: val, t: "s" });
  const N = (val) => ({ v: (val && val !== 0) ? val : null, t: "n", z: '#,##0.00;(#,##0.00);"-"' });

  let r;

  r = sb.addRow([S(""), S("WORKING NOTES & SCHEDULES"), S(""), S(""), S("")]);
  sb.merge(r, 0, 4);
  r = sb.addRow([S(""), S(`${entity.name}  —  FY ${fy}`), S(""), S(""), S("")]);
  sb.merge(r, 0, 4);
  sb.blank();

  const noteHdr = (no, title) => {
    const row = sb.addRow([S(""), S(`Note ${no}:  ${title}`), S(""), S("Current Year"), S("Previous Year")]);
    return row;
  };
  const noteRow = (txt, curr, prev) => {
    sb.addRow([S(""), S(`  ${txt}`), S(""), N(curr), N((prev !== undefined && prev !== null && prev !== 0) ? prev : null)]);
  };
  const totalNote = (txt, curr, prev) => {
    sb.addRow([S(""), S(`  ${txt}`), S(""), N(curr), N((prev !== undefined && prev !== null && prev !== 0) ? prev : null)]);
  };

  // Note 3: Capital
  noteHdr(3, "Owner's Capital Account");
  noteRow("Opening Balance", capc.openingCap, py.openingCap);
  for (const a of capc.additions) {
    const amt = v(a.amount);
    if (amt) noteRow(a.name, amt);
  }
  noteRow("Total Additions (A)", capc.openingCap + capc.totalAdd);
  for (const d of (bs.capital?.deductions || [])) {
    const amt = v(d.amount);
    if (amt) noteRow(d.name, amt);
  }
  noteRow("Total Deductions (B)", capc.totalDed);
  totalNote("Closing Capital (A - B)", capc.closingCap, py.capital);
  sb.blank();

  // Note 5: Loans
  noteHdr(5, "Long-Term Borrowings");
  noteRow("A. Secured Loans", null);
  for (const l of secLoans) {
    noteRow(`  ${l.name}  (Interest: ₹${(l._interest).toFixed(2)})`, l._closing);
  }
  totalNote("Sub-Total Secured", secLoans.reduce((s, l) => s + l._closing, 0), py.totalSec);
  sb.blank();
  noteRow("B. Unsecured Loans", null);
  for (const l of unsecLoans) {
    noteRow(`  ${l.name}  (Interest: ₹${(l._interest).toFixed(2)})`, l._closing);
  }
  totalNote("Sub-Total Unsecured", unsecLoans.reduce((s, l) => s + l._closing, 0), py.totalUnsec);
  totalNote("TOTAL Borrowings", secLoans.reduce((s,l)=>s+l._closing,0) + unsecLoans.reduce((s,l)=>s+l._closing,0), py.totalLoans);
  sb.blank();

  // Note 7: Creditors
  noteHdr(7, "Trade Payables (Sundry Creditors)");
  const credData = bs.sundryCreditors || {};
  if (credData.mode === "party") {
    for (const p of (credData.parties || [])) {
      if (v(p.amount)) noteRow(p.name, v(p.amount));
    }
    totalNote("Total Trade Payables", (credData.parties || []).reduce((s,p)=>s+v(p.amount),0));
  } else {
    noteRow("Sundry Creditors", v(credData.total));
    totalNote("Total", v(credData.total));
  }
  sb.blank();

  // Note 13: Inventory
  noteHdr(13, "Inventories / Closing Stock");
  if (pl.closingStockMode === "auto") {
    for (const item of (pl.closingStockBifurcation || [])) {
      const amt = v(item.amount);
      let lbl = item.label || "Stock";
      if (item.type === "gst") lbl += ` (${item.rate})`;
      if (amt) noteRow(lbl, amt);
    }
  } else {
    noteRow("Closing Stock", plc.closingStock);
  }
  totalNote("Total Inventories", plc.closingStock, py.inventory);
  sb.blank();

  // Note 14: Debtors
  noteHdr(14, "Trade Receivables (Sundry Debtors)");
  const debData = bs.sundryDebtors || {};
  if (debData.mode === "party") {
    for (const p of (debData.parties || [])) {
      if (v(p.amount)) noteRow(p.name, v(p.amount));
    }
    totalNote("Total", (debData.parties || []).reduce((s,p)=>s+v(p.amount),0));
  } else {
    noteRow("Sundry Debtors", v(debData.total));
    totalNote("Total", v(debData.total));
  }
  sb.blank();

  // Note 15: Cash & Bank
  noteHdr(15, "Cash & Cash Equivalents");
  noteRow("Cash in Hand", v(bs.cash));
  for (const bank of (bs.banks || [])) {
    if (v(bank.balance)) noteRow(bank.name, v(bank.balance));
  }
  totalNote("Total Cash & Bank", v(bs.cash) + (bs.banks||[]).reduce((s,b)=>s+v(b.balance),0));
  sb.blank();

  // Note 16: Other Current Assets
  noteHdr(16, "Other Current Assets");
  if (v(bs.tds)) noteRow("TDS Receivable", v(bs.tds));
  if (v(bs.tcs)) noteRow("TCS Receivable", v(bs.tcs));
  if (v(bs.gstInput)) noteRow("GST Input Credit", v(bs.gstInput));
  if (v(bs.advanceTax)) noteRow("Advance Tax / ITR Paid", v(bs.advanceTax));
  for (const a of (bs.otherAssets || [])) {
    if (v(a.amount)) noteRow(a.name, v(a.amount));
  }
  totalNote("Total", v(bs.tds)+v(bs.tcs)+v(bs.gstInput)+v(bs.advanceTax)+(bs.otherAssets||[]).reduce((s,a)=>s+v(a.amount),0));
  sb.blank();

  // Note 17: Revenue from Operations
  noteHdr(17, "Revenue from Operations");
  for (const h of (pl.revenueHeads || [])) {
    const amt = v(h.amount);
    if (amt) noteRow(`${h.name}${h.rcm ? "  [RCM]" : ""}`, amt);
  }
  totalNote("Total Revenue from Operations", plc.totalRev, py.totalRev);
  sb.blank();

  // Note 18: Other Income
  noteHdr(18, "Other Income");
  for (const inc of (pl.otherIncome || [])) {
    if (v(inc.amount)) noteRow(inc.name, v(inc.amount));
  }
  totalNote("Total Other Income", plc.otherInc, py.otherInc);
  sb.blank();

  // Note 19: COGS
  noteHdr(19, "Cost of Goods Sold (Trading Account)");
  noteRow("Opening Stock", plc.openingStock);
  for (const pur of (pl.purchaseBifurcation || [])) {
    const amt = v(pur.amount);
    if (amt) {
      let lbl = pur.label || "";
      if (pur.type === "gst") lbl += ` (${pur.rate})`;
      noteRow(`Purchase — ${lbl}`, amt);
    }
  }
  if (plc.freight) noteRow("Freight / Cartage Inward", plc.freight);
  noteRow("Less: Closing Stock", -plc.closingStock);
  totalNote("Total COGS", plc.cogs, py.cogs);
  sb.blank();

  // Note 23: Other Expenses
  noteHdr(23, "Other Expenses");
  for (const exp of (pl.expenses || [])) {
    if (v(exp.amount)) noteRow(exp.name, v(exp.amount));
  }
  totalNote("Total Other Expenses", plc.totalOtherExp, py.totalOtherExp);
  sb.blank(); sb.blank();

  // TAXABLE INCOME COMPUTATION
  r = sb.addRow([S(""), S("COMPUTATION OF TAXABLE INCOME"), S(""), S(""), S("")]);
  sb.merge(r, 0, 4);
  r = sb.addRow([S(""), S("As per Income Tax Act, 1961"), S(""), S(""), S("")]);
  sb.merge(r, 0, 4);
  sb.blank();

  const disallowed = (taxComp.disallowedExpenses || []).reduce((s, d) => s + v(d.amount), 0);
  const otherAdd   = (taxComp.otherAdditions   || []).reduce((s, d) => s + v(d.amount), 0);
  const otherDed   = (taxComp.otherDeductions  || []).reduce((s, d) => s + v(d.amount), 0);
  const taxableInc = plc.netProfit + disallowed + otherAdd - otherDed;
  const advTaxPd   = v(taxComp.advanceTaxPaid);
  const tdsTcs     = v(taxComp.tdsTcsPaid);
  const sat        = v(taxComp.selfAssessmentTax);
  const taxPaid    = advTaxPd + tdsTcs + sat;
  const estTax     = taxableInc > 0 ? taxableInc * 0.3 : 0;
  const netTax     = estTax - taxPaid;

  noteRow("Net Profit as per Books", plc.netProfit);
  noteRow("Add: Book Depreciation (add back)", itDep);
  for (const d of (taxComp.disallowedExpenses || [])) {
    if (v(d.amount)) noteRow(`Add: ${d.name}`, v(d.amount));
  }
  for (const d of (taxComp.otherAdditions || [])) {
    if (v(d.amount)) noteRow(`Add: ${d.name}`, v(d.amount));
  }
  if (plc.rcmTotal) noteRow("Add: RCM Income", plc.rcmTotal);
  noteRow("Less: IT Act Depreciation (WDV)", -itDep);
  for (const d of (taxComp.otherDeductions || [])) {
    if (v(d.amount)) noteRow(`Less: ${d.name}`, -v(d.amount));
  }
  totalNote("Taxable Business Income", taxableInc);
  sb.blank();
  noteRow("Estimated Tax @ 30%", estTax);
  if (advTaxPd) noteRow("Less: Advance Tax Paid", -advTaxPd);
  if (tdsTcs) noteRow("Less: TDS / TCS (26AS)", -tdsTcs);
  if (sat) noteRow("Less: Self Assessment Tax", -sat);
  totalNote(netTax >= 0 ? "Tax Payable" : "Tax Refundable", Math.abs(netTax));

  return sb.build();
}

// ─── MAIN EXPORT FUNCTION ─────────────────────────────────────────────────────
function generateExcel(clientData, selectedFY, overridePrevFY) {
  const entity = {
    name:       clientData.name || "",
    propName:   clientData.propName || "",
    pan:        clientData.pan || "",
    gstin:      clientData.gstin || "",
    address:    clientData.address || "",
    entityType: clientData.entityType || "",
    code:       clientData.code || "",
  };

  const yearData = clientData.yearData || {};
  const fy = selectedFY || Object.keys(yearData).sort().reverse()[0] || "2024-25";
  const data = yearData[fy] || {};

  const fyIdx = FY_LIST.indexOf(fy);
  // Use override prevFY if provided, else auto-detect
  const prevFY = overridePrevFY !== undefined
    ? (overridePrevFY === "none" ? null : overridePrevFY)
    : (fyIdx > 0 ? FY_LIST[fyIdx - 1] : null);
  const prevData = prevFY ? yearData[prevFY] : null;

  const wb = XLSX.utils.book_new();

  const wsBS      = buildBS(data, entity, fy, prevFY, prevData);
  const wsPL      = buildPL(data, entity, fy, prevFY, prevData);
  const wsDEP     = buildDEP(data, entity, fy);
  const wsWorking = buildWorking(data, entity, fy, prevData);

  XLSX.utils.book_append_sheet(wb, wsBS,      "BS");
  XLSX.utils.book_append_sheet(wb, wsPL,      "PL");
  XLSX.utils.book_append_sheet(wb, wsDEP,     "DEP");
  XLSX.utils.book_append_sheet(wb, wsWorking, "WORKING");

  const fyLabel = fy.replace("-", "_");
  const fileName = `${entity.name.replace(/[\/\\:*?"<>|]/g, "_")}_FY${fyLabel}.xlsx`;

  // Base64 data URI download — works in sandboxed iframes
  const wbout = XLSX.write(wb, { bookType: "xlsx", type: "base64" });
  const dataURI = "data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64," + wbout;
  const a = document.createElement("a");
  a.href = dataURI;
  a.download = fileName;
  a.style.display = "none";
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  return fileName;
}

// ─── EXPORT MODAL COMPONENT ───────────────────────────────────────────────────
function ExportModal({ client, selectedFY, onClose }) {
  const [status, setStatus]       = useState("idle");
  const [fileName, setFileName]   = useState("");
  const [errMsg, setErrMsg]       = useState("");
  const [exportFY, setExportFY]   = useState(selectedFY || CURRENT_FY);
  const [compareFY, setCompareFY] = useState("auto"); // "auto"=prev year, "none", or specific FY

  const hasData = fy => !!(client?.yearData?.[fy]);

  // Auto previous year
  const autoPrevFY = () => {
    const idx = FY_LIST.indexOf(exportFY);
    return idx > 0 ? FY_LIST[idx - 1] : null;
  };

  const getCompareFY = () => {
    if (compareFY === "auto") return autoPrevFY();
    if (compareFY === "none") return null;
    return compareFY;
  };

  const handleExport = () => {
    if (!client) return;
    setStatus("generating");
    setErrMsg("");
    setTimeout(() => {
      try {
        const prevFY = getCompareFY();
        const fn = generateExcel(client, exportFY, prevFY);
        setFileName(fn);
        setStatus("done");
      } catch (e) {
        setErrMsg(e.message || "Export failed");
        setStatus("error");
      }
    }, 100);
  };

  const compareFYOptions = ["auto", "none", ...FY_LIST.filter(fy => fy !== exportFY)];

  return (
    <div className="exp-overlay">
      <div className="exp-modal">
        <div className="exp-header">
          <span>📊 Export to Excel</span>
          <button className="exp-close" onClick={onClose}>✕</button>
        </div>

        <div className="exp-client-info">
          <div className="exp-client-name">{client?.name}</div>
          <div className="exp-client-pan">{client?.pan} · {client?.entityType}</div>
        </div>

        {/* CURRENT YEAR SELECTION */}
        <div className="exp-fy-section">
          <div className="exp-label">Current Year (Main Year):</div>
          <div className="exp-fy-grid">
            {FY_LIST.map(fy => (
              <button key={fy}
                className={`exp-fy-btn ${exportFY === fy ? "active" : ""} ${hasData(fy) ? "has-data" : "no-data"}`}
                onClick={() => { setExportFY(fy); setCompareFY("auto"); }}
              >
                <span className="exp-fy-label">FY {fy}</span>
                <span className="exp-fy-sub">{hasData(fy) ? "✓ Data" : "Empty"}</span>
              </button>
            ))}
          </div>
        </div>

        {/* COMPARISON YEAR SELECTION */}
        <div className="exp-fy-section">
          <div className="exp-label">Comparison Year (Previous Year Column):</div>
          <div className="exp-compare-row">
            <button className={`exp-compare-btn ${compareFY === "auto" ? "active" : ""}`}
              onClick={() => setCompareFY("auto")}>
              Auto ({autoPrevFY() || "N/A"})
            </button>
            <button className={`exp-compare-btn ${compareFY === "none" ? "active" : ""}`}
              onClick={() => setCompareFY("none")}>
              None
            </button>
            {FY_LIST.filter(fy => fy !== exportFY).map(fy => (
              <button key={fy}
                className={`exp-compare-btn ${compareFY === fy ? "active" : ""} ${hasData(fy) ? "has-data" : ""}`}
                onClick={() => setCompareFY(fy)}>
                {fy}{hasData(fy) ? " ✓" : ""}
              </button>
            ))}
          </div>
          <div className="exp-compare-note">
            {compareFY === "none" ? "No comparison year — previous year column will be blank"
              : compareFY === "auto" ? `Auto: will use ${autoPrevFY() || "no previous year"}`
              : `Selected: FY ${compareFY}${hasData(compareFY) ? " ✓ data available" : " ⚠ no data"}`}
          </div>
        </div>

        <div className="exp-sheets-info">
          <div className="exp-label">Output Sheets:</div>
          <div className="exp-sheets-list">
            <span className="exp-sheet-tag">📋 BS</span>
            <span className="exp-sheet-tag">📊 PL</span>
            <span className="exp-sheet-tag">📉 DEP</span>
            <span className="exp-sheet-tag">📝 WORKING</span>
          </div>
          <div className="exp-format-note">
            Format: Times New Roman · Indian Number System · ASKA Signature
          </div>
        </div>

        {status === "idle" && (
          <button
            className={`exp-btn-generate ${!hasData(exportFY) ? "disabled" : ""}`}
            onClick={handleExport}
            disabled={!hasData(exportFY)}
          >
            {hasData(exportFY)
              ? `⬇️ Generate Excel — FY ${exportFY}${getCompareFY() ? " vs " + getCompareFY() : ""}`
              : `No data for FY ${exportFY}`}
          </button>
        )}

        {status === "generating" && (
          <div className="exp-generating">
            <div className="exp-spinner" />
            <span>Generating Excel... Please wait</span>
          </div>
        )}

        {status === "done" && (
          <div className="exp-done">
            <div className="exp-done-icon">✅</div>
            <div className="exp-done-text">Download started!</div>
            <div className="exp-done-file">{fileName}</div>
            <div className="exp-done-actions">
              <button className="exp-btn-again" onClick={() => setStatus("idle")}>
                Export Another Year
              </button>
              <button className="exp-btn-close" onClick={onClose}>Close</button>
            </div>
          </div>
        )}

        {status === "error" && (
          <div className="exp-error">
            <div>❌ Export failed: {errMsg}</div>
            <button className="exp-btn-again" onClick={() => setStatus("idle")}>Try Again</button>
          </div>
        )}
      </div>

      <style>{EXPORT_CSS}</style>
    </div>
  );
}

const EXPORT_CSS = `
  .exp-overlay{position:fixed;inset:0;background:#000c;z-index:600;display:flex;align-items:center;justify-content:center;}
  .exp-modal{background:#161b22;border:1px solid #30363d;border-radius:16px;padding:28px;width:90%;max-width:520px;font-family:'Sora',sans-serif;}
  .exp-header{display:flex;justify-content:space-between;align-items:center;margin-bottom:20px;}
  .exp-header span{font-size:16px;font-weight:700;color:#e6edf3;}
  .exp-close{background:transparent;border:none;color:#8b949e;cursor:pointer;font-size:18px;line-height:1;}
  .exp-client-info{background:#0d1117;border-radius:8px;padding:12px 16px;margin-bottom:18px;}
  .exp-client-name{font-size:14px;font-weight:700;color:#e6edf3;}
  .exp-client-pan{font-size:11px;color:#8b949e;margin-top:3px;font-family:'DM Mono',monospace;}
  .exp-label{font-size:11px;font-weight:600;color:#8b949e;text-transform:uppercase;letter-spacing:.8px;margin-bottom:10px;}
  .exp-fy-section{margin-bottom:18px;}
  .exp-fy-grid{display:grid;grid-template-columns:repeat(4,1fr);gap:6px;}
  .exp-fy-btn{background:#21262d;border:1px solid #30363d;border-radius:7px;padding:8px 4px;cursor:pointer;text-align:center;transition:all .15s;display:flex;flex-direction:column;gap:3px;}
  .exp-fy-btn.active{background:#f0c04022;border-color:#f0c040;}
  .exp-fy-btn.has-data{border-color:#2ecc7144;}
  .exp-fy-btn.no-data{opacity:.5;}
  .exp-fy-label{font-size:11px;font-weight:600;color:#e6edf3;font-family:'DM Mono',monospace;}
  .exp-fy-sub{font-size:9px;color:#2ecc71;}
  .exp-fy-btn.no-data .exp-fy-sub{color:#8b949e;}
  .exp-sheets-info{margin-bottom:20px;}
  .exp-sheets-list{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:8px;}
  .exp-sheet-tag{background:#1f6feb22;color:#1f6feb;font-size:11px;padding:3px 10px;border-radius:20px;font-weight:600;}
  .exp-format-note{font-size:10px;color:#8b949e;font-style:italic;}
  .exp-btn-generate{width:100%;padding:13px;background:linear-gradient(135deg,#238636,#2ea043);border:none;border-radius:8px;color:#fff;font-size:14px;font-weight:700;cursor:pointer;font-family:'Sora',sans-serif;letter-spacing:.3px;}
  .exp-btn-generate:hover{opacity:.9;}
  .exp-btn-generate.disabled{background:#30363d;color:#8b949e;cursor:not-allowed;}
  .exp-generating{display:flex;align-items:center;gap:12px;padding:16px;background:#0d1117;border-radius:8px;color:#c9d1d9;}
  .exp-spinner{width:20px;height:20px;border:2px solid #30363d;border-top-color:#f0c040;border-radius:50%;animation:spin .8s linear infinite;flex-shrink:0;}
  @keyframes spin{to{transform:rotate(360deg);}}
  .exp-done{text-align:center;padding:10px 0;}
  .exp-done-icon{font-size:40px;margin-bottom:8px;}
  .exp-done-text{font-size:15px;font-weight:700;color:#2ecc71;margin-bottom:4px;}
  .exp-done-file{font-size:11px;color:#8b949e;font-family:'DM Mono',monospace;margin-bottom:16px;}
  .exp-done-actions{display:flex;gap:10px;justify-content:center;}
  .exp-btn-again{background:#21262d;border:1px solid #30363d;color:#c9d1d9;padding:8px 18px;border-radius:7px;cursor:pointer;font-size:12px;}
  .exp-btn-close{background:#238636;border:none;color:#fff;padding:8px 18px;border-radius:7px;cursor:pointer;font-size:12px;font-weight:600;}
  .exp-error{background:#3a1a1a;border:1px solid #e74c3c44;border-radius:8px;padding:16px;color:#e74c3c;font-size:13px;}
  .exp-btn-again{margin-top:10px;}
  .exp-compare-row{display:flex;gap:6px;flex-wrap:wrap;margin-bottom:8px;}
  .exp-compare-btn{background:#21262d;border:1px solid #30363d;color:#8b949e;padding:5px 10px;border-radius:6px;cursor:pointer;font-size:11px;font-family:'Sora',sans-serif;transition:all .15s;white-space:nowrap;}
  .exp-compare-btn:hover{border-color:#4f7cff;color:#4f7cff;}
  .exp-compare-btn.active{background:#4f7cff22;border-color:#4f7cff;color:#4f7cff;font-weight:600;}
  .exp-compare-btn.has-data{border-color:#2ecc7144;}
  .exp-compare-note{font-size:10px;color:#8b949e;font-style:italic;margin-top:4px;}
`;


export default function App() {
  const [db, setDB] = useState(loadDB);
  const [view, setView] = useState("home");
  const [selClient, setSelClient] = useState(null);
  const [selFY, setSelFY] = useState(CURRENT_FY);
  const [tab, setTab] = useState("pl");
  const [showForm, setShowForm] = useState(false);
  const [editEnt, setEditEnt] = useState(null);
  const [search, setSearch] = useState("");
  const [dirty, setDirty] = useState(false);
  const [showExportMenu, setShowExportMenu] = useState(false);
  const [showExportModal, setShowExportModal] = useState(false);
  const [showYearModal, setShowYearModal] = useState(false);
  const [pendingClient, setPendingClient] = useState(null);
  const [changingFY, setChangingFY] = useState(false);

  const persist = useCallback(newDB => { saveDB(newDB); setDB(newDB); }, []);

  const getYD = (client, fy) => {
    if (client.yearData?.[fy]) return client.yearData[fy];
    const idx = FY_LIST.indexOf(fy);
    if (idx > 0) { const prev = client.yearData?.[FY_LIST[idx - 1]]; if (prev) return carryForward(prev, fy); }
    return blankYearData(fy);
  };

  const yd = selClient ? getYD(selClient, selFY) : null;

  const updYD = (field, val) => {
    if (!selClient) return;
    const newYD = { ...(yd || blankYearData(selFY)), [field]: val };
    const nc = { ...selClient, yearData: { ...(selClient.yearData || {}), [selFY]: newYD } };
    setSelClient(nc);
    setDirty(true);
  };

  const save = () => {
    if (!selClient) return;
    persist({ ...db, clients: db.clients.map(c => c.id === selClient.id ? selClient : c) });
    setDirty(false);
  };

  // Open client → show year selector first
  const openClient = (client) => {
    if (dirty && !window.confirm("Unsaved changes. Discard?")) return;
    setPendingClient(client);
    setShowYearModal(true);
  };

  const onYearSelected = (fy) => {
    setSelClient(pendingClient);
    setSelFY(fy);
    setTab("pl");
    setDirty(false);
    setShowYearModal(false);
    setPendingClient(null);
    setView("client");
  };

  // Change FY within client
  const handleFYChange = (fy) => {
    if (dirty && !window.confirm("Unsaved changes. Switch year?")) return;
    if (fy === selFY) return;
    setSelFY(fy);
    setDirty(false);
  };

  const handleSaveEnt = (form) => {
    const exists = db.clients.find(c => c.id === form.id);
    const nc = exists ? db.clients.map(c => c.id === form.id ? { ...c, ...form } : c) : [...db.clients, { ...form, yearData: {} }];
    persist({ ...db, clients: nc });
    setShowForm(false); setEditEnt(null);
  };

  const del = (id) => {
    if (!window.confirm("Delete client permanently?")) return;
    persist({ ...db, clients: db.clients.filter(c => c.id !== id) });
    if (selClient?.id === id) { setSelClient(null); setView("home"); }
  };

  const filtered = db.clients.filter(c =>
    c.name?.toLowerCase().includes(search.toLowerCase()) ||
    c.code?.toLowerCase().includes(search.toLowerCase()) ||
    c.pan?.toLowerCase().includes(search.toLowerCase())
  );

  return (
    <div className="app">
      <style>{CSS}</style>

      {/* TOPBAR */}
      <div className="topbar">
        <div className="topbar-left" onClick={() => { if (!dirty || window.confirm("Unsaved changes?")) { setView("home"); setDirty(false); } }}>
          <span className="logo">ASKA</span>
          <span className="logo-sub">Accounting Suite</span>
        </div>
        {view === "client" && selClient && (
          <div className="topbar-center">
            <span className="client-name-top">{selClient.name}</span>
            <span className="ent-badge">{selClient.entityType}</span>
            <span className="pan-badge">{selClient.pan}</span>
            {/* FY tabs — click existing or switch */}
            <div className="fy-tabs">
              {FY_LIST.map(fy => {
                const hasDat = !!(selClient.yearData?.[fy]);
                return (
                  <button key={fy} className={`fy-tab ${selFY === fy ? "active" : ""} ${hasDat ? "has-data" : ""}`} onClick={() => handleFYChange(fy)}>
                    {fy}{hasDat ? " ✓" : ""}
                  </button>
                );
              })}
            </div>
          </div>
        )}
        <div className="topbar-right">
          {view === "client" && (
            <>{dirty && <span className="unsaved-badge">Unsaved</span>}
              <button className="btn-save-top" onClick={save}>💾 Save</button></>
          )}
          <button className="btn-output-top" onClick={() => setShowExportModal(true)}>📊 Export Excel</button>
          <button className="btn-new-client" onClick={() => { setEditEnt(null); setShowForm(true); }}>+ New Client</button>
        </div>
      </div>

      {/* HOME */}
      {view === "home" && (
        <div className="home-view">
          <div className="home-header">
            <div><div className="home-title">Client Manager</div><div className="home-sub">M/s ASKA & Associates — Chartered Accountants</div></div>
            <input className="search-input" placeholder="Search name / code / PAN..." value={search} onChange={e => setSearch(e.target.value)} />
          </div>
          <div className="formula-hint-bar">
            💡 <strong>Formula Tip:</strong> Kisi bhi amount field mein type karo: <code>=100+50</code>, <code>=5000*18%</code>, <code>=10000-2500</code>, <code>=50000/4</code> — Enter dabaate hi calculate ho jaayega!
          </div>
          {filtered.length === 0
            ? <div className="empty-state"><div className="empty-icon">📂</div><div>No clients found. Add a new client to begin.</div></div>
            : <div className="client-grid">{filtered.map(c => (
              <div key={c.id} className="client-card" onClick={() => openClient(c)}>
                <div className="client-card-header">
                  <span className="client-card-code">{c.code}</span>
                  <span className="ent-badge sm">{c.entityType}</span>
                </div>
                <div className="client-card-name">{c.name}</div>
                <div className="client-card-pan">{c.pan}</div>
                {c.propName && <div className="client-card-prop">Prop: {c.propName}</div>}
                <div className="client-card-footer">
                  <span>{Object.keys(c.yearData || {}).length} year(s) of data</span>
                  <div style={{ display: "flex", gap: 6 }}>
                    <button className="btn-edit-card" onClick={e => { e.stopPropagation(); setEditEnt(c); setShowForm(true); }}>✏️</button>
                    <button className="btn-del-card" onClick={e => { e.stopPropagation(); del(c.id); }}>🗑️</button>
                  </div>
                </div>
              </div>
            ))}</div>
          }
        </div>
      )}

      {/* CLIENT VIEW */}
      {view === "client" && selClient && yd && (
        <div className="client-view">
          <div className="tab-bar">
            <button className={`tab-btn ${tab === "pl" ? "active" : ""}`} onClick={() => setTab("pl")}>📊 P&L + Taxable Income</button>
            <button className={`tab-btn ${tab === "dep" ? "active" : ""}`} onClick={() => setTab("dep")}>📉 Depreciation Chart</button>
            <button className={`tab-btn ${tab === "bs" ? "active" : ""}`} onClick={() => setTab("bs")}>⚖️ Balance Sheet</button>
          </div>
          <div className="tab-content">
            {tab === "pl" && <PLEditor pl={yd.pl} dep={yd.dep} taxComp={yd.taxComp || { disallowedExpenses: [], otherAdditions: [], otherDeductions: [], advanceTaxPaid: "", tdsTcsPaid: "", selfAssessmentTax: "" }} entityType={selClient.entityType} onPLChange={val => updYD("pl", val)} onTaxChange={val => updYD("taxComp", val)} />}
            {tab === "dep" && <DepChart dep={yd.dep} onChange={val => updYD("dep", val)} />}
            {tab === "bs" && <BSEditor bs={yd.bs} pl={yd.pl} dep={yd.dep} entityType={selClient.entityType} entity={selClient} onChange={val => updYD("bs", val)} />}
          </div>
        </div>
      )}

      {/* MODALS */}
      {showForm && <EntityForm entity={editEnt} onSave={handleSaveEnt} onCancel={() => { setShowForm(false); setEditEnt(null); }} />}
      {showYearModal && pendingClient && <YearSelectorModal client={pendingClient} onSelect={onYearSelected} onCancel={() => { setShowYearModal(false); setPendingClient(null); }} />}
      {showExportModal && <ExportModal client={selClient} selectedFY={selFY} onClose={() => setShowExportModal(false)} />}
    </div>
  );
}

// ─── CSS ───────────────────────────────────────────────────────────────────────

const CSS = `
@import url('https://fonts.googleapis.com/css2?family=DM+Mono:wght@300;400;500&family=Sora:wght@300;400;500;600;700&display=swap');
*{box-sizing:border-box;margin:0;padding:0;}
.app{font-family:'Sora',sans-serif;background:#0d1117;color:#c9d1d9;min-height:100vh;font-size:13px;}

/* TOPBAR */
.topbar{background:#161b22;border-bottom:1px solid #30363d;padding:0 20px;height:52px;display:flex;align-items:center;gap:14px;position:sticky;top:0;z-index:100;}
.topbar-left{display:flex;align-items:center;gap:8px;cursor:pointer;flex-shrink:0;}
.logo{font-size:18px;font-weight:700;color:#f0c040;letter-spacing:2px;}
.logo-sub{font-size:10px;color:#8b949e;letter-spacing:1px;text-transform:uppercase;}
.topbar-center{display:flex;align-items:center;gap:8px;flex:1;overflow:hidden;flex-wrap:wrap;}
.client-name-top{font-weight:600;color:#e6edf3;font-size:14px;white-space:nowrap;}
.ent-badge{background:#4f7cff22;color:#4f7cff;font-size:10px;padding:2px 7px;border-radius:4px;font-weight:600;white-space:nowrap;}
.ent-badge.sm{font-size:9px;padding:1px 5px;}
.pan-badge{background:#21262d;color:#8b949e;font-size:10px;padding:2px 7px;border-radius:4px;font-family:'DM Mono',monospace;}
.fy-tabs{display:flex;gap:2px;flex-wrap:wrap;}
.fy-tab{background:transparent;border:1px solid #30363d;color:#8b949e;padding:3px 7px;border-radius:4px;cursor:pointer;font-size:10px;font-family:'DM Mono',monospace;transition:all .15s;white-space:nowrap;}
.fy-tab:hover{background:#21262d;color:#c9d1d9;}
.fy-tab.active{background:#f0c040;color:#0d1117;border-color:#f0c040;font-weight:700;}
.fy-tab.has-data{border-color:#2ecc7155;}
.topbar-right{display:flex;align-items:center;gap:8px;margin-left:auto;flex-shrink:0;}
.unsaved-badge{background:#e74c3c22;color:#e74c3c;font-size:10px;padding:2px 8px;border-radius:10px;border:1px solid #e74c3c44;}
.btn-save-top,.btn-output-top,.btn-new-client{padding:6px 12px;border-radius:6px;cursor:pointer;font-size:12px;font-weight:600;border:none;white-space:nowrap;}
.btn-save-top{background:#238636;color:#fff;} .btn-save-top:hover{background:#2ea043;}
.btn-output-top{background:#1f6feb;color:#fff;} .btn-output-top:hover{background:#388bfd;}
.btn-new-client{background:#f0c040;color:#0d1117;} .btn-new-client:hover{background:#f8d060;}
.output-menu{position:absolute;top:36px;right:0;background:#21262d;border:1px solid #30363d;border-radius:8px;overflow:hidden;z-index:200;min-width:180px;}
.output-menu button{display:block;width:100%;text-align:left;padding:10px 16px;background:transparent;border:none;color:#c9d1d9;cursor:pointer;font-size:13px;}
.output-menu button:hover{background:#30363d;}

/* FORMULA HINT */
.formula-hint-bar{background:#1f6feb11;border:1px solid #1f6feb33;border-radius:8px;padding:10px 16px;margin-bottom:18px;font-size:12px;color:#8b949e;line-height:1.6;}
.formula-hint-bar strong{color:#e6edf3;}
.formula-hint-bar code{background:#21262d;color:#f0c040;padding:1px 6px;border-radius:4px;font-family:'DM Mono',monospace;font-size:11px;}

/* FORMULA INPUT */
.finput-wrap{position:relative;display:inline-flex;flex-direction:column;}
.finput{background:#0d1117;border:1px solid #30363d;color:#c9d1d9;padding:5px 8px;border-radius:5px;font-size:12px;width:130px;text-align:right;font-family:'DM Mono',monospace;outline:none;transition:border-color .15s;}
.finput:focus{border-color:#f0c040;}
.finput.formula-mode{border-color:#4f7cff;background:#0d1117ee;color:#4f7cff;}
.formula-preview{position:absolute;top:100%;right:0;background:#1f6feb;color:#fff;font-size:10px;padding:2px 8px;border-radius:0 0 4px 4px;white-space:nowrap;font-family:'DM Mono',monospace;z-index:10;}

/* HOME */
.home-view{padding:24px;max-width:1200px;margin:0 auto;}
.home-header{display:flex;align-items:flex-start;justify-content:space-between;margin-bottom:16px;gap:16px;flex-wrap:wrap;}
.home-title{font-size:22px;font-weight:700;color:#e6edf3;}
.home-sub{font-size:12px;color:#8b949e;margin-top:2px;}
.search-input{background:#161b22;border:1px solid #30363d;color:#c9d1d9;padding:8px 14px;border-radius:8px;font-size:13px;width:280px;outline:none;}
.search-input:focus{border-color:#f0c040;}
.empty-state{text-align:center;padding:80px 20px;color:#8b949e;}
.empty-icon{font-size:48px;margin-bottom:12px;}
.client-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(260px,1fr));gap:16px;}
.client-card{background:#161b22;border:1px solid #30363d;border-radius:10px;padding:16px;cursor:pointer;transition:all .15s;}
.client-card:hover{border-color:#f0c04066;transform:translateY(-1px);box-shadow:0 4px 16px #0008;}
.client-card-header{display:flex;justify-content:space-between;align-items:center;margin-bottom:8px;}
.client-card-code{font-family:'DM Mono',monospace;font-size:11px;background:#21262d;padding:2px 8px;border-radius:4px;color:#8b949e;}
.client-card-name{font-size:15px;font-weight:600;color:#e6edf3;margin-bottom:4px;}
.client-card-pan{font-family:'DM Mono',monospace;font-size:11px;color:#8b949e;}
.client-card-prop{font-size:11px;color:#8b949e;}
.client-card-footer{display:flex;justify-content:space-between;align-items:center;margin-top:12px;padding-top:10px;border-top:1px solid #21262d;font-size:11px;color:#8b949e;}
.btn-edit-card,.btn-del-card{background:transparent;border:none;cursor:pointer;font-size:13px;padding:2px 4px;border-radius:4px;}
.btn-del-card:hover{background:#e74c3c22;}

/* YEAR SELECTOR */
.fy-grid{display:grid;grid-template-columns:repeat(4,1fr);gap:8px;}
.fy-big-btn{background:#21262d;border:1px solid #30363d;border-radius:8px;padding:12px 8px;cursor:pointer;text-align:center;transition:all .15s;display:flex;flex-direction:column;align-items:center;gap:4px;}
.fy-big-btn:hover{border-color:#f0c04066;}
.fy-big-btn.active{background:#f0c04022;border-color:#f0c040;}
.fy-big-btn.has-data{border-color:#2ecc7155;}
.fy-big-label{font-size:13px;font-weight:600;color:#e6edf3;font-family:'DM Mono',monospace;}
.fy-data-dot{font-size:10px;color:#2ecc71;font-weight:600;}
.fy-new-dot{font-size:10px;color:#8b949e;}

/* CLIENT VIEW */
.client-view{display:flex;flex-direction:column;height:calc(100vh - 52px);}
.tab-bar{background:#161b22;border-bottom:1px solid #30363d;padding:0 20px;display:flex;gap:4px;}
.tab-btn{background:transparent;border:none;color:#8b949e;padding:12px 16px;cursor:pointer;font-size:13px;font-weight:500;border-bottom:2px solid transparent;transition:all .15s;}
.tab-btn:hover{color:#c9d1d9;}
.tab-btn.active{color:#f0c040;border-bottom-color:#f0c040;font-weight:600;}
.tab-content{flex:1;overflow-y:auto;padding:20px 24px;max-width:1300px;width:100%;margin:0 auto;}

/* SECTIONS */
.section{background:#161b22;border:1px solid #30363d;border-radius:10px;padding:16px;margin-bottom:14px;}
.section-header{font-size:13px;font-weight:600;color:#e6edf3;margin-bottom:12px;display:flex;justify-content:space-between;align-items:center;border-bottom:1px solid #21262d;padding-bottom:8px;}
.sec-badge{font-size:11px;padding:2px 10px;border-radius:10px;background:#30363d;color:#c9d1d9;font-family:'DM Mono',monospace;}
.sub-section{margin-top:14px;}
.sub-header{font-size:11px;font-weight:600;color:#8b949e;text-transform:uppercase;letter-spacing:.8px;margin-bottom:8px;}
.green-text{color:#2ecc71!important;} .red-text{color:#e74c3c!important;} .mt8{margin-top:8px;}

/* REVENUE */
.rev-box{background:#0d1117;border:1px solid #21262d;border-radius:8px;padding:14px;margin-bottom:12px;}
.rev-header{display:flex;justify-content:space-between;align-items:center;margin-bottom:10px;}
.rev-title{font-size:13px;font-weight:600;color:#e6edf3;}
.rev-total{font-family:'DM Mono',monospace;font-size:13px;color:#f0c040;font-weight:600;}
.rcm-total-badge{font-family:'DM Mono',monospace;font-size:11px;background:#e67e2222;color:#e67e22;padding:2px 8px;border-radius:6px;border:1px solid #e67e2244;}
.rev-col-headers{display:flex;align-items:center;gap:8px;margin-bottom:6px;padding:0 4px;font-size:10px;color:#8b949e;text-transform:uppercase;letter-spacing:.5px;}
.rev-row{display:flex;align-items:center;gap:8px;margin-bottom:7px;}
.rev-name-input{flex:1;background:#161b22;border:1px solid #30363d;color:#c9d1d9;padding:6px 10px;border-radius:5px;font-size:12px;outline:none;}
.rev-name-input:focus{border-color:#4f7cff;}
.rcm-toggle{padding:4px 10px;border-radius:5px;cursor:pointer;font-size:11px;font-weight:600;border:1px solid #30363d;background:#21262d;color:#8b949e;white-space:nowrap;width:80px;}
.rcm-toggle.active{background:#e67e2222;color:#e67e22;border-color:#e67e2266;}
.rcm-info-bar{margin-top:10px;background:#e67e2211;border:1px solid #e67e2244;border-radius:6px;padding:8px 12px;display:flex;gap:12px;align-items:center;flex-wrap:wrap;}
.rcm-info-bar span{font-size:11px;color:#e67e22;}
.rcm-note{color:#8b949e!important;font-size:10px!important;}

/* CLOSING STOCK */
.closing-stock-box{background:#0d1117;border:1px solid #21262d;border-radius:8px;padding:12px;margin-bottom:12px;}
.closing-stock-header{display:flex;justify-content:space-between;align-items:center;margin-bottom:10px;}
.mode-toggle{padding:4px 10px;border-radius:5px;cursor:pointer;font-size:11px;font-weight:600;border:1px solid #30363d;background:#21262d;color:#8b949e;white-space:nowrap;}
.mode-toggle.active{background:#4f7cff22;color:#4f7cff;border-color:#4f7cff55;}

/* PARTY BIFURCATION */
.party-bif-box{background:#0d1117;border:1px solid #21262d;border-radius:8px;padding:12px;}
.party-bif-header{display:flex;justify-content:space-between;align-items:center;margin-bottom:10px;}
.party-bif-label{font-size:12px;color:#8b949e;}
.party-bif-total{font-family:'DM Mono',monospace;font-size:12px;color:#f0c040;}

/* INPUTS */
.exp-name-input{background:#0d1117;border:1px solid #30363d;color:#c9d1d9;padding:5px 10px;border-radius:5px;font-size:12px;flex:1;outline:none;}
.exp-name-input:focus{border-color:#4f7cff;}
.dep-name-input{background:#0d1117;border:1px solid #30363d;color:#c9d1d9;padding:4px 8px;border-radius:4px;font-size:12px;width:140px;outline:none;}
.dep-rate-input{background:#0d1117;border:1px solid #30363d;color:#c9d1d9;padding:4px;border-radius:4px;font-size:12px;width:38px;text-align:center;outline:none;}
.upper{text-transform:uppercase;}

/* ROWS */
.expense-row{display:flex;align-items:center;gap:8px;margin-bottom:6px;}
.dep-label{color:#8b949e;font-size:12px;}
.dep-auto-val{font-family:'DM Mono',monospace;color:#f0c040;font-size:12px;width:130px;text-align:right;}
.btn-remove-sm{background:transparent;border:none;color:#e74c3c;cursor:pointer;font-size:12px;padding:2px 6px;border-radius:4px;flex-shrink:0;}
.btn-remove-sm:hover{background:#e74c3c22;}
.btn-add-sm{background:transparent;border:1px solid #30363d;color:#8b949e;padding:4px 10px;border-radius:5px;cursor:pointer;font-size:11px;margin-top:6px;margin-right:6px;}
.btn-add-sm:hover{border-color:#4f7cff;color:#4f7cff;}
.btn-add-sm.gst:hover{border-color:#f0c040;color:#f0c040;}
.btn-add-sm.direct:hover{border-color:#2ecc71;color:#2ecc71;}
.btn-add-asset{background:#21262d;border:1px dashed #30363d;color:#8b949e;padding:8px 16px;border-radius:6px;cursor:pointer;font-size:12px;width:100%;margin-top:10px;}
.btn-add-asset:hover{border-color:#f0c040;color:#f0c040;}

/* BIFURCATION */
.bifur-box{background:#0d1117;border:1px solid #21262d;border-radius:8px;padding:12px;margin-bottom:12px;}
.bifur-header{display:flex;justify-content:space-between;align-items:center;margin-bottom:10px;}
.bifur-title{font-size:12px;font-weight:600;color:#c9d1d9;}
.bifur-total{font-family:'DM Mono',monospace;font-size:12px;color:#f0c040;}
.bifur-empty{color:#8b949e;font-size:12px;font-style:italic;padding:6px 0;}
.bifur-row{display:flex;align-items:center;gap:8px;margin-bottom:6px;}
.bifur-label-input{flex:1;background:#161b22;border:1px solid #30363d;color:#c9d1d9;padding:5px 10px;border-radius:5px;font-size:12px;outline:none;}
.bifur-select{background:#161b22;border:1px solid #30363d;color:#c9d1d9;padding:5px 8px;border-radius:5px;font-size:12px;outline:none;}
.bifur-type-badge{font-size:10px;padding:2px 8px;border-radius:10px;background:#4f7cff22;color:#4f7cff;font-weight:600;white-space:nowrap;}
.bifur-type-badge.direct{background:#2ecc7122;color:#2ecc71;}
.bifur-actions{margin-top:6px;}

/* COGS */
.cogs-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(200px,1fr));gap:12px;margin-bottom:14px;}
.cogs-item{display:flex;flex-direction:column;gap:4px;}
.cogs-item label{font-size:11px;color:#8b949e;}
.cogs-note{font-size:10px;color:#4f7cff;}
.tax-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(180px,1fr));gap:12px;}
.tax-grid label,.cogs-item label,.loan-grid label,.sig-grid label{display:block;font-size:11px;color:#8b949e;margin-bottom:4px;}

/* LOANS */
.loan-type-header{display:flex;justify-content:space-between;align-items:center;padding:6px 10px;border-radius:6px;margin-bottom:8px;font-size:12px;font-weight:600;}
.loan-type-header.secured{background:#e74c3c11;color:#e74c3c;border:1px solid #e74c3c33;}
.loan-type-header.unsecured{background:#f0c04011;color:#f0c040;border:1px solid #f0c04033;}
.loan-type-total{font-family:'DM Mono',monospace;font-size:11px;}
.loan-box{background:#0d1117;border:1px solid #21262d;border-radius:8px;padding:10px;margin-bottom:8px;}
.loan-row{display:flex;gap:8px;margin-bottom:8px;align-items:center;}
.loan-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(140px,1fr));gap:8px;}

/* PL SUMMARY */
.pl-summary-box{background:#0d1117;border:1px solid #30363d;border-radius:10px;padding:16px;margin-bottom:14px;}
.pl-sum-title{font-size:13px;font-weight:700;color:#e6edf3;margin-bottom:12px;border-bottom:1px solid #21262d;padding-bottom:8px;}
.pl-sum-grid{display:grid;grid-template-columns:1fr auto;gap:6px 20px;align-items:center;}
.pl-sum-grid .green{color:#2ecc71;font-family:'DM Mono',monospace;font-size:12px;text-align:right;}
.pl-sum-grid .red{color:#e74c3c;font-family:'DM Mono',monospace;font-size:12px;text-align:right;}
.pl-sum-grid .bold{font-weight:700;}
.dep-total-badge{font-size:11px;padding:2px 10px;border-radius:10px;background:#f0c04022;color:#f0c040;font-family:'DM Mono',monospace;}

/* TAXABLE INCOME */
.taxcomp-wrap{background:#0d1117;border:2px solid #f0c04033;border-radius:12px;overflow:hidden;margin-bottom:16px;}
.taxcomp-header{background:#161b22;padding:14px 18px;display:flex;justify-content:space-between;align-items:center;border-bottom:1px solid #30363d;}
.taxcomp-title{font-size:14px;font-weight:700;color:#f0c040;}
.taxcomp-year{font-size:11px;color:#8b949e;}
.taxcomp-table{}
.tc-row{display:flex;justify-content:space-between;align-items:center;padding:9px 18px;border-bottom:1px solid #21262d;}
.tc-row.base{background:#161b22;}
.tc-row.sub{padding-left:32px;}
.tc-row.editable{padding:5px 18px 5px 32px;}
.tc-row.total-row{background:#1a2a3a;padding:12px 18px;}
.tc-row.final-row{padding:14px 18px;}
.tc-row.final-row.payable{background:#3a1a1a;}
.tc-row.final-row.refund{background:#1a3a2a;}
.tc-row.rcm-line{background:#1a1a0d;}
.tc-label{font-size:12px;color:#c9d1d9;flex:1;}
.tc-label.bold{font-weight:700;font-size:13px;}
.tc-amt{font-family:'DM Mono',monospace;font-size:12px;color:#c9d1d9;}
.tc-amt.green{color:#2ecc71;} .tc-amt.red{color:#e74c3c;} .tc-amt.amber{color:#e67e22;}
.tc-amt.bold{font-size:14px;font-weight:700;}
.tc-flag{font-size:9px;padding:2px 6px;border-radius:4px;margin-left:8px;font-weight:700;background:#30363d;color:#8b949e;}
.tc-section-head{padding:7px 18px;font-size:10px;font-weight:700;letter-spacing:1px;text-transform:uppercase;}
.tc-section-head.add{background:#2ecc7111;color:#2ecc71;}
.tc-section-head.ded{background:#e74c3c11;color:#e74c3c;}
.tc-section-head.tax{background:#f0c04011;color:#f0c040;}
.tc-divider{height:1px;background:#30363d;}
.tc-name-input{flex:1;background:#21262d;border:1px solid #30363d;color:#c9d1d9;padding:5px 10px;border-radius:5px;font-size:12px;outline:none;margin-right:8px;}
.tc-name-input:focus{border-color:#f0c040;}
.tc-add-btn{display:block;width:calc(100% - 36px);margin:4px 18px;background:transparent;border:1px dashed #30363d;color:#8b949e;padding:6px;border-radius:5px;cursor:pointer;font-size:11px;text-align:left;}
.tc-add-btn:hover{border-color:#f0c040;color:#f0c040;}
.rcm-badge-inline{background:#e67e2222;color:#e67e22;font-size:10px;padding:1px 6px;border-radius:4px;font-weight:700;margin-right:6px;}

/* DEP TABLE */
.dep-table-wrap{overflow-x:auto;}
.dep-table{width:100%;border-collapse:collapse;font-size:12px;}
.dep-table th{background:#0d1117;padding:7px 8px;color:#8b949e;font-weight:500;text-align:right;white-space:nowrap;border-bottom:1px solid #30363d;}
.dep-table td{padding:5px 6px;border-bottom:1px solid #21262d;text-align:right;}
.calc-cell{color:#8b949e;font-family:'DM Mono',monospace;}
.dep-highlight{color:#f0c040!important;font-weight:600;}
.closing-wdv{color:#2ecc71!important;font-weight:600;}
.dep-total-row td{background:#0d1117;color:#c9d1d9;padding:8px 10px;}

/* BS */
.bs-balance-bar{display:flex;gap:16px;align-items:center;padding:10px 16px;border:1px solid;border-radius:8px;margin-bottom:16px;font-size:12px;flex-wrap:wrap;font-family:'DM Mono',monospace;}
.bs-two-col{display:grid;grid-template-columns:1fr 1fr;gap:16px;}
@media(max-width:900px){.bs-two-col{grid-template-columns:1fr;}}
.bs-col{display:flex;flex-direction:column;}
.col-header{font-size:12px;font-weight:700;text-align:center;padding:8px;border-radius:6px;margin-bottom:12px;letter-spacing:1px;text-transform:uppercase;}
.col-header.liab{background:#1f6feb22;color:#1f6feb;border:1px solid #1f6feb44;}
.col-header.asset{background:#2ecc7122;color:#2ecc71;border:1px solid #2ecc7144;}
.bs-row{display:flex;align-items:center;justify-content:space-between;margin-bottom:8px;gap:8px;}
.bs-row label{font-size:12px;color:#8b949e;flex:1;}
.closing-cap-display{margin-top:10px;padding:8px 12px;background:#0d1117;border-radius:6px;font-size:13px;color:#e6edf3;text-align:right;border-left:3px solid #f0c040;}
.auto-val{font-family:'DM Mono',monospace;font-size:12px;color:#8b949e;}
.auto-val.green{color:#2ecc71;} .auto-val.amber{color:#e67e22;}
.auto-val-display{font-family:'DM Mono',monospace;font-size:16px;font-weight:700;color:#2ecc71;}
.auto-val-display.green{color:#2ecc71;}
.total-inline{font-size:11px;color:#f0c040;margin-left:8px;font-family:'DM Mono',monospace;}

/* SIGNATURE */
.sig-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(200px,1fr));gap:12px;}
.sig-input{background:#0d1117;border:1px solid #30363d;color:#c9d1d9;padding:7px 10px;border-radius:6px;font-size:12px;width:100%;outline:none;}
.sig-input:focus{border-color:#f0c040;}

/* MODAL */
.modal-overlay{position:fixed;inset:0;background:#000a;z-index:500;display:flex;align-items:center;justify-content:center;}
.modal-box{background:#161b22;border:1px solid #30363d;border-radius:14px;padding:28px;width:90%;max-width:560px;max-height:90vh;overflow-y:auto;}
.modal-header{font-size:17px;font-weight:700;color:#e6edf3;margin-bottom:20px;}
.form-grid{display:grid;grid-template-columns:1fr 1fr;gap:14px;}
.full-width{grid-column:1/-1;}
.form-grid label{display:block;font-size:11px;color:#8b949e;margin-bottom:4px;}
.form-input{background:#0d1117;border:1px solid #30363d;color:#c9d1d9;padding:8px 12px;border-radius:7px;font-size:13px;width:100%;outline:none;resize:vertical;}
.form-input:focus{border-color:#f0c040;}
.modal-actions{display:flex;justify-content:flex-end;gap:10px;margin-top:24px;}
.btn-cancel{background:#21262d;border:1px solid #30363d;color:#c9d1d9;padding:8px 20px;border-radius:7px;cursor:pointer;font-size:13px;}
.btn-save{background:#238636;border:none;color:#fff;padding:8px 24px;border-radius:7px;cursor:pointer;font-size:13px;font-weight:600;}
.btn-save:hover{background:#2ea043;}
.amber{color:#e67e22;}
`;
