import React, { useState, useMemo, useEffect } from "react";
import * as XLSX from "xlsx";
import { BarChart, Bar, XAxis, YAxis, Tooltip, ResponsiveContainer, CartesianGrid, Cell } from "recharts";
import {
  Plus, X, Check, AlertTriangle, ArrowUpCircle, Sunrise, Sunset, Archive,
  Wheat, Minus, ShoppingBasket, LayoutDashboard, ClipboardList, Store,
  Download, Printer, Keyboard, Trophy, Boxes, PackagePlus,
} from "lucide-react";

const PRICES = { dulce: 4, salado: 3 };
const CARD = { background: "#F0E6D2" };
const LABEL = { color: "#8A7860" };
const UNIDADES = ["kg", "g", "lt", "ml", "pza"];

const DEFAULT_BREADS = [
  { name: "Bolillo", tipo: "salado" },
  { name: "Telera", tipo: "salado" },
  { name: "Pan blanco", tipo: "salado" },
  { name: "Concha", tipo: "dulce" },
  { name: "Cuernito", tipo: "dulce" },
  { name: "Dona", tipo: "dulce" },
];

const DEFAULT_INSUMOS = [
  { name: "Harina", unidad: "kg", stock: 50, minimo: 10 },
  { name: "Azúcar", unidad: "kg", stock: 20, minimo: 5 },
  { name: "Levadura", unidad: "kg", stock: 3, minimo: 1 },
  { name: "Huevo", unidad: "pza", stock: 90, minimo: 24 },
  { name: "Mantequilla", unidad: "kg", stock: 8, minimo: 2 },
];

function emptyItem() { return { produccion: "", conteoFinal: "" }; }
function emptyTurno(breads) { const o = {}; breads.forEach((b) => (o[b.name] = emptyItem())); return o; }
function todayLabel() { return new Date().toLocaleDateString("es-MX", { weekday: "long", day: "numeric", month: "long" }); }
function money(n) { return `$${Number(n || 0).toLocaleString("es-MX")}`; }

// ---- Datos de ejemplo: 5 compras de clientes ya registradas y un turno ya cerrado,
// solo para que el dueño vea cómo se ve el reporte. Se pueden borrar con "Reiniciar día".
function buildDemoData() {
  const now = Date.now();
  const demoTickets = [
    { id: now - 5000, turno: 1, cajero: "Cajero 1", time: new Date(now - 5000), items: [{ bread: "Bolillo", qty: 5, price: 3, subtotal: 15 }, { bread: "Concha", qty: 2, price: 4, subtotal: 8 }], total: 23 },
    { id: now - 4000, turno: 1, cajero: "Cajero 1", time: new Date(now - 4000), items: [{ bread: "Bolillo", qty: 10, price: 3, subtotal: 30 }, { bread: "Dona", qty: 3, price: 4, subtotal: 12 }], total: 42 },
    { id: now - 3000, turno: 1, cajero: "Cajero 1", time: new Date(now - 3000), items: [{ bread: "Telera", qty: 8, price: 3, subtotal: 24 }, { bread: "Cuernito", qty: 4, price: 4, subtotal: 16 }], total: 40 },
    { id: now - 2000, turno: 1, cajero: "Cajero 1", time: new Date(now - 2000), items: [{ bread: "Bolillo", qty: 14, price: 3, subtotal: 42 }, { bread: "Concha", qty: 6, price: 4, subtotal: 24 }, { bread: "Pan blanco", qty: 5, price: 3, subtotal: 15 }], total: 81 },
    { id: now - 1000, turno: 1, cajero: "Cajero 1", time: new Date(now - 1000), items: [{ bread: "Bolillo", qty: 8, price: 3, subtotal: 24 }, { bread: "Telera", qty: 10, price: 3, subtotal: 30 }, { bread: "Dona", qty: 5, price: 4, subtotal: 20 }], total: 74 },
  ];
  // Producción del turno 1: Bolillo 40, Concha 25, Cuernito 20, Dona 15, Telera 30, Pan blanco 20
  // Vendido (sumando las 5 compras de arriba): Bolillo 37, Concha 8, Cuernito 4, Dona 8, Telera 18, Pan blanco 5
  const demoItems = [
    { bread: "Bolillo", prod: 40, vendido: 37, esperado: 3, conteo: 3, diff: 0 },
    { bread: "Telera", prod: 30, vendido: 18, esperado: 12, conteo: 12, diff: 0 },
    { bread: "Pan blanco", prod: 20, vendido: 5, esperado: 15, conteo: 16, diff: 1 },
    { bread: "Concha", prod: 25, vendido: 8, esperado: 17, conteo: 15, diff: -2 },
    { bread: "Cuernito", prod: 20, vendido: 4, esperado: 16, conteo: 16, diff: 0 },
    { bread: "Dona", prod: 15, vendido: 8, esperado: 7, conteo: 7, diff: 0 },
  ];
  const demoHistory = [
    { id: now - 100, turno: 1, fecha: todayLabel(), panadero: "Panadero 1", items: demoItems, sinConteo: 0, revenue: 260, consumo: {} },
  ];
  return { demoTickets, demoHistory };
}

export default function InventarioPanaderia() {
  const [tab, setTab] = useState("caja");
  const [breads, setBreads] = useState(DEFAULT_BREADS);
  const [newBread, setNewBread] = useState("");
  const [newBreadTipo, setNewBreadTipo] = useState("dulce");
  const [turno, setTurno] = useState(1);
  const [prod, setProd] = useState({ 1: emptyTurno(DEFAULT_BREADS), 2: emptyTurno(DEFAULT_BREADS) });
  const [tickets, setTickets] = useState(() => buildDemoData().demoTickets);
  const [cart, setCart] = useState({});
  const [history, setHistory] = useState(() => buildDemoData().demoHistory);
  const [closeMsg, setCloseMsg] = useState("");

  const [cajeros, setCajeros] = useState(["Cajero 1"]);
  const [panaderos, setPanaderos] = useState(["Panadero 1"]);
  const [currentCajero, setCurrentCajero] = useState("Cajero 1");
  const [currentPanadero, setCurrentPanadero] = useState("Panadero 1");
  const [newCajero, setNewCajero] = useState("");
  const [newPanadero, setNewPanadero] = useState("");

  // ---- Insumos ----
  const [insumos, setInsumos] = useState(DEFAULT_INSUMOS);
  const [newInsumo, setNewInsumo] = useState({ name: "", unidad: "kg", stock: "", minimo: "" });
  const [recetas, setRecetas] = useState({});
  const [recetaBread, setRecetaBread] = useState(DEFAULT_BREADS[0].name);
  const [recetaRow, setRecetaRow] = useState({ insumo: DEFAULT_INSUMOS[0].name, cantidad: "" });
  const [entrada, setEntrada] = useState({ insumo: DEFAULT_INSUMOS[0].name, cantidad: "" });

  const breadMap = useMemo(() => Object.fromEntries(breads.map((b) => [b.name, b.tipo])), [breads]);

  function vendidoDe(breadName, t = turno) {
    return tickets.filter((tk) => tk.turno === t).reduce((s, tk) => s + (tk.items.find((i) => i.bread === breadName)?.qty || 0), 0);
  }

  function updateProd(bread, field, value) {
    if (value !== "" && !/^\d{0,4}$/.test(value)) return;
    setProd((prev) => ({ ...prev, [turno]: { ...prev[turno], [bread]: { ...prev[turno][bread], [field]: value } } }));
  }

  function setCartQty(bread, qty) { setCart((c) => ({ ...c, [bread]: Math.max(0, qty) })); }
  function bumpCart(bread, n) { setCart((c) => ({ ...c, [bread]: Math.max(0, (c[bread] || 0) + n) })); }

  const cartItems = useMemo(
    () => Object.entries(cart).filter(([, qty]) => qty > 0).map(([bread, qty]) => ({ bread, qty, price: PRICES[breadMap[bread]], subtotal: qty * PRICES[breadMap[bread]] })),
    [cart, breadMap]
  );
  const cartTotal = cartItems.reduce((s, i) => s + i.subtotal, 0);

  function cobrar() {
    if (cartItems.length === 0) return;
    setTickets((t) => [{ id: Date.now(), turno, cajero: currentCajero, time: new Date(), items: cartItems, total: cartTotal }, ...t]);
    setCart({});
  }

  function addBread() {
    const name = newBread.trim();
    if (!name || breads.some((b) => b.name === name)) return;
    setBreads((b) => [...b, { name, tipo: newBreadTipo }]);
    setProd((prev) => ({ 1: { ...prev[1], [name]: emptyItem() }, 2: { ...prev[2], [name]: emptyItem() } }));
    setNewBread("");
  }
  function removeBread(name) {
    setBreads((b) => b.filter((x) => x.name !== name));
    setProd((prev) => { const c = { 1: { ...prev[1] }, 2: { ...prev[2] } }; delete c[1][name]; delete c[2][name]; return c; });
  }

  function addCajero() { const n = newCajero.trim(); if (!n || cajeros.includes(n)) return; setCajeros((c) => [...c, n]); setNewCajero(""); }
  function addPanadero() { const n = newPanadero.trim(); if (!n || panaderos.includes(n)) return; setPanaderos((p) => [...p, n]); setNewPanadero(""); }

  // ---- Insumos: acciones ----
  function addInsumo() {
    const name = newInsumo.name.trim();
    const stock = parseFloat(newInsumo.stock) || 0;
    const minimo = parseFloat(newInsumo.minimo) || 0;
    if (!name || insumos.some((i) => i.name === name)) return;
    setInsumos((list) => [...list, { name, unidad: newInsumo.unidad, stock, minimo }]);
    setNewInsumo({ name: "", unidad: "kg", stock: "", minimo: "" });
  }
  function removeInsumo(name) {
    setInsumos((list) => list.filter((i) => i.name !== name));
    setRecetas((r) => {
      const clone = {};
      Object.entries(r).forEach(([bread, rows]) => (clone[bread] = rows.filter((row) => row.insumo !== name)));
      return clone;
    });
  }
  function registrarEntrada() {
    const qty = parseFloat(entrada.cantidad);
    if (!qty || qty <= 0) return;
    setInsumos((list) => list.map((i) => (i.name === entrada.insumo ? { ...i, stock: i.stock + qty } : i)));
    setEntrada((e) => ({ ...e, cantidad: "" }));
  }
  function addRecetaRow() {
    const qty = parseFloat(recetaRow.cantidad);
    if (!qty || qty <= 0) return;
    setRecetas((r) => {
      const rows = r[recetaBread] || [];
      if (rows.some((x) => x.insumo === recetaRow.insumo)) return r;
      return { ...r, [recetaBread]: [...rows, { insumo: recetaRow.insumo, cantidad: qty }] };
    });
    setRecetaRow((r) => ({ ...r, cantidad: "" }));
  }
  function removeRecetaRow(bread, insumoName) {
    setRecetas((r) => ({ ...r, [bread]: (r[bread] || []).filter((x) => x.insumo !== insumoName) }));
  }

  const rows = useMemo(() => {
    return breads.map((b) => {
      const rec = prod[turno][b.name] || emptyItem();
      const p = rec.produccion === "" ? null : parseInt(rec.produccion, 10);
      const vendido = vendidoDe(b.name);
      const esperado = p !== null ? p - vendido : null;
      const conteo = rec.conteoFinal === "" ? null : parseInt(rec.conteoFinal, 10);
      const diff = esperado !== null && conteo !== null ? conteo - esperado : null;
      return { bread: b.name, tipo: b.tipo, prod: p, vendido, esperado, conteo, diff, raw: rec };
    });
  }, [breads, prod, turno, tickets]);

  const totals = useMemo(() => {
    const totalProd = rows.reduce((s, r) => s + (r.prod || 0), 0);
    const totalVendido = rows.reduce((s, r) => s + r.vendido, 0);
    const withCounts = rows.filter((r) => r.esperado !== null && r.conteo !== null);
    const discrepancias = withCounts.filter((r) => r.diff !== 0).length;
    return { totalProd, totalVendido, discrepancias };
  }, [rows]);

  // consumo estimado de insumos para el turno actual, según lo producido
  function consumoDeTurno(turnoRows) {
    const consumo = {};
    turnoRows.forEach((r) => {
      if (!r.prod) return;
      (recetas[r.bread] || []).forEach((rec) => {
        consumo[rec.insumo] = (consumo[rec.insumo] || 0) + rec.cantidad * r.prod;
      });
    });
    return consumo;
  }

  function closeShift() {
    const items = rows.filter((r) => r.prod !== null || r.vendido > 0 || r.conteo !== null)
      .map((r) => ({ bread: r.bread, prod: r.prod || 0, vendido: r.vendido, esperado: r.esperado ?? 0, conteo: r.conteo, diff: r.diff }));
    if (items.length === 0) {
      setCloseMsg("Registra al menos un pan antes de cerrar el turno.");
      setTimeout(() => setCloseMsg(""), 2500);
      return;
    }
    const sinConteo = items.filter((i) => i.conteo === null).length;
    const revenue = tickets.filter((tk) => tk.turno === turno).reduce((s, tk) => s + tk.total, 0);
    const consumo = consumoDeTurno(rows);
    if (Object.keys(consumo).length > 0) {
      setInsumos((list) => list.map((i) => (consumo[i.name] ? { ...i, stock: Math.max(0, i.stock - consumo[i.name]) } : i)));
    }
    setHistory((h) => [{ id: Date.now(), turno, fecha: todayLabel(), panadero: currentPanadero, items, sinConteo, revenue, consumo }, ...h]);
    setProd((prev) => ({ ...prev, [turno]: emptyTurno(breads) }));
    setCloseMsg(sinConteo > 0 ? `Turno cerrado. ${sinConteo} pan(es) sin conteo físico final.` : "Turno cerrado, historial e insumos actualizados.");
    setTimeout(() => setCloseMsg(""), 3000);
  }

  function reiniciarDia() {
    setTickets([]); setHistory([]); setProd({ 1: emptyTurno(breads), 2: emptyTurno(breads) }); setCart({});
  }

  const topBreads = useMemo(() => {
    const m = {};
    tickets.forEach((tk) => tk.items.forEach((i) => (m[i.bread] = (m[i.bread] || 0) + i.qty)));
    return Object.entries(m).sort((a, b) => b[1] - a[1]).slice(0, 5).map(([name]) => name);
  }, [tickets]);
  const shortcutFallback = breads.slice(0, 5).map((b) => b.name);
  const shortcuts = topBreads.length > 0 ? topBreads : shortcutFallback;

  useEffect(() => {
    function onKey(e) {
      if (tab !== "caja") return;
      const tagName = document.activeElement?.tagName;
      if (tagName === "INPUT" || tagName === "SELECT" || tagName === "TEXTAREA") return;
      const idx = parseInt(e.key, 10) - 1;
      if (idx >= 0 && idx < shortcuts.length) bumpCart(shortcuts[idx], 1);
    }
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [tab, shortcuts]);

  const revenueTotal = tickets.reduce((s, t) => s + t.total, 0);
  const revenueT1 = tickets.filter((t) => t.turno === 1).reduce((s, t) => s + t.total, 0);
  const revenueT2 = tickets.filter((t) => t.turno === 2).reduce((s, t) => s + t.total, 0);
  const revenueDulce = tickets.reduce((s, t) => s + t.items.filter((i) => breadMap[i.bread] === "dulce").reduce((a, i) => a + i.subtotal, 0), 0);
  const revenueSalado = tickets.reduce((s, t) => s + t.items.filter((i) => breadMap[i.bread] === "salado").reduce((a, i) => a + i.subtotal, 0), 0);

  const ventasPorPan = useMemo(() => {
    const m = {};
    tickets.forEach((tk) => tk.items.forEach((i) => (m[i.bread] = (m[i.bread] || 0) + i.subtotal)));
    return Object.entries(m).sort((a, b) => b[1] - a[1]);
  }, [tickets]);

  const rankingCajeros = useMemo(() => {
    const m = {};
    tickets.forEach((t) => { if (!m[t.cajero]) m[t.cajero] = { nombre: t.cajero, total: 0, clientes: 0 }; m[t.cajero].total += t.total; m[t.cajero].clientes += 1; });
    return Object.values(m).sort((a, b) => b.total - a.total);
  }, [tickets]);

  const rankingPanaderos = useMemo(() => {
    const m = {};
    history.forEach((h) => {
      if (!m[h.panadero]) m[h.panadero] = { nombre: h.panadero, producido: 0, turnos: 0, faltantes: 0 };
      m[h.panadero].producido += h.items.reduce((s, i) => s + i.prod, 0);
      m[h.panadero].turnos += 1;
      m[h.panadero].faltantes += h.items.filter((i) => i.conteo !== null && i.diff < 0).length;
    });
    return Object.values(m).sort((a, b) => b.producido - a.producido);
  }, [history]);

  const chartTurnos = useMemo(
    () => history.slice().reverse().map((h) => ({ label: `T${h.turno} · ${h.fecha.split(" ").slice(0, 2).join(" ")}`, ingresos: h.revenue })),
    [history]
  );

  const patronesFaltantes = useMemo(() => {
    const m = {};
    breads.forEach((b) => { m[b.name] = { bread: b.name, 1: { faltas: 0, veces: 0 }, 2: { faltas: 0, veces: 0 } }; });
    history.forEach((h) => h.items.forEach((i) => {
      if (i.conteo === null) return;
      if (!m[i.bread]) m[i.bread] = { bread: i.bread, 1: { faltas: 0, veces: 0 }, 2: { faltas: 0, veces: 0 } };
      m[i.bread][h.turno].veces += 1;
      if (i.diff < 0) m[i.bread][h.turno].faltas += 1;
    }));
    return Object.values(m).filter((r) => r[1].veces > 0 || r[2].veces > 0);
  }, [breads, history]);

  const insumosBajos = insumos.filter((i) => i.stock <= i.minimo);
  const consumoHoyActual = consumoDeTurno(rows);

  function exportarExcel() {
    const wb = XLSX.utils.book_new();
    const ventasRows = tickets.map((t) => ({ Fecha: t.time.toLocaleString("es-MX"), Turno: t.turno, Cajero: t.cajero, Detalle: t.items.map((i) => `${i.qty} ${i.bread}`).join(", "), Total: t.total }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(ventasRows.length ? ventasRows : [{ Fecha: "", Turno: "", Cajero: "", Detalle: "", Total: "" }]), "Ventas");

    const prodRows = history.flatMap((h) => h.items.map((i) => ({ Fecha: h.fecha, Turno: h.turno, Panadero: h.panadero, Pan: i.bread, Producción: i.prod, Vendido: i.vendido, Esperado: i.esperado, ConteoFinal: i.conteo, Diferencia: i.diff })));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(prodRows.length ? prodRows : [{ Fecha: "", Turno: "", Panadero: "", Pan: "", Producción: "", Vendido: "", Esperado: "", ConteoFinal: "", Diferencia: "" }]), "Producción");

    const empRows = [
      ...rankingCajeros.map((r) => ({ Tipo: "Cajero", Nombre: r.nombre, Clientes: r.clientes, TotalVendido: r.total })),
      ...rankingPanaderos.map((r) => ({ Tipo: "Panadero", Nombre: r.nombre, Turnos: r.turnos, TotalProducido: r.producido, Faltantes: r.faltantes })),
    ];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(empRows.length ? empRows : [{ Tipo: "", Nombre: "" }]), "Empleados");

    const insumoRows = insumos.map((i) => ({ Insumo: i.name, Unidad: i.unidad, StockActual: i.stock, Mínimo: i.minimo, Estado: i.stock <= i.minimo ? "BAJO" : "OK" }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(insumoRows.length ? insumoRows : [{ Insumo: "" }]), "Insumos");

    XLSX.writeFile(wb, `reporte-panaderia-${new Date().toISOString().slice(0, 10)}.xlsx`);
  }

  return (
    <div className="min-h-screen w-full" style={{ background: "#FAF6ED", fontFamily: "'Public Sans', system-ui, sans-serif", color: "#3A2A1E" }}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Fraunces:opsz,wght@9..144,600;9..144,700&family=Public+Sans:wght@400;500;600;700&display=swap');
        .font-display { font-family: 'Fraunces', serif; }
        input::placeholder { color: #B8A98C; }
        @media print { .no-print { display: none !important; } body { background: #fff !important; } }
      `}</style>

      <div className="max-w-3xl mx-auto px-3.5 sm:px-5 py-6 sm:py-10">
        <div className="mb-5 sm:mb-6 no-print">
          <div className="flex items-center gap-2 mb-1">
            <Wheat size={20} color="#B5651D" strokeWidth={2} />
            <span className="text-[10px] sm:text-xs uppercase tracking-widest font-semibold" style={LABEL}>Control de panadería</span>
          </div>
          <h1 className="font-display text-2xl sm:text-4xl font-bold leading-tight">Caja, producción e insumos</h1>
          <p className="text-xs sm:text-sm mt-1 capitalize" style={LABEL}>{todayLabel()}</p>
        </div>

        {/* Tabs — 2x2 en móvil, 4 en línea en pantallas grandes */}
        <div className="grid grid-cols-2 sm:grid-cols-4 gap-1.5 sm:gap-2 mb-4 no-print">
          {[
            { id: "caja", label: "Caja", icon: ShoppingBasket },
            { id: "produccion", label: "Producción", icon: ClipboardList },
            { id: "insumos", label: "Insumos", icon: Boxes, alert: insumosBajos.length > 0 },
            { id: "dueno", label: "Dueño", icon: LayoutDashboard },
          ].map((t) => (
            <button key={t.id} onClick={() => setTab(t.id)}
              className="relative flex items-center justify-center gap-1.5 py-2.5 rounded-xl font-semibold text-xs"
              style={tab === t.id ? { background: "#3A2A1E", color: "#FAF6ED" } : { ...CARD, color: "#8A7860", border: "1px solid #E4D6BA" }}>
              <t.icon size={14} /> {t.label}
              {t.alert && <span className="absolute -top-1 -right-1 w-2.5 h-2.5 rounded-full" style={{ background: "#B84A3E" }} />}
            </button>
          ))}
        </div>

        {(tab === "caja" || tab === "produccion") && (
          <div className="flex gap-2 mb-5 sm:mb-6 no-print">
            {[1, 2].map((t) => (
              <button key={t} onClick={() => setTurno(t)}
                className="flex-1 flex items-center justify-center gap-1.5 sm:gap-2 py-2.5 rounded-xl font-semibold text-xs sm:text-sm"
                style={turno === t ? { background: "#B5651D", color: "#FFFDF8" } : { ...CARD, color: "#8A7860", border: "1px solid #E4D6BA" }}>
                {t === 1 ? <Sunrise size={15} /> : <Sunset size={15} />}
                Turno {t} <span className="hidden sm:inline">{t === 1 ? "(mañana)" : "(tarde)"}</span>
              </button>
            ))}
          </div>
        )}

        {/* ---------------- CAJA ---------------- */}
        {tab === "caja" && (
          <>
            <div className="flex items-center gap-2 mb-4 no-print">
              <label className="text-xs font-semibold shrink-0" style={LABEL}>Cajero</label>
              <select value={currentCajero} onChange={(e) => setCurrentCajero(e.target.value)}
                className="flex-1 min-w-0 rounded-lg px-2 py-1.5 text-sm outline-none" style={{ ...CARD, border: "1px solid #E4D6BA" }}>
                {cajeros.map((c) => <option key={c} value={c}>{c}</option>)}
              </select>
            </div>

            <div className="flex items-center gap-1.5 mb-3 text-[10px] sm:text-[11px] no-print" style={LABEL}>
              <Keyboard size={13} className="shrink-0" /> Teclas 1–{shortcuts.length}: suman 1 de tu pan más vendido (en computadora).
            </div>

            <div className="rounded-xl p-3.5 sm:p-4 mb-5" style={{ background: "#FFFDF8", border: "1px solid #E4D6BA" }}>
              <p className="text-xs font-semibold uppercase mb-3" style={LABEL}>Venta actual · turno {turno}</p>
              <div className="space-y-2.5">
                {breads.map((b) => {
                  const shortcutIdx = shortcuts.indexOf(b.name);
                  return (
                    <div key={b.name} className="flex flex-wrap items-center justify-between gap-y-2 gap-x-2">
                      <div className="flex items-center gap-1.5 min-w-0 flex-1">
                        {shortcutIdx >= 0 && (
                          <span className="w-5 h-5 flex items-center justify-center rounded text-[10px] font-bold shrink-0" style={{ background: "#3A2A1E", color: "#FAF6ED" }}>
                            {shortcutIdx + 1}
                          </span>
                        )}
                        <span className="text-sm font-medium truncate">{b.name}</span>
                        <span className="text-[9px] sm:text-[10px] font-bold px-1.5 py-0.5 rounded-full shrink-0"
                          style={b.tipo === "dulce" ? { background: "#F6E2C6", color: "#8A5A12" } : { background: "#E4E9DB", color: "#4E6B34" }}>
                          {money(PRICES[b.tipo])}
                        </span>
                      </div>
                      <div className="flex items-center gap-1.5 shrink-0 ml-auto">
                        <button onClick={() => bumpCart(b.name, -1)} className="w-7 h-7 flex items-center justify-center rounded-lg" style={{ ...CARD, border: "1px solid #E4D6BA" }}><Minus size={12} /></button>
                        <span className="w-6 text-center text-sm font-bold font-display">{cart[b.name] || 0}</span>
                        <button onClick={() => bumpCart(b.name, 1)} className="w-7 h-7 flex items-center justify-center rounded-lg" style={{ background: "#3A2A1E", color: "#FAF6ED" }}><Plus size={12} /></button>
                      </div>
                    </div>
                  );
                })}
              </div>

              <div className="flex items-center justify-between mt-4 pt-3" style={{ borderTop: "1px dashed #E4D6BA" }}>
                <span className="text-sm font-semibold" style={LABEL}>Total del cliente</span>
                <span className="font-display text-xl sm:text-2xl font-bold">{money(cartTotal)}</span>
              </div>

              <button onClick={cobrar} disabled={cartItems.length === 0}
                className="w-full rounded-xl py-3 font-bold text-sm mt-3 flex items-center justify-center gap-2"
                style={cartItems.length === 0 ? { background: "#E4D6BA", color: "#B8A98C" } : { background: "#B5651D", color: "#FFFDF8" }}>
                <Check size={16} /> Cobrar {cartItems.length > 0 ? money(cartTotal) : ""}
              </button>
            </div>

            <p className="text-xs font-semibold uppercase mb-2" style={LABEL}>Últimos clientes · turno {turno}</p>
            <div className="space-y-2">
              {tickets.filter((t) => t.turno === turno).length === 0 && <p className="text-sm" style={{ color: "#C4B79C" }}>Aún no hay ventas registradas en este turno.</p>}
              {tickets.filter((t) => t.turno === turno).slice(0, 8).map((t) => (
                <div key={t.id} className="rounded-lg px-3 py-2 flex items-center justify-between gap-2" style={CARD}>
                  <div className="text-[11px] sm:text-xs min-w-0 truncate" style={{ color: "#6B5B45" }}>{t.cajero} · {t.items.map((i) => `${i.qty} ${i.bread}`).join(", ")}</div>
                  <span className="text-sm font-bold font-display shrink-0">{money(t.total)}</span>
                </div>
              ))}
            </div>
          </>
        )}

        {/* ---------------- PRODUCCIÓN ---------------- */}
        {tab === "produccion" && (
          <>
            <div className="flex items-center gap-2 mb-4">
              <label className="text-xs font-semibold shrink-0" style={LABEL}>Panadero</label>
              <select value={currentPanadero} onChange={(e) => setCurrentPanadero(e.target.value)}
                className="flex-1 min-w-0 rounded-lg px-2 py-1.5 text-sm outline-none" style={{ ...CARD, border: "1px solid #E4D6BA" }}>
                {panaderos.map((p) => <option key={p} value={p}>{p}</option>)}
              </select>
            </div>

            <div className="grid grid-cols-3 gap-2 sm:gap-3 mb-5 sm:mb-6">
              <div className="rounded-xl p-2.5 sm:p-3" style={CARD}><p className="text-[9px] sm:text-[11px] uppercase font-semibold" style={LABEL}>Producido</p><p className="text-lg sm:text-2xl font-bold font-display">{totals.totalProd}</p></div>
              <div className="rounded-xl p-2.5 sm:p-3" style={CARD}><p className="text-[9px] sm:text-[11px] uppercase font-semibold" style={LABEL}>Vendido</p><p className="text-lg sm:text-2xl font-bold font-display">{totals.totalVendido}</p></div>
              <div className="rounded-xl p-2.5 sm:p-3" style={{ background: totals.discrepancias > 0 ? "#F6DCD6" : "#DEEAD0" }}>
                <p className="text-[9px] sm:text-[11px] uppercase font-semibold" style={{ color: totals.discrepancias > 0 ? "#96382C" : "#4E6B34" }}>Diferencias</p>
                <p className="text-lg sm:text-2xl font-bold font-display" style={{ color: totals.discrepancias > 0 ? "#96382C" : "#4E6B34" }}>{totals.discrepancias}</p>
              </div>
            </div>

            <div className="space-y-3 mb-5">
              {rows.map((r) => {
                const hasBoth = r.esperado !== null && r.conteo !== null;
                const ok = hasBoth && r.diff === 0, falta = hasBoth && r.diff < 0, sobra = hasBoth && r.diff > 0;
                return (
                  <div key={r.bread} className="rounded-xl px-3.5 sm:px-4 py-3.5" style={{ background: "#FFFDF8", border: `1.5px dashed ${ok ? "#B9CE9E" : falta ? "#E3B4AA" : sobra ? "#B9CBD1" : "#E4D6BA"}` }}>
                    <div className="flex items-center justify-between mb-3 gap-2">
                      <p className="font-semibold text-sm truncate">{r.bread}</p>
                      <div className="flex items-center gap-2 shrink-0">
                        {hasBoth && (ok ? (
                          <span className="flex items-center gap-1 text-[10px] sm:text-[11px] font-bold px-2 py-1 rounded-full" style={{ background: "#DEEAD0", color: "#4E6B34" }}><Check size={11} /> Cuadra</span>
                        ) : falta ? (
                          <span className="flex items-center gap-1 text-[10px] sm:text-[11px] font-bold px-2 py-1 rounded-full" style={{ background: "#F6DCD6", color: "#96382C" }}><AlertTriangle size={11} /> −{Math.abs(r.diff)}</span>
                        ) : (
                          <span className="flex items-center gap-1 text-[10px] sm:text-[11px] font-bold px-2 py-1 rounded-full" style={{ background: "#DCE7EA", color: "#2E5A66" }}><ArrowUpCircle size={11} /> +{r.diff}</span>
                        ))}
                        <button onClick={() => removeBread(r.bread)} className="opacity-40 hover:opacity-100" title="Eliminar"><X size={14} /></button>
                      </div>
                    </div>
                    <div className="grid grid-cols-3 gap-2 sm:gap-3 items-end">
                      <div>
                        <label className="text-[9px] sm:text-[10px] uppercase font-semibold block mb-1" style={LABEL}>Producción</label>
                        <input type="text" inputMode="numeric" placeholder="0" value={r.raw.produccion} onChange={(e) => updateProd(r.bread, "produccion", e.target.value)}
                          className="w-full text-center rounded-lg py-1.5 text-sm font-semibold outline-none" style={{ ...CARD, border: "1px solid #E4D6BA" }} />
                      </div>
                      <div>
                        <label className="text-[9px] sm:text-[10px] uppercase font-semibold block mb-1" style={LABEL}>Vendido</label>
                        <div className="w-full text-center rounded-lg py-1.5 text-sm font-bold font-display" style={{ background: "#EDE4D0" }}>{r.vendido}</div>
                      </div>
                      <div>
                        <label className="text-[9px] sm:text-[10px] uppercase font-semibold block mb-1" style={LABEL}>Conteo</label>
                        <input type="text" inputMode="numeric" placeholder={r.esperado !== null ? String(r.esperado) : "0"} value={r.raw.conteoFinal} onChange={(e) => updateProd(r.bread, "conteoFinal", e.target.value)}
                          className="w-full text-center rounded-lg py-1.5 text-sm font-semibold outline-none" style={{ ...CARD, border: "1px solid #E4D6BA" }} />
                      </div>
                    </div>
                    {r.esperado !== null && <p className="text-[10px] sm:text-[11px] mt-2" style={LABEL}>Debería quedar: <span className="font-semibold">{r.esperado}</span></p>}
                  </div>
                );
              })}
            </div>

            <div className="flex flex-col sm:flex-row gap-2 mb-2">
              <input type="text" placeholder="Nuevo tipo de pan" value={newBread} onChange={(e) => setNewBread(e.target.value)} onKeyDown={(e) => e.key === "Enter" && addBread()}
                className="flex-1 min-w-0 rounded-xl px-3 py-2.5 text-sm outline-none" style={{ background: "#FFFDF8", border: "1px solid #E4D6BA" }} />
              <div className="flex gap-2">
                <select value={newBreadTipo} onChange={(e) => setNewBreadTipo(e.target.value)} className="rounded-xl px-2 text-sm outline-none flex-1 sm:flex-none" style={{ background: "#FFFDF8", border: "1px solid #E4D6BA" }}>
                  <option value="dulce">Dulce ($4)</option>
                  <option value="salado">Salado ($3)</option>
                </select>
                <button onClick={addBread} className="rounded-xl px-4 flex items-center justify-center gap-1 text-sm font-semibold shrink-0" style={{ background: "#3A2A1E", color: "#FAF6ED" }}><Plus size={16} /> Agregar</button>
              </div>
            </div>

            <button onClick={closeShift} className="w-full rounded-xl py-3.5 font-bold text-sm mt-4 mb-2 flex items-center justify-center gap-2" style={{ background: "#B5651D", color: "#FFFDF8" }}>
              <Archive size={16} /> Cerrar turno {turno}
            </button>
            {closeMsg && <p className="text-center text-xs font-semibold mb-2" style={LABEL}>{closeMsg}</p>}
          </>
        )}

        {/* ---------------- INSUMOS ---------------- */}
        {tab === "insumos" && (
          <>
            {insumosBajos.length > 0 && (
              <div className="rounded-xl p-3 mb-4 flex items-start gap-2" style={{ background: "#F6DCD6" }}>
                <AlertTriangle size={16} className="shrink-0 mt-0.5" style={{ color: "#96382C" }} />
                <p className="text-xs font-semibold" style={{ color: "#96382C" }}>
                  Insumos bajos: {insumosBajos.map((i) => i.name).join(", ")}. Registra una entrada antes de que se acaben.
                </p>
              </div>
            )}

            <p className="text-xs font-semibold uppercase mb-2" style={LABEL}>Existencias</p>
            <div className="space-y-2 mb-5">
              {insumos.map((i) => {
                const bajo = i.stock <= i.minimo;
                const pct = i.minimo > 0 ? Math.min(100, (i.stock / (i.minimo * 3)) * 100) : 100;
                return (
                  <div key={i.name} className="rounded-xl px-3.5 py-3" style={{ background: "#FFFDF8", border: `1.5px solid ${bajo ? "#E3B4AA" : "#E4D6BA"}` }}>
                    <div className="flex items-center justify-between mb-1.5 gap-2">
                      <span className="text-sm font-semibold truncate">{i.name}</span>
                      <div className="flex items-center gap-2 shrink-0">
                        <span className="text-sm font-bold font-display">{i.stock} {i.unidad}</span>
                        <button onClick={() => removeInsumo(i.name)} className="opacity-40 hover:opacity-100"><X size={13} /></button>
                      </div>
                    </div>
                    <div className="w-full h-1.5 rounded-full overflow-hidden" style={{ background: "#EDE4D0" }}>
                      <div className="h-full rounded-full" style={{ width: `${pct}%`, background: bajo ? "#B84A3E" : "#8FAE6B" }} />
                    </div>
                    <p className="text-[10px] mt-1" style={LABEL}>Mínimo: {i.minimo} {i.unidad}{bajo ? " · ¡reabastecer!" : ""}</p>
                  </div>
                );
              })}
            </div>

            {/* Registrar entrada */}
            <p className="text-xs font-semibold uppercase mb-2" style={LABEL}>Registrar entrada (compra)</p>
            <div className="flex flex-col sm:flex-row gap-2 mb-5">
              <select value={entrada.insumo} onChange={(e) => setEntrada((s) => ({ ...s, insumo: e.target.value }))}
                className="flex-1 min-w-0 rounded-lg px-2 py-2 text-sm outline-none" style={{ ...CARD, border: "1px solid #E4D6BA" }}>
                {insumos.map((i) => <option key={i.name} value={i.name}>{i.name}</option>)}
              </select>
              <div className="flex gap-2">
                <input type="text" inputMode="decimal" placeholder="Cantidad" value={entrada.cantidad} onChange={(e) => setEntrada((s) => ({ ...s, cantidad: e.target.value }))}
                  className="w-24 rounded-lg px-2 py-2 text-sm text-center outline-none" style={{ ...CARD, border: "1px solid #E4D6BA" }} />
                <button onClick={registrarEntrada} className="rounded-lg px-3 flex items-center gap-1 text-xs font-semibold shrink-0" style={{ background: "#3A2A1E", color: "#FAF6ED" }}>
                  <PackagePlus size={14} /> Agregar
                </button>
              </div>
            </div>

            {/* Nuevo insumo */}
            <p className="text-xs font-semibold uppercase mb-2" style={LABEL}>Nuevo insumo</p>
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-2 mb-6">
              <input type="text" placeholder="Nombre" value={newInsumo.name} onChange={(e) => setNewInsumo((s) => ({ ...s, name: e.target.value }))}
                className="rounded-lg px-2 py-2 text-sm outline-none col-span-2 sm:col-span-1" style={{ background: "#FFFDF8", border: "1px solid #E4D6BA" }} />
              <select value={newInsumo.unidad} onChange={(e) => setNewInsumo((s) => ({ ...s, unidad: e.target.value }))} className="rounded-lg px-2 py-2 text-sm outline-none" style={{ background: "#FFFDF8", border: "1px solid #E4D6BA" }}>
                {UNIDADES.map((u) => <option key={u} value={u}>{u}</option>)}
              </select>
              <input type="text" inputMode="decimal" placeholder="Stock inicial" value={newInsumo.stock} onChange={(e) => setNewInsumo((s) => ({ ...s, stock: e.target.value }))}
                className="rounded-lg px-2 py-2 text-sm outline-none" style={{ background: "#FFFDF8", border: "1px solid #E4D6BA" }} />
              <div className="flex gap-2 col-span-2 sm:col-span-1">
                <input type="text" inputMode="decimal" placeholder="Mínimo" value={newInsumo.minimo} onChange={(e) => setNewInsumo((s) => ({ ...s, minimo: e.target.value }))}
                  className="flex-1 min-w-0 rounded-lg px-2 py-2 text-sm outline-none" style={{ background: "#FFFDF8", border: "1px solid #E4D6BA" }} />
                <button onClick={addInsumo} className="rounded-lg px-3 text-xs font-semibold shrink-0" style={{ background: "#3A2A1E", color: "#FAF6ED" }}>+</button>
              </div>
            </div>

            {/* Recetas */}
            <p className="text-xs font-semibold uppercase mb-2" style={LABEL}>Receta por pan (insumos que ocupa cada pieza)</p>
            <div className="rounded-xl p-3.5 mb-3" style={{ background: "#FFFDF8", border: "1px solid #E4D6BA" }}>
              <select value={recetaBread} onChange={(e) => setRecetaBread(e.target.value)}
                className="w-full rounded-lg px-2 py-2 text-sm outline-none mb-2" style={{ ...CARD, border: "1px solid #E4D6BA" }}>
                {breads.map((b) => <option key={b.name} value={b.name}>{b.name}</option>)}
              </select>

              <div className="space-y-1.5 mb-2">
                {(recetas[recetaBread] || []).length === 0 && <p className="text-xs" style={{ color: "#C4B79C" }}>Sin insumos asignados todavía.</p>}
                {(recetas[recetaBread] || []).map((row) => {
                  const insumoInfo = insumos.find((i) => i.name === row.insumo);
                  return (
                    <div key={row.insumo} className="flex items-center justify-between text-xs rounded-lg px-2.5 py-1.5" style={CARD}>
                      <span>{row.insumo} — {row.cantidad} {insumoInfo?.unidad} por pieza</span>
                      <button onClick={() => removeRecetaRow(recetaBread, row.insumo)}><X size={12} /></button>
                    </div>
                  );
                })}
              </div>

              <div className="flex gap-2">
                <select value={recetaRow.insumo} onChange={(e) => setRecetaRow((s) => ({ ...s, insumo: e.target.value }))}
                  className="flex-1 min-w-0 rounded-lg px-2 py-1.5 text-xs outline-none" style={{ ...CARD, border: "1px solid #E4D6BA" }}>
                  {insumos.map((i) => <option key={i.name} value={i.name}>{i.name}</option>)}
                </select>
                <input type="text" inputMode="decimal" placeholder="Cant./pza" value={recetaRow.cantidad} onChange={(e) => setRecetaRow((s) => ({ ...s, cantidad: e.target.value }))}
                  className="w-20 rounded-lg px-2 py-1.5 text-xs text-center outline-none" style={{ ...CARD, border: "1px solid #E4D6BA" }} />
                <button onClick={addRecetaRow} className="rounded-lg px-3 text-xs font-semibold shrink-0" style={{ background: "#3A2A1E", color: "#FAF6ED" }}>+</button>
              </div>
            </div>

            {Object.keys(consumoHoyActual).length > 0 && (
              <div className="rounded-xl p-3.5 mb-4" style={{ background: "#F0E6D2" }}>
                <p className="text-xs font-semibold uppercase mb-2" style={LABEL}>Consumo estimado del turno {turno} (según producción capturada)</p>
                <div className="space-y-1 text-xs">
                  {Object.entries(consumoHoyActual).map(([name, qty]) => {
                    const info = insumos.find((i) => i.name === name);
                    return <div key={name} className="flex justify-between"><span>{name}</span><span className="font-semibold">{qty.toFixed(2)} {info?.unidad}</span></div>;
                  })}
                </div>
                <p className="text-[10px] mt-2" style={LABEL}>Se descuenta del inventario automáticamente al cerrar el turno.</p>
              </div>
            )}
          </>
        )}

        {/* ---------------- PANEL DEL DUEÑO ---------------- */}
        {tab === "dueno" && (
          <>
            <div className="flex flex-col sm:flex-row gap-2 mb-5 no-print">
              <button onClick={exportarExcel} className="flex-1 flex items-center justify-center gap-2 rounded-xl py-2.5 text-sm font-semibold" style={{ background: "#3A2A1E", color: "#FAF6ED" }}>
                <Download size={15} /> Descargar Excel
              </button>
              <button onClick={() => window.print()} className="flex-1 flex items-center justify-center gap-2 rounded-xl py-2.5 text-sm font-semibold" style={{ ...CARD, border: "1px solid #E4D6BA" }}>
                <Printer size={15} /> Imprimir / PDF
              </button>
            </div>

            <div className="grid grid-cols-2 gap-2.5 sm:gap-3 mb-4">
              <div className="rounded-xl p-3.5 sm:p-4" style={{ background: "#3A2A1E", color: "#FAF6ED" }}>
                <p className="text-[10px] sm:text-[11px] uppercase font-semibold opacity-70">Vendido hoy</p>
                <p className="text-2xl sm:text-3xl font-bold font-display">{money(revenueTotal)}</p>
              </div>
              <div className="rounded-xl p-3.5 sm:p-4" style={CARD}>
                <p className="text-[10px] sm:text-[11px] uppercase font-semibold" style={LABEL}>Clientes</p>
                <p className="text-2xl sm:text-3xl font-bold font-display">{tickets.length}</p>
              </div>
            </div>

            <div className="grid grid-cols-2 gap-2.5 sm:gap-3 mb-6">
              <div className="rounded-xl p-3" style={CARD}><p className="text-[10px] sm:text-[11px] uppercase font-semibold" style={LABEL}>Turno 1</p><p className="text-lg sm:text-xl font-bold font-display">{money(revenueT1)}</p></div>
              <div className="rounded-xl p-3" style={CARD}><p className="text-[10px] sm:text-[11px] uppercase font-semibold" style={LABEL}>Turno 2</p><p className="text-lg sm:text-xl font-bold font-display">{money(revenueT2)}</p></div>
              <div className="rounded-xl p-3" style={{ background: "#F6E2C6" }}><p className="text-[10px] sm:text-[11px] uppercase font-semibold" style={{ color: "#8A5A12" }}>Pan dulce</p><p className="text-lg sm:text-xl font-bold font-display" style={{ color: "#8A5A12" }}>{money(revenueDulce)}</p></div>
              <div className="rounded-xl p-3" style={{ background: "#E4E9DB" }}><p className="text-[10px] sm:text-[11px] uppercase font-semibold" style={{ color: "#4E6B34" }}>Pan salado</p><p className="text-lg sm:text-xl font-bold font-display" style={{ color: "#4E6B34" }}>{money(revenueSalado)}</p></div>
            </div>

            {insumosBajos.length > 0 && (
              <div className="rounded-xl p-3 mb-6 flex items-start gap-2" style={{ background: "#F6DCD6" }}>
                <Boxes size={16} className="shrink-0 mt-0.5" style={{ color: "#96382C" }} />
                <p className="text-xs font-semibold" style={{ color: "#96382C" }}>{insumosBajos.length} insumo(s) en nivel bajo — revisa la pestaña Insumos.</p>
              </div>
            )}

            {chartTurnos.length > 0 && (
              <div className="rounded-xl p-3.5 sm:p-4 mb-6" style={{ background: "#FFFDF8", border: "1px solid #E4D6BA" }}>
                <p className="text-xs font-semibold uppercase mb-3" style={LABEL}>Ingresos por turno cerrado</p>
                <div style={{ width: "100%", height: 190 }}>
                  <ResponsiveContainer>
                    <BarChart data={chartTurnos}>
                      <CartesianGrid strokeDasharray="3 3" stroke="#E4D6BA" vertical={false} />
                      <XAxis dataKey="label" tick={{ fontSize: 9, fill: "#8A7860" }} />
                      <YAxis tick={{ fontSize: 9, fill: "#8A7860" }} width={36} />
                      <Tooltip formatter={(v) => money(v)} contentStyle={{ fontSize: 12, borderRadius: 8, border: "1px solid #E4D6BA" }} />
                      <Bar dataKey="ingresos" radius={[6, 6, 0, 0]}>
                        {chartTurnos.map((_, i) => <Cell key={i} fill="#B5651D" />)}
                      </Bar>
                    </BarChart>
                  </ResponsiveContainer>
                </div>
              </div>
            )}

            <div className="rounded-xl p-3.5 sm:p-4 mb-6" style={{ background: "#FFFDF8", border: "1px solid #E4D6BA" }}>
              <p className="text-xs font-semibold uppercase mb-3" style={LABEL}>Ventas por tipo de pan</p>
              {ventasPorPan.length === 0 ? <p className="text-sm" style={{ color: "#C4B79C" }}>Todavía no hay ventas registradas.</p> : (
                <div className="space-y-2">
                  {ventasPorPan.map(([bread, total]) => (
                    <div key={bread} className="flex items-center justify-between text-sm"><span className="truncate pr-2">{bread}</span><span className="font-semibold font-display shrink-0">{money(total)}</span></div>
                  ))}
                </div>
              )}
            </div>

            <div className="mb-6">
              <h2 className="font-display text-base sm:text-lg font-bold flex items-center gap-2 mb-3"><Trophy size={17} /> Ranking de empleados</h2>

              <p className="text-xs font-semibold uppercase mb-2" style={LABEL}>Cajeros</p>
              {rankingCajeros.length === 0 ? <p className="text-sm mb-3" style={{ color: "#C4B79C" }}>Aún no hay ventas registradas.</p> : (
                <div className="space-y-1.5 mb-4">
                  {rankingCajeros.map((r, i) => (
                    <div key={r.nombre} className="flex items-center justify-between rounded-lg px-3 py-2 gap-2" style={CARD}>
                      <span className="text-xs sm:text-sm font-medium truncate">{i === 0 ? "🥇 " : i === 1 ? "🥈 " : ""}{r.nombre} · {r.clientes} clientes</span>
                      <span className="text-sm font-bold font-display shrink-0">{money(r.total)}</span>
                    </div>
                  ))}
                </div>
              )}

              <p className="text-xs font-semibold uppercase mb-2" style={LABEL}>Panaderos</p>
              {rankingPanaderos.length === 0 ? <p className="text-sm" style={{ color: "#C4B79C" }}>Cierra un turno para ver producción por panadero.</p> : (
                <div className="space-y-1.5">
                  {rankingPanaderos.map((r) => (
                    <div key={r.nombre} className="flex items-center justify-between rounded-lg px-3 py-2 gap-2" style={CARD}>
                      <span className="text-xs sm:text-sm font-medium truncate">{r.nombre} · {r.turnos} turno(s){r.faltantes > 0 ? ` · ${r.faltantes} falt.` : ""}</span>
                      <span className="text-sm font-bold font-display shrink-0">{r.producido} pzas</span>
                    </div>
                  ))}
                </div>
              )}

              <div className="flex flex-col gap-2 mt-3">
                <div className="flex gap-2">
                  <input type="text" placeholder="Nombre de cajero" value={newCajero} onChange={(e) => setNewCajero(e.target.value)} onKeyDown={(e) => e.key === "Enter" && addCajero()}
                    className="flex-1 min-w-0 rounded-lg px-2 py-1.5 text-xs outline-none" style={{ background: "#FFFDF8", border: "1px solid #E4D6BA" }} />
                  <button onClick={addCajero} className="rounded-lg px-3 text-xs font-semibold shrink-0" style={{ background: "#3A2A1E", color: "#FAF6ED" }}>+ cajero</button>
                </div>
                <div className="flex gap-2">
                  <input type="text" placeholder="Nombre de panadero" value={newPanadero} onChange={(e) => setNewPanadero(e.target.value)} onKeyDown={(e) => e.key === "Enter" && addPanadero()}
                    className="flex-1 min-w-0 rounded-lg px-2 py-1.5 text-xs outline-none" style={{ background: "#FFFDF8", border: "1px solid #E4D6BA" }} />
                  <button onClick={addPanadero} className="rounded-lg px-3 text-xs font-semibold shrink-0" style={{ background: "#3A2A1E", color: "#FAF6ED" }}>+ panadero</button>
                </div>
              </div>
            </div>

            <div className="mb-6">
              <h2 className="font-display text-base sm:text-lg font-bold mb-3">Patrones de faltantes por turno</h2>
              {patronesFaltantes.length === 0 ? (
                <p className="text-sm" style={{ color: "#C4B79C" }}>Cierra turnos con conteo final para detectar patrones.</p>
              ) : (
                <div className="rounded-xl overflow-x-auto" style={{ border: "1px solid #E4D6BA" }}>
                  <table className="w-full text-xs min-w-[280px]">
                    <thead>
                      <tr style={CARD}>
                        <th className="text-left px-3 py-2 font-semibold" style={LABEL}>Pan</th>
                        <th className="text-right px-3 py-2 font-semibold" style={LABEL}>Turno 1</th>
                        <th className="text-right px-3 py-2 font-semibold" style={LABEL}>Turno 2</th>
                      </tr>
                    </thead>
                    <tbody>
                      {patronesFaltantes.map((r) => {
                        const riesgo1 = r[1].veces > 0 && r[1].faltas / r[1].veces >= 0.5;
                        const riesgo2 = r[2].veces > 0 && r[2].faltas / r[2].veces >= 0.5;
                        return (
                          <tr key={r.bread} style={{ borderTop: "1px solid #E4D6BA", background: "#FFFDF8" }}>
                            <td className="px-3 py-2">{r.bread}</td>
                            <td className="text-right px-3 py-2" style={riesgo1 ? { color: "#96382C", fontWeight: 700 } : {}}>{r[1].veces > 0 ? `${r[1].faltas}/${r[1].veces}` : "—"}</td>
                            <td className="text-right px-3 py-2" style={riesgo2 ? { color: "#96382C", fontWeight: 700 } : {}}>{r[2].veces > 0 ? `${r[2].faltas}/${r[2].veces}` : "—"}</td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              )}
            </div>

            <div className="flex items-center justify-between mb-3">
              <h2 className="font-display text-base sm:text-lg font-bold flex items-center gap-2"><Store size={17} /> Reporte de turnos cerrados</h2>
            </div>
            {history.length > 0 && (
              <div className="rounded-xl p-3 mb-4" style={{ background: "#FFFDF8", border: "1px dashed #E4D6BA" }}>
                <p className="text-[11px] sm:text-xs" style={{ color: "#6B5B45" }}>
                  <span className="font-semibold">Cómo leer cada pan:</span> Producción (lo que hizo el panadero) − Vendido (lo que pasó por caja) = Debería quedar. Eso se compara contra el Conteo físico al cerrar el turno para ver si falta o sobra.
                </p>
              </div>
            )}
            {history.length === 0 ? (
              <p className="text-sm mb-6" style={{ color: "#C4B79C" }}>Aún no se ha cerrado ningún turno.</p>
            ) : (
              <div className="space-y-3 mb-6">
                {history.map((h) => {
                  const diffTotal = h.items.reduce((s, i) => s + (i.diff || 0), 0);
                  return (
                    <div key={h.id} className="rounded-xl p-3.5 sm:p-4" style={CARD}>
                      <div className="flex flex-wrap items-center justify-between gap-y-1 gap-x-2 mb-3">
                        <p className="font-semibold text-xs sm:text-sm capitalize">Turno {h.turno} · {h.fecha} · {h.panadero}</p>
                        <div className="flex items-center gap-2">
                          <span className="text-[10px] sm:text-[11px] font-bold px-2 py-0.5 rounded-full" style={{ background: "#EDE4D0" }}>{money(h.revenue)}</span>
                          <span className="text-[10px] sm:text-[11px] font-bold px-2 py-0.5 rounded-full" style={{ background: diffTotal === 0 ? "#DEEAD0" : "#F6DCD6", color: diffTotal === 0 ? "#4E6B34" : "#96382C" }}>
                            {diffTotal === 0 ? "Todo cuadró" : diffTotal < 0 ? `Faltó ${Math.abs(diffTotal)}` : `Sobró ${diffTotal}`}
                          </span>
                        </div>
                      </div>
                      <div className="space-y-2">
                        {h.items.map((i) => {
                          const ok = i.conteo !== null && i.diff === 0;
                          const falta = i.conteo !== null && i.diff < 0;
                          const sobra = i.conteo !== null && i.diff > 0;
                          return (
                            <div key={i.bread} className="rounded-lg p-2.5" style={{ background: "#FFFDF8", border: `1px solid ${ok ? "#B9CE9E" : falta ? "#E3B4AA" : sobra ? "#B9CBD1" : "#E4D6BA"}` }}>
                              <div className="flex items-center justify-between mb-1.5">
                                <span className="text-xs sm:text-sm font-semibold">{i.bread}</span>
                                {i.conteo !== null && (
                                  ok ? (
                                    <span className="flex items-center gap-1 text-[10px] font-bold px-1.5 py-0.5 rounded-full" style={{ background: "#DEEAD0", color: "#4E6B34" }}><Check size={10} /> Cuadra</span>
                                  ) : falta ? (
                                    <span className="flex items-center gap-1 text-[10px] font-bold px-1.5 py-0.5 rounded-full" style={{ background: "#F6DCD6", color: "#96382C" }}><AlertTriangle size={10} /> Faltan {Math.abs(i.diff)}</span>
                                  ) : (
                                    <span className="flex items-center gap-1 text-[10px] font-bold px-1.5 py-0.5 rounded-full" style={{ background: "#DCE7EA", color: "#2E5A66" }}><ArrowUpCircle size={10} /> Sobran {i.diff}</span>
                                  )
                                )}
                              </div>
                              <div className="grid grid-cols-4 gap-1 text-center mb-1.5">
                                <div><p className="text-[9px] uppercase" style={LABEL}>Produjo</p><p className="text-sm font-bold font-display">{i.prod}</p></div>
                                <div><p className="text-[9px] uppercase" style={LABEL}>Vendió</p><p className="text-sm font-bold font-display">{i.vendido}</p></div>
                                <div><p className="text-[9px] uppercase" style={LABEL}>Debía quedar</p><p className="text-sm font-bold font-display">{i.esperado}</p></div>
                                <div><p className="text-[9px] uppercase" style={LABEL}>Contó</p><p className="text-sm font-bold font-display">{i.conteo !== null ? i.conteo : "—"}</p></div>
                              </div>
                              <p className="text-[10px] sm:text-[11px]" style={{ color: "#6B5B45" }}>
                                Se hicieron <span className="font-semibold">{i.prod}</span>, se vendieron <span className="font-semibold">{i.vendido}</span>, así que debían quedar <span className="font-semibold">{i.esperado}</span>.
                                {i.conteo !== null ? (
                                  ok ? <> Al contar físicamente salieron <span className="font-semibold">{i.conteo}</span>: coincide. ✔</>
                                    : <> Al contar físicamente salieron <span className="font-semibold">{i.conteo}</span>: {falta ? `faltan ${Math.abs(i.diff)} pieza(s).` : `sobran ${i.diff} pieza(s).`}</>
                                ) : " Todavía no se registró el conteo físico."}
                              </p>
                            </div>
                          );
                        })}
                      </div>
                    </div>
                  );
                })}
              </div>
            )}

            <button onClick={reiniciarDia} className="w-full rounded-xl py-2.5 text-xs font-semibold no-print" style={{ background: "#F6DCD6", color: "#96382C" }}>
              Reiniciar día (borra ventas, producción e historial)
            </button>
          </>
        )}

        <p className="text-center text-[10px] sm:text-[11px] mt-8 sm:mt-10 no-print" style={{ color: "#C4B79C" }}>
          Prototipo local — los datos se guardan solo mientras esta ventana está abierta.
        </p>
      </div>
    </div>
  );
}
