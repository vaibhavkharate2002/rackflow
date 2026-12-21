import React, { useState, useEffect, useMemo } from "react";
import * as XLSX from "xlsx";
import { initializeApp } from "firebase/app";
import {
  getFirestore,
  collection,
  addDoc,
  updateDoc,
  deleteDoc,
  doc,
  onSnapshot,
  query,
  orderBy,
} from "firebase/firestore";
import {
  Plus,
  Search,
  Download,
  Trash2,
  Edit3,
  Layers,
  CheckSquare,
  Square,
  Wifi,
  WifiOff,
  X,
  Database,
} from "lucide-react";

// ============================================================
// 1. FIREBASE CONFIGURATION
// Replace these placeholder values with your own Firebase project
// config to enable live multi-user sync across all phones.
// Until replaced, the app safely runs in Local Storage mode.
// ============================================================
const firebaseConfig = {
  apiKey: "YOUR_API_KEY",
  authDomain: "YOUR_PROJECT_ID.firebaseapp.com",
  projectId: "YOUR_PROJECT_ID",
  storageBucket: "YOUR_PROJECT_ID.appspot.com",
  messagingSenderId: "YOUR_SENDER_ID",
  appId: "YOUR_APP_ID",
};

const isFirebaseConfigured =
  firebaseConfig.apiKey && !firebaseConfig.apiKey.startsWith("YOUR_");

let db = null;
if (isFirebaseConfigured) {
  try {
    const app = initializeApp(firebaseConfig);
    db = getFirestore(app);
  } catch (err) {
    console.error("Firebase init error:", err);
  }
}

const DEFAULT_RACKS = ["1", "2", "3", "4", "5", "6"];
const DEFAULT_LEVELS = ["A", "B", "C", "D", "E", "F", "G"];
const STORAGE_KEY = "rackflow_inventory_v1";

const SAMPLE_ITEMS = [
  {
    id: "sample-1",
    rack: "1",
    level: "A",
    shelf: "A1",
    locationCode: "R1-A-A1",
    name: "Bearing 6204",
    partCode: "BRG-6204",
    date: new Date().toISOString().split("T")[0],
    qty: 25,
    remark: "Urgent restock",
  },
  {
    id: "sample-2",
    rack: "2",
    level: "B",
    shelf: "B3",
    locationCode: "R2-B-B3",
    name: "Oil Filter",
    partCode: "FLT-102",
    date: new Date().toISOString().split("T")[0],
    qty: 12,
    remark: "Shelf full",
  },
];

export default function App() {
  const [items, setItems] = useState([]);
  const [activeTab, setActiveTab] = useState("inventory"); // "inventory" | "export"
  const [searchQuery, setSearchQuery] = useState("");
  const [rackFilter, setRackFilter] = useState("ALL");

  // Modal / Form state
  const [isFormOpen, setIsFormOpen] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [form, setForm] = useState({
    rack: "1",
    level: "A",
    shelf: "A1",
    name: "",
    partCode: "",
    date: new Date().toISOString().split("T")[0],
    qty: 1,
    remark: "",
  });

  // Selective Export state
  const [exportRack, setExportRack] = useState("ALL");
  const [exportLevel, setExportLevel] = useState("ALL");
  const [exportSearch, setExportSearch] = useState("");
  const [exportDateFrom, setExportDateFrom] = useState("");
  const [exportDateTo, setExportDateTo] = useState("");
  const [selectedIds, setSelectedIds] = useState([]);

  // Load & Sync Data (Firestore if configured, otherwise localStorage)
  useEffect(() => {
    if (isFirebaseConfigured && db) {
      const q = query(collection(db, "rack_items"), orderBy("date", "desc"));
      const unsubscribe = onSnapshot(q, (snapshot) => {
        const docs = snapshot.docs.map((d) => ({
          id: d.id,
          ...d.data(),
        }));
        setItems(docs);
      });
      return () => unsubscribe();
    } else {
      try {
        const saved = localStorage.getItem(STORAGE_KEY);
        setItems(saved ? JSON.parse(saved) : []);
      } catch {
        setItems([]);
      }
    }
  }, []);

  const saveLocal = (updated) => {
    setItems(updated);
    localStorage.setItem(STORAGE_KEY, JSON.stringify(updated));
  };

  // Auto-generated Location Code
  const generatedCode = `R${form.rack.trim()}-${form.level.trim().toUpperCase()}-${form.shelf
    .trim()
    .toUpperCase()}`;

  // Dynamic shelf suggestions based on selected level (e.g. A1, A2, A3, A4, A5)
  const shelfOptions = useMemo(() => {
    const lvl = form.level || "A";
    return [`${lvl}1`, `${lvl}2`, `${lvl}3`, `${lvl}4`, `${lvl}5`];
  }, [form.level]);

  // All levels including any custom levels added by users
  const allLevels = useMemo(() => {
    const customLevels = items.map((item) => item.level).filter(Boolean);
    return Array.from(new Set([...DEFAULT_LEVELS, ...customLevels])).sort();
  }, [items]);

  // Summary Metrics
  const totalQty = useMemo(
    () => items.reduce((sum, item) => sum + Number(item.qty || 0), 0),
    [items]
  );
  const activeRacks = useMemo(
    () => new Set(items.map((item) => item.rack)).size,
    [items]
  );

  // Filtered Inventory List
  const filteredItems = useMemo(() => {
    const q = searchQuery.toLowerCase().trim();
    return items.filter((item) => {
      const matchesRack = rackFilter === "ALL" || item.rack === rackFilter;
      const matchesQuery =
        !q ||
        item.name?.toLowerCase().includes(q) ||
        item.partCode?.toLowerCase().includes(q) ||
        item.locationCode?.toLowerCase().includes(q) ||
        item.remark?.toLowerCase().includes(q);
      return matchesRack && matchesQuery;
    });
  }, [items, rackFilter, searchQuery]);

  // Filtered Export List
  const exportFilteredItems = useMemo(() => {
    const q = exportSearch.toLowerCase().trim();
    return items.filter((item) => {
      const matchRack = exportRack === "ALL" || item.rack === exportRack;
      const matchLevel = exportLevel === "ALL" || item.level === exportLevel;
      const matchFrom = !exportDateFrom || item.date >= exportDateFrom;
      const matchTo = !exportDateTo || item.date <= exportDateTo;
      const matchSearch =
        !q ||
        item.name?.toLowerCase().includes(q) ||
        item.partCode?.toLowerCase().includes(q) ||
        item.locationCode?.toLowerCase().includes(q);
      return matchRack && matchLevel && matchFrom && matchTo && matchSearch;
    });
  }, [items, exportRack, exportLevel, exportDateFrom, exportDateTo, exportSearch]);

  // Handlers
  const openAddForm = () => {
    setEditingId(null);
    setForm({
      rack: "1",
      level: "A",
      shelf: "A1",
      name: "",
      partCode: "",
      date: new Date().toISOString().split("T")[0],
      qty: 1,
      remark: "",
    });
    setIsFormOpen(true);
  };

  const openEditForm = (item) => {
    setEditingId(item.id);
    setForm({
      rack: item.rack,
      level: item.level,
      shelf: item.shelf,
      name: item.name,
      partCode: item.partCode,
      date: item.date,
      qty: item.qty,
      remark: item.remark || "",
    });
    setIsFormOpen(true);
  };

  const handleSave = async (e) => {
    e.preventDefault();
    if (!form.name.trim()) return;

    const payload = {
      rack: form.rack.trim(),
      level: form.level.trim().toUpperCase(),
      shelf: form.shelf.trim().toUpperCase(),
      locationCode: generatedCode,
      name: form.name.trim(),
      partCode: form.partCode.trim(),
      date: form.date,
      qty: Number(form.qty) || 0,
      remark: form.remark.trim(),
    };

    if (isFirebaseConfigured && db) {
      if (editingId) {
        await updateDoc(doc(db, "rack_items", editingId), payload);
      } else {
        await addDoc(collection(db, "rack_items"), payload);
      }
    } else {
      if (editingId) {
        const updated = items.map((it) =>
          it.id === editingId ? { ...payload, id: editingId } : it
        );
        saveLocal(updated);
      } else {
        const updated = [{ ...payload, id: Date.now().toString() }, ...items];
        saveLocal(updated);
      }
    }
    setIsFormOpen(false);
  };

  const handleDelete = async (id) => {
    if (!window.confirm("Delete this item from the rack?")) return;
    if (isFirebaseConfigured && db) {
      await deleteDoc(doc(db, "rack_items", id));
    } else {
      saveLocal(items.filter((it) => it.id !== id));
    }
    setSelectedIds((prev) => prev.filter((sid) => sid !== id));
  };

  const handleQuickQty = async (item, delta) => {
    const newQty = Math.max(0, Number(item.qty || 0) + delta);
    if (isFirebaseConfigured && db) {
      await updateDoc(doc(db, "rack_items", item.id), { qty: newQty });
    } else {
      saveLocal(
        items.map((it) => (it.id === item.id ? { ...it, qty: newQty } : it))
      );
    }
  };

  const loadSampleData = async () => {
    if (isFirebaseConfigured && db) {
      for (const s of SAMPLE_ITEMS) {
        const { id, ...rest } = s;
        await addDoc(collection(db, "rack_items"), rest);
      }
    } else {
      saveLocal(SAMPLE_ITEMS);
    }
  };

  // Excel Export using SheetJS (xlsx)
  const downloadExcel = (rows, fileNamePrefix) => {
    if (!rows.length) {
      alert("No items to export!");
      return;
    }
    const formatted = rows.map((r) => ({
      "Location Code": r.locationCode,
      Rack: r.rack,
      Level: r.level,
      Shelf: r.shelf,
      Name: r.name,
      "Part Code": r.partCode,
      Date: r.date,
      Qty: r.qty,
      Remark: r.remark || "",
    }));

    const worksheet = XLSX.utils.json_to_sheet(formatted);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Rack Inventory");

    const today = new Date().toISOString().split("T")[0];
    XLSX.writeFile(workbook, `${fileNamePrefix}_${today}.xlsx`);
  };

  const toggleSelect = (id) => {
    setSelectedIds((prev) =>
      prev.includes(id) ? prev.filter((i) => i !== id) : [...prev, id]
    );
  };

  const toggleSelectAllFiltered = () => {
    const filteredIds = exportFilteredItems.map((i) => i.id);
    const allSelected =
      filteredIds.length > 0 &&
      filteredIds.every((id) => selectedIds.includes(id));

    if (allSelected) {
      setSelectedIds((prev) => prev.filter((id) => !filteredIds.includes(id)));
    } else {
      setSelectedIds((prev) => Array.from(new Set([...prev, ...filteredIds])));
    }
  };

  const styles = {
    app: {
      fontFamily: "system-ui, -apple-system, sans-serif",
      background: "#f1f5f9",
      minHeight: "100vh",
      paddingBottom: 90,
      color: "#0f172a",
    },
    header: {
      background: "#2563eb",
      color: "#fff",
      padding: "16px 16px 14px",
      display: "flex",
      justifyContent: "space-between",
      alignItems: "center",
      position: "sticky",
      top: 0,
      zIndex: 20,
      boxShadow: "0 2px 6px rgba(0,0,0,0.12)",
    },
    container: { maxWidth: 680, margin: "0 auto", padding: 14 },
    card: {
      background: "#fff",
      borderRadius: 12,
      padding: 14,
      marginBottom: 12,
      boxShadow: "0 1px 3px rgba(0,0,0,0.08)",
    },
    btnPrimary: {
      background: "#2563eb",
      color: "#fff",
      border: "none",
      borderRadius: 10,
      padding: "10px 14px",
      fontWeight: 600,
      cursor: "pointer",
      display: "inline-flex",
      alignItems: "center",
      gap: 6,
    },
    btnSuccess: {
      background: "#16a34a",
      color: "#fff",
      border: "none",
      borderRadius: 10,
      padding: "11px 14px",
      fontWeight: 600,
      cursor: "pointer",
      display: "inline-flex",
      alignItems: "center",
      justifyContent: "center",
      gap: 6,
      width: "100%",
    },
    input: {
      width: "100%",
      padding: "10px 12px",
      borderRadius: 8,
      border: "1px solid #cbd5e1",
      fontSize: 15,
      boxSizing: "border-box",
    },
    badge: {
      background: "#dbeafe",
      color: "#1e40af",
      fontWeight: 700,
      fontSize: 12,
      padding: "4px 8px",
      borderRadius: 6,
      display: "inline-block",
    },
  };

  return (
    <div style={styles.app}>
      {/* HEADER */}
      <header style={styles.header}>
        <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
          <Layers size={22} />
          <div>
            <div style={{ fontWeight: 700, fontSize: 18 }}>RackFlow</div>
            <div style={{ fontSize: 11, opacity: 0.9 }}>
              Warehouse Rack Inventory
            </div>
          </div>
        </div>
        <div
          style={{
            display: "flex",
            alignItems: "center",
            gap: 5,
            background: isFirebaseConfigured
              ? "rgba(22,163,74,0.25)"
              : "rgba(255,255,255,0.2)",
            padding: "5px 10px",
            borderRadius: 20,
            fontSize: 12,
            fontWeight: 600,
          }}
        >
          {isFirebaseConfigured ? <Wifi size={14} /> : <WifiOff size={14} />}
          {isFirebaseConfigured ? "Live Synced" : "Local Mode"}
        </div>
      </header>

      <div style={styles.container}>
        {/* SUMMARY CARDS */}
        <div
          style={{
            display: "grid",
            gridTemplateColumns: "1fr 1fr 1fr",
            gap: 8,
            marginBottom: 12,
          }}
        >
          <div style={{ ...styles.card, marginBottom: 0, textAlign: "center" }}>
            <div style={{ fontSize: 20, fontWeight: 800, color: "#2563eb" }}>
              {items.length}
            </div>
            <div style={{ fontSize: 11, color: "#64748b" }}>Total Items</div>
          </div>
          <div style={{ ...styles.card, marginBottom: 0, textAlign: "center" }}>
            <div style={{ fontSize: 20, fontWeight: 800, color: "#16a34a" }}>
              {totalQty}
            </div>
            <div style={{ fontSize: 11, color: "#64748b" }}>Total Qty</div>
          </div>
          <div style={{ ...styles.card, marginBottom: 0, textAlign: "center" }}>
            <div style={{ fontSize: 20, fontWeight: 800, color: "#7c3aed" }}>
              {activeRacks}
            </div>
            <div style={{ fontSize: 11, color: "#64748b" }}>Active Racks</div>
          </div>
        </div>

        {/* INVENTORY TAB */}
        {activeTab === "inventory" && (
          <>
            {/* Search */}
            <div style={{ position: "relative", marginBottom: 10 }}>
              <Search
                size={18}
                color="#64748b"
                style={{ position: "absolute", left: 12, top: 12 }}
              />
              <input
                style={{ ...styles.input, paddingLeft: 38, background: "#fff" }}
                placeholder="Search Name, Part Code, or R1-A-A1..."
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
              />
            </div>

            {/* Rack Filter Chips */}
            <div
              style={{
                display: "flex",
                gap: 6,
                overflowX: "auto",
                paddingBottom: 10,
                marginBottom: 4,
              }}
            >
              {["ALL", ...DEFAULT_RACKS].map((r) => (
                <button
                  key={r}
                  onClick={() => setRackFilter(r)}
                  style={{
                    padding: "6px 12px",
                    borderRadius: 20,
                    border: "none",
                    whiteSpace: "nowrap",
                    fontWeight: 600,
                    fontSize: 13,
                    cursor: "pointer",
                    background: rackFilter === r ? "#2563eb" : "#e2e8f0",
                    color: rackFilter === r ? "#fff" : "#334155",
                  }}
                >
                  {r === "ALL" ? "All Racks" : `Rack ${r}`}
                </button>
              ))}
            </div>

            {/* Empty State */}
            {filteredItems.length === 0 ? (
              <div style={{ ...styles.card, textAlign: "center", padding: 30 }}>
                <Database
                  size={36}
                  color="#94a3b8"
                  style={{ marginBottom: 8 }}
                />
                <div style={{ fontWeight: 600, marginBottom: 6 }}>
                  No rack items found
                </div>
                <div style={{ fontSize: 13, color: "#64748b", marginBottom: 14 }}>
                  Add your first item or load sample data to test.
                </div>
                <div style={{ display: "flex", gap: 8, justifyContent: "center" }}>
                  <button style={styles.btnPrimary} onClick={openAddForm}>
                    <Plus size={16} /> Add Item
                  </button>
                  {items.length === 0 && (
                    <button
                      onClick={loadSampleData}
                      style={{
                        background: "#e2e8f0",
                        color: "#0f172a",
                        border: "none",
                        borderRadius: 10,
                        padding: "10px 14px",
                        fontWeight: 600,
                        cursor: "pointer",
                      }}
                    >
                      Load Sample Data
                    </button>
                  )}
                </div>
              </div>
            ) : (
              filteredItems.map((item) => (
                <div key={item.id} style={styles.card}>
                  <div
                    style={{
                      display: "flex",
                      justifyContent: "space-between",
                      alignItems: "flex-start",
                      marginBottom: 6,
                    }}
                  >
                    <div>
                      <span style={styles.badge}>{item.locationCode}</span>
                      <div style={{ fontWeight: 700, fontSize: 16, marginTop: 4 }}>
                        {item.name}
                      </div>
                      <div style={{ fontSize: 12, color: "#64748b" }}>
                        Part Code: <b>{item.partCode || "-"}</b> • Date:{" "}
                        {item.date}
                      </div>
                    </div>
                    <div style={{ display: "flex", gap: 6 }}>
                      <button
                        onClick={() => openEditForm(item)}
                        style={{
                          border: "none",
                          background: "#f1f5f9",
                          padding: 8,
                          borderRadius: 8,
                          cursor: "pointer",
                        }}
                      >
                        <Edit3 size={16} color="#2563eb" />
                      </button>
                      <button
                        onClick={() => handleDelete(item.id)}
                        style={{
                          border: "none",
                          background: "#fee2e2",
                          padding: 8,
                          borderRadius: 8,
                          cursor: "pointer",
                        }}
                      >
                        <Trash2 size={16} color="#dc2626" />
                      </button>
                    </div>
                  </div>

                  {item.remark && (
                    <div
                      style={{
                        fontSize: 13,
                        color: "#475569",
                        background: "#f8fafc",
                        padding: "6px 10px",
                        borderRadius: 6,
                        marginBottom: 8,
                      }}
                    >
                      {item.remark}
                    </div>
                  )}

                  {/* Quick Qty Stepper */}
                  <div
                    style={{
                      display: "flex",
                      alignItems: "center",
                      justifyContent: "space-between",
                      borderTop: "1px solid #f1f5f9",
                      paddingTop: 8,
                    }}
                  >
                    <span style={{ fontSize: 13, color: "#64748b" }}>
                      Quantity
                    </span>
                    <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                      <button
                        onClick={() => handleQuickQty(item, -1)}
                        style={{
                          width: 32,
                          height: 32,
                          borderRadius: 8,
                          border: "1px solid #cbd5e1",
                          background: "#fff",
                          fontSize: 18,
                          fontWeight: 700,
                          cursor: "pointer",
                        }}
                      >
                        -
                      </button>
                      <span
                        style={{
                          fontWeight: 800,
                          fontSize: 16,
                          minWidth: 28,
                          textAlign: "center",
                        }}
                      >
                        {item.qty}
                      </span>
                      <button
                        onClick={() => handleQuickQty(item, 1)}
                        style={{
                          width: 32,
                          height: 32,
                          borderRadius: 8,
                          border: "1px solid #cbd5e1",
                          background: "#fff",
                          fontSize: 18,
                          fontWeight: 700,
                          cursor: "pointer",
                        }}
                      >
                        +
                      </button>
                    </div>
                  </div>
                </div>
              ))
            )}
          </>
        )}

        {/* EXPORT TAB */}
        {activeTab === "export" && (
          <>
            {/* Option A: Export All */}
            <div style={styles.card}>
              <div style={{ fontWeight: 700, fontSize: 16, marginBottom: 4 }}>
                Option A: Export All Data
              </div>
              <div style={{ fontSize: 13, color: "#64748b", marginBottom: 12 }}>
                Download all <b>{items.length}</b> rack entries into one Excel
                (.xlsx) file.
              </div>
              <button
                style={styles.btnSuccess}
                onClick={() => downloadExcel(items, "RackFlow_ALL")}
              >
                <Download size={18} /> Download All (.xlsx)
              </button>
            </div>

            {/* Option B: Selective Export */}
            <div style={styles.card}>
              <div style={{ fontWeight: 700, fontSize: 16, marginBottom: 10 }}>
                Option B: Selective Export
              </div>

              <div
                style={{
                  display: "grid",
                  gridTemplateColumns: "1fr 1fr",
                  gap: 8,
                  marginBottom: 8,
                }}
              >
                <select
                  style={styles.input}
                  value={exportRack}
                  onChange={(e) => setExportRack(e.target.value)}
                >
                  <option value="ALL">All Racks</option>
                  {DEFAULT_RACKS.map((r) => (
                    <option key={r} value={r}>
                      Rack {r}
                    </option>
                  ))}
                </select>
                <select
                  style={styles.input}
                  value={exportLevel}
                  onChange={(e) => setExportLevel(e.target.value)}
                >
                  <option value="ALL">All Levels</option>
                  {allLevels.map((l) => (
                    <option key={l} value={l}>
                      Level {l}
                    </option>
                  ))}
                </select>
              </div>

              <div
                style={{
                  display: "grid",
                  gridTemplateColumns: "1fr 1fr",
                  gap: 8,
                  marginBottom: 8,
                }}
              >
                <input
                  type="date"
                  style={styles.input}
                  value={exportDateFrom}
                  onChange={(e) => setExportDateFrom(e.target.value)}
                />
                <input
                  type="date"
                  style={styles.input}
                  value={exportDateTo}
                  onChange={(e) => setExportDateTo(e.target.value)}
                />
              </div>

              <input
                style={{ ...styles.input, marginBottom: 10 }}
                placeholder="Filter by Name, Part Code, or Location..."
                value={exportSearch}
                onChange={(e) => setExportSearch(e.target.value)}
              />

              <div
                style={{
                  display: "flex",
                  justifyContent: "space-between",
                  alignItems: "center",
                  marginBottom: 8,
                  fontSize: 13,
                }}
              >
                <button
                  onClick={toggleSelectAllFiltered}
                  style={{
                    border: "none",
                    background: "none",
                    color: "#2563eb",
                    fontWeight: 600,
                    cursor: "pointer",
                    display: "flex",
                    alignItems: "center",
                    gap: 4,
                  }}
                >
                  <CheckSquare size={16} /> Select / Unselect Filtered (
                  {exportFilteredItems.length})
                </button>
                <span style={{ color: "#64748b" }}>
                  Checked: <b>{selectedIds.length}</b>
                </span>
              </div>

              {/* Selectable Rows */}
              <div
                style={{
                  maxHeight: 220,
                  overflowY: "auto",
                  border: "1px solid #e2e8f0",
                  borderRadius: 8,
                  marginBottom: 12,
                }}
              >
                {exportFilteredItems.length === 0 ? (
                  <div
                    style={{
                      padding: 16,
                      textAlign: "center",
                      fontSize: 13,
                      color: "#64748b",
                    }}
                  >
                    No matching items
                  </div>
                ) : (
                  exportFilteredItems.map((it) => {
                    const checked = selectedIds.includes(it.id);
                    return (
                      <div
                        key={it.id}
                        onClick={() => toggleSelect(it.id)}
                        style={{
                          display: "flex",
                          alignItems: "center",
                          gap: 10,
                          padding: "8px 10px",
                          borderBottom: "1px solid #f1f5f9",
                          cursor: "pointer",
                          background: checked ? "#eff6ff" : "#fff",
                        }}
                      >
                        {checked ? (
                          <CheckSquare size={18} color="#2563eb" />
                        ) : (
                          <Square size={18} color="#94a3b8" />
                        )}
                        <div style={{ flex: 1 }}>
                          <div style={{ fontSize: 13, fontWeight: 600 }}>
                            {it.locationCode} — {it.name}
                          </div>
                          <div style={{ fontSize: 11, color: "#64748b" }}>
                            {it.partCode} • Qty: {it.qty} • {it.date}
                          </div>
                        </div>
                      </div>
                    );
                  })
                )}
              </div>

              <button
                style={{ ...styles.btnPrimary, width: "100%", justifyContent: "center" }}
                onClick={() => {
                  const rows =
                    selectedIds.length > 0
                      ? items.filter((i) => selectedIds.includes(i.id))
                      : exportFilteredItems;
                  downloadExcel(rows, "RackFlow_SELECTED");
                }}
              >
                <Download size={18} />{" "}
                {selectedIds.length > 0
                  ? `Download Checked (${selectedIds.length}) .xlsx`
                  : `Download Filtered (${exportFilteredItems.length}) .xlsx`}
              </button>
            </div>
          </>
        )}
      </div>

      {/* FLOATING ADD BUTTON */}
      {activeTab === "inventory" && (
        <button
          onClick={openAddForm}
          style={{
            position: "fixed",
            bottom: 72,
            right: 18,
            background: "#2563eb",
            color: "#fff",
            border: "none",
            borderRadius: 28,
            padding: "13px 18px",
            fontWeight: 700,
            fontSize: 14,
            boxShadow: "0 4px 12px rgba(37,99,235,0.4)",
            display: "flex",
            alignItems: "center",
            gap: 6,
            cursor: "pointer",
            zIndex: 30,
          }}
        >
          <Plus size={20} /> Add Item
        </button>
      )}

      {/* BOTTOM NAVIGATION */}
      <nav
        style={{
          position: "fixed",
          bottom: 0,
          left: 0,
          right: 0,
          background: "#fff",
          borderTop: "1px solid #e2e8f0",
          display: "grid",
          gridTemplateColumns: "1fr 1fr",
          zIndex: 25,
        }}
      >
        <button
          onClick={() => setActiveTab("inventory")}
          style={{
            padding: "12px 0",
            border: "none",
            background: "none",
            cursor: "pointer",
            color: activeTab === "inventory" ? "#2563eb" : "#64748b",
            fontWeight: activeTab === "inventory" ? 700 : 500,
            display: "flex",
            flexDirection: "column",
            alignItems: "center",
            gap: 3,
            fontSize: 12,
          }}
        >
          <Layers size={20} /> Inventory
        </button>
        <button
          onClick={() => setActiveTab("export")}
          style={{
            padding: "12px 0",
            border: "none",
            background: "none",
            cursor: "pointer",
            color: activeTab === "export" ? "#2563eb" : "#64748b",
            fontWeight: activeTab === "export" ? 700 : 500,
            display: "flex",
            flexDirection: "column",
            alignItems: "center",
            gap: 3,
            fontSize: 12,
          }}
        >
          <Download size={20} /> Export Excel
        </button>
      </nav>

      {/* ADD / EDIT MODAL */}
      {isFormOpen && (
        <div
          style={{
            position: "fixed",
            inset: 0,
            background: "rgba(15,23,42,0.5)",
            display: "flex",
            alignItems: "flex-end",
            justifyContent: "center",
            zIndex: 50,
          }}
        >
          <form
            onSubmit={handleSave}
            style={{
              background: "#fff",
              width: "100%",
              maxWidth: 520,
              borderRadius: "16px 16px 0 0",
              padding: 18,
              maxHeight: "92vh",
              overflowY: "auto",
            }}
          >
            <div
              style={{
                display: "flex",
                justifyContent: "space-between",
                alignItems: "center",
                marginBottom: 12,
              }}
            >
              <div style={{ fontWeight: 700, fontSize: 18 }}>
                {editingId ? "Edit Rack Item" : "Add Rack Item"}
              </div>
              <button
                type="button"
                onClick={() => setIsFormOpen(false)}
                style={{ border: "none", background: "none", cursor: "pointer" }}
              >
                <X size={22} />
              </button>
            </div>

            <div style={{ marginBottom: 12 }}>
              <span style={{ ...styles.badge, fontSize: 14 }}>
                Location: {generatedCode}
              </span>
            </div>

            <div
              style={{
                display: "grid",
                gridTemplateColumns: "1fr 1fr 1fr",
                gap: 8,
                marginBottom: 10,
              }}
            >
              <div>
                <label style={{ fontSize: 12, fontWeight: 600 }}>Rack</label>
                <input
                  list="rack-list"
                  style={styles.input}
                  value={form.rack}
                  onChange={(e) => setForm({ ...form, rack: e.target.value })}
                  required
                />
                <datalist id="rack-list">
                  {DEFAULT_RACKS.map((r) => (
                    <option key={r} value={r} />
                  ))}
                </datalist>
              </div>
              <div>
                <label style={{ fontSize: 12, fontWeight: 600 }}>Level</label>
                <input
                  list="level-list"
                  style={styles.input}
                  placeholder="A-G or custom"
                  value={form.level}
                  onChange={(e) => {
                    const newLevel = e.target.value.toUpperCase();
                    setForm({
                      ...form,
                      level: newLevel,
                      shelf: newLevel ? `${newLevel}1` : form.shelf,
                    });
                  }}
                  required
                />
                <datalist id="level-list">
                  {DEFAULT_LEVELS.map((l) => (
                    <option key={l} value={l} />
                  ))}
                </datalist>
              </div>
              <div>
                <label style={{ fontSize: 12, fontWeight: 600 }}>Shelf</label>
                <input
                  list="shelf-list"
                  style={styles.input}
                  value={form.shelf}
                  onChange={(e) => setForm({ ...form, shelf: e.target.value })}
                  required
                />
                <datalist id="shelf-list">
                  {shelfOptions.map((s) => (
                    <option key={s} value={s} />
                  ))}
                </datalist>
              </div>
            </div>

            <div style={{ marginBottom: 10 }}>
              <label style={{ fontSize: 12, fontWeight: 600 }}>Item Name *</label>
              <input
                style={styles.input}
                placeholder="e.g. Bearing 6204"
                value={form.name}
                onChange={(e) => setForm({ ...form, name: e.target.value })}
                required
              />
            </div>

            <div
              style={{
                display: "grid",
                gridTemplateColumns: "1fr 1fr",
                gap: 8,
                marginBottom: 10,
              }}
            >
              <div>
                <label style={{ fontSize: 12, fontWeight: 600 }}>Part Code</label>
                <input
                  style={styles.input}
                  placeholder="e.g. BRG-6204"
                  value={form.partCode}
                  onChange={(e) => setForm({ ...form, partCode: e.target.value })}
                />
              </div>
              <div>
                <label style={{ fontSize: 12, fontWeight: 600 }}>Date</label>
                <input
                  type="date"
                  style={styles.input}
                  value={form.date}
                  onChange={(e) => setForm({ ...form, date: e.target.value })}
                />
              </div>
            </div>

            <div style={{ marginBottom: 10 }}>
              <label style={{ fontSize: 12, fontWeight: 600 }}>Quantity</label>
              <input
                type="number"
                min="0"
                style={styles.input}
                value={form.qty}
                onChange={(e) => setForm({ ...form, qty: e.target.value })}
              />
            </div>

            <div style={{ marginBottom: 14 }}>
              <label style={{ fontSize: 12, fontWeight: 600 }}>Remark</label>
              <input
                style={styles.input}
                placeholder="Optional note..."
                value={form.remark}
                onChange={(e) => setForm({ ...form, remark: e.target.value })}
              />
            </div>

            <button
              type="submit"
              style={{
                ...styles.btnPrimary,
                width: "100%",
                justifyContent: "center",
                padding: 13,
                fontSize: 15,
              }}
            >
              {editingId ? "Update Item" : "Save Item"}
            </button>
          </form>
        </div>
      )}
    </div>
  );
}