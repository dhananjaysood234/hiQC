import React, { useState, useCallback, useMemo, useEffect, useRef } from 'react';
import { Search, Eye, EyeOff, Shield, Filter, LockOpen, Underline } from 'lucide-react';
import * as XLSX from 'xlsx';

const generateId = () => `${Date.now()}-${Math.random().toString(36).substr(2, 9)}`;
const STORAGE_KEY = 'hiqc_pm_v11';
// Team shared data lives in GitLab repo under public/data/team-data.json
const TEAM_DATA_URL = `${import.meta.env.BASE_URL}data/team-data.json`;

async function fetchTeamData() {
  // cache-bust to avoid stale Pages caching
  const url = `${TEAM_DATA_URL}?t=${Date.now()}`;
  const res = await fetch(url, { cache: 'no-store' });
  if (!res.ok) throw new Error(`Failed to load team data: ${res.status} ${res.statusText}`);

  const json = await res.json();
  // If file is empty {} or missing expected shape, return null (use local fallback)
  if (!json || typeof json !== 'object' || Array.isArray(json) || !json.products) return null;
  return json;
}

function downloadJson(filename, data, mime = 'application/json') {
  const blob = new Blob([data], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  a.click();
  URL.revokeObjectURL(url);
}

function loadSavedData() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw);
    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) return null;
    if (!parsed.products) return null;
    return parsed;
  } catch {
    return null;
  }
}

// Default schema
const DEFAULT_DATA = {
  products: [
    {
      id: generateId(),
      productFamily: 'All',
      name: '25823',
      revision: 'D',
      electronicProcedure: {
        name: 'EP-25823',
        revision: '1',
      },
      samplingRequirements: [],
      dataPoints: [],
      limits: [],
      values: [],
    },
  ],
};

export default function HiQCProductManager() {
  // --- State ---
  const [data, setData] = useState(() => loadSavedData() || DEFAULT_DATA);

  const [activeView, setActiveView] = useState('main'); // 'main' | 'settings'
  const [settingsUnlocked, setSettingsUnlocked] = useState(false);
  const [showPasswordDialog, setShowPasswordDialog] = useState(false);
  const [passwordInput, setPasswordInput] = useState('');
  const [passwordError, setPasswordError] = useState('');

  // Common objects unlock (optional)
  const [selectedCommonType, setSelectedCommonType] = useState('aqlLevels');
  const [selectedCommonId, setSelectedCommonId] = useState(null);
  const [commonPath, setCommonPath] = useState(null);
  const [commonObjectsUnlocked, setCommonObjectsUnlocked] = useState(false);
  const [showCommonPwDialog, setShowCommonPwDialog] = useState(false);
  const [commonPwInput, setCommonPwInput] = useState('');
  const [commonPwError, setCommonPwError] = useState('');

  const [selectedFamily, setSelectedFamily] = useState('All');
  const [productSearch, setProductSearch] = useState('');
  const [selectedProductId, setSelectedProductId] = useState(null);

  const [selectedItemType, setSelectedItemType] = useState(null); // 'sampling' | 'dataPoint' | 'limit' | 'value' | 'procedure'
  const [selectedItemId, setSelectedItemId] = useState(null);

  const [expandedNodes, setExpandedNodes] = useState({}); // tree expand state

  // Modal to add tasks
  const [taskListModal, setTaskListModal] = useState({ open: false, productId: null });

  // toast
  const [toast, setToast] = useState(null); // {message, type}
  const toastTimerRef = useRef(null);

  // --- Persistence (personal) ---
  useEffect(() => {
    // Personal (per-device) persistence
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(data));
    } catch (e) {
      // ignore (private mode / storage blocked)
    }
  }, [data]);

  const selectedProduct = useMemo(
    () => data.products.find((p) => p.id === selectedProductId),
    [data.products, selectedProductId]
  );

  const epRevision = selectedProduct?.electronicProcedure?.revision || '1';

  const showToast = useCallback((msg, type = 'success') => {
    setToast({ message: msg, type });
    if (toastTimerRef.current) clearTimeout(toastTimerRef.current);
    toastTimerRef.current = setTimeout(() => setToast(null), 3000);
  }, []);

  // --- Team shared storage (GitLab Pages JSON) ---
  // NOTE: This app can *read* a shared JSON file from GitLab Pages.
  // To "save" team changes, download team-data.json from the app and upload/commit it to the repo at: public/data/team-data.json

  const getTeamUpdatedAt = (obj) => {
    if (!obj || typeof obj !== 'object') return 0;
    const v = obj._teamUpdatedAt || obj.teamUpdatedAt || obj.updatedAt || obj.lastUpdatedAt;
    const t = Date.parse(v);
    return Number.isFinite(t) ? t : 0;
  };

  const withTeamUpdatedAt = (obj) => ({
    ...(obj || {}),
    _teamUpdatedAt: new Date().toISOString(),
  });

  const downloadTeamDataJson = () => {
    const payload = JSON.stringify(withTeamUpdatedAt(data), null, 2);
    downloadJson('team-data.json', payload, 'application/json');
    showToast(
      'Downloaded team-data.json. Upload/commit it to GitLab at public/data/team-data.json to share with the team.',
      'success'
    );
  };

  const refreshFromTeamData = useCallback(async () => {
    try {
      const team = await fetchTeamData();
      if (!team) {
        showToast(
          'No team-data.json found (or invalid). Put it in GitLab at public/data/team-data.json and deploy Pages.',
          'error'
        );
        return;
      }
      setData((prev) => {
        // Prefer whichever is newer (by _teamUpdatedAt). If missing, prefer team (shared source of truth).
        const prevT = getTeamUpdatedAt(prev);
        const teamT = getTeamUpdatedAt(team);
        if (!prevT && teamT) return team;
        if (!teamT && prevT) return prev;
        return teamT >= prevT ? team : prev;
      });
      showToast('Refreshed data from team-data.json.', 'success');
    } catch (e) {
      showToast('Failed to refresh from team-data.json.', 'error');
    }
  }, [showToast]);

  // Auto-refresh once on load (non-blocking)
  useEffect(() => {
    refreshFromTeamData();
  }, [refreshFromTeamData]);

  const toggleNode = useCallback((id) => setExpandedNodes((p) => ({ ...p, [id]: !p[id] })), []);

  // --- Helpers ---
  const updateProduct = useCallback((productId, updater) => {
    setData((prev) => {
      const products = prev.products.map((p) => {
        if (p.id !== productId) return p;
        const updated = typeof updater === 'function' ? updater(p) : { ...p, ...updater };
        return updated;
      });
      return { ...prev, products };
    });
  }, []);

  const updateSelectedProduct = useCallback(
    (updater) => {
      if (!selectedProductId) return;
      updateProduct(selectedProductId, updater);
    },
    [selectedProductId, updateProduct]
  );

  const deleteItemFromSelectedProduct = useCallback(() => {
    if (!selectedProductId || !selectedItemType || !selectedItemId) return;

    const keyMap = {
      sampling: 'samplingRequirements',
      dataPoint: 'dataPoints',
      limit: 'limits',
      value: 'values',
    };

    const key = keyMap[selectedItemType];
    if (!key) return;

    updateSelectedProduct((p) => {
      const arr = Array.isArray(p[key]) ? p[key] : [];
      const next = arr.filter((x) => x.id !== selectedItemId);
      return { ...p, [key]: next };
    });

    setSelectedItemId(null);
    setSelectedItemType(null);
    showToast('Item deleted', 'success');
  }, [selectedProductId, selectedItemType, selectedItemId, updateSelectedProduct, showToast]);

  // --- Product filters ---
  const filteredProducts = useMemo(() => {
    let prods = selectedFamily === 'All' ? data.products : data.products.filter((p) => p.productFamily === selectedFamily);
    if (productSearch.trim()) {
      const search = productSearch.toLowerCase();
      prods = prods.filter(
        (p) =>
          (p.name || '').toLowerCase().includes(search) ||
          (p.revision || '').toLowerCase().includes(search) ||
          (p.productFamily || '').toLowerCase().includes(search)
      );
    }
    return prods;
  }, [data.products, selectedFamily, productSearch]);

  const families = useMemo(() => {
    const set = new Set(data.products.map((p) => p.productFamily || ''));
    const arr = ['All', ...Array.from(set).filter(Boolean).sort()];
    return arr;
  }, [data.products]);

  // --- UI: Import/Export ---
  const handleImportExcel = useCallback(
    async (file) => {
      try {
        const buf = await file.arrayBuffer();
        const wb = XLSX.read(buf, { type: 'array' });
        const first = wb.SheetNames[0];
        const ws = wb.Sheets[first];
        const json = XLSX.utils.sheet_to_json(ws, { defval: '' });

        // You can adapt parsing logic as needed. For now, store raw rows under selected product as values.
        if (!selectedProductId) {
          showToast('Select a product before importing.', 'error');
          return;
        }

        updateSelectedProduct((p) => {
          const existing = Array.isArray(p.values) ? p.values : [];
          const imported = json.map((row) => ({
            id: generateId(),
            type: 'importedRow',
            row,
          }));
          return { ...p, values: [...existing, ...imported] };
        });

        showToast('Imported Excel into Values (raw rows).', 'success');
      } catch (e) {
        showToast('Import failed.', 'error');
      }
    },
    [selectedProductId, updateSelectedProduct, showToast]
  );

  const handleExportJson = useCallback(() => {
    const payload = JSON.stringify(data, null, 2);
    downloadJson('hiqc-data.json', payload, 'application/json');
    showToast('Exported JSON.', 'success');
  }, [data, showToast]);

  const handleImportJson = useCallback(
    async (file) => {
      try {
        const txt = await file.text();
        const parsed = JSON.parse(txt);
        if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed) || !parsed.products) {
          showToast('Invalid JSON format.', 'error');
          return;
        }
        setData(parsed);
        showToast('Imported JSON.', 'success');
      } catch (e) {
        showToast('Import JSON failed.', 'error');
      }
    },
    [showToast]
  );

  // --- Unlock settings ---
  const handleOpenSettings = useCallback(() => {
    if (settingsUnlocked) {
      setActiveView('settings');
    } else {
      setShowPasswordDialog(true);
      setPasswordInput('');
      setPasswordError('');
    }
  }, [settingsUnlocked]);

  const handleUnlock = useCallback(() => {
    const expected = 'admin123';
    if (passwordInput === expected) {
      setSettingsUnlocked(true);
      setShowPasswordDialog(false);
      setActiveView('settings');
      showToast('Settings unlocked.', 'success');
    } else {
      setPasswordError('Incorrect password.');
    }
  }, [passwordInput, showToast]);

  const handleCommonUnlock = useCallback(() => {
    const expected = 'admin123';
    if (commonPwInput === expected) {
      setCommonObjectsUnlocked(true);
      setShowCommonPwDialog(false);
      showToast('Common objects unlocked.', 'success');
    } else {
      setCommonPwError('Incorrect password.');
    }
  }, [commonPwInput, showToast]);

  // --- Render pieces ---
  const Header = () => (
    <div className="flex items-center justify-between gap-3 py-4">
      <div className="flex items-center gap-3">
        <div className="flex items-center gap-2">
          <div className="text-red-500 font-semibold text-xl tracking-wide">Penumbra</div>
          <div className="text-red-500 font-semibold text-xl">Ⓟ</div>
        </div>
        <div className="h-6 w-px bg-slate-700/60" />
        <div>
          <div className="text-white text-xl font-semibold leading-tight">hiQC Product Manager</div>
          <div className="text-slate-400 text-sm">Mendix–Opcenter hiQC Data</div>
        </div>
      </div>

      <div className="flex items-center gap-2">
        <div className="text-slate-400 text-sm hidden sm:block">Auto-save</div>

        <button
          onClick={handleOpenSettings}
          className="px-3 py-2 rounded-lg bg-slate-700/40 hover:bg-slate-700 text-white text-sm flex items-center gap-2"
          type="button"
        >
          <LockOpen className="w-4 h-4" />
          Settings
        </button>

        <label className="px-3 py-2 rounded-lg bg-slate-700/40 hover:bg-slate-700 text-white text-sm flex items-center gap-2 cursor-pointer">
          <input
            type="file"
            accept=".json"
            className="hidden"
            onChange={(e) => {
              const f = e.target.files?.[0];
              if (f) handleImportJson(f);
              e.target.value = '';
            }}
          />
          Import
        </label>

        <button
          onClick={handleExportJson}
          className="px-3 py-2 rounded-lg bg-slate-700/40 hover:bg-slate-700 text-white text-sm flex items-center gap-2"
          type="button"
        >
          Export ({data.products.length})
        </button>
      </div>
    </div>
  );

  const renderLeftPanel = () => (
    <div className="space-y-4">
      <div className="rounded-2xl border border-slate-700/50 bg-slate-800/40 p-4">
        <div className="flex items-center gap-2 text-white font-semibold mb-3">
          <Filter className="w-4 h-4" />
          Product Family
        </div>

        <div className="space-y-2">
          {families.map((fam) => (
            <button
              key={fam}
              onClick={() => setSelectedFamily(fam)}
              className={[
                'w-full text-left px-3 py-2 rounded-lg text-sm',
                selectedFamily === fam ? 'bg-red-500/20 text-white border border-red-500/40' : 'bg-slate-900/30 text-slate-300 hover:bg-slate-900/50',
              ].join(' ')}
              type="button"
            >
              {fam}
            </button>
          ))}
        </div>
      </div>

      <div className="rounded-2xl border border-slate-700/50 bg-slate-800/40 p-4">
        <div className="text-white font-semibold mb-2">Products</div>

        <div className="flex items-center gap-2 mb-3">
          <Search className="w-4 h-4 text-slate-400" />
          <input
            value={productSearch}
            onChange={(e) => setProductSearch(e.target.value)}
            placeholder="Search products…"
            className="w-full bg-slate-900/40 border border-slate-700/50 rounded-lg px-3 py-2 text-sm text-white placeholder:text-slate-500"
          />
        </div>

        <div className="space-y-2 max-h-[280px] overflow-auto pr-1">
          {filteredProducts.map((p) => (
            <button
              key={p.id}
              onClick={() => {
                setSelectedProductId(p.id);
                setSelectedItemType(null);
                setSelectedItemId(null);
              }}
              className={[
                'w-full text-left px-3 py-3 rounded-xl border',
                selectedProductId === p.id
                  ? 'bg-slate-900/60 border-red-500/40 text-white'
                  : 'bg-slate-900/30 border-slate-700/40 text-slate-300 hover:bg-slate-900/50',
              ].join(' ')}
              type="button"
            >
              <div className="text-sm font-semibold">{p.name || 'Unnamed'}</div>
              <div className="text-xs text-slate-400">Rev: {p.revision || '-'}</div>
            </button>
          ))}
        </div>

        <button
          onClick={() => {
            const newP = {
              id: generateId(),
              productFamily: selectedFamily === 'All' ? 'Unassigned' : selectedFamily,
              name: '',
              revision: '',
              electronicProcedure: { name: '', revision: '1' },
              samplingRequirements: [],
              dataPoints: [],
              limits: [],
              values: [],
            };
            setData((prev) => ({ ...prev, products: [...prev.products, newP] }));
            setSelectedProductId(newP.id);
            showToast('Product added.', 'success');
          }}
          className="w-full mt-3 px-3 py-2 rounded-xl border border-slate-700/50 bg-slate-900/30 hover:bg-slate-900/50 text-red-400 flex items-center gap-2 justify-center"
          type="button"
        >
          <span className="text-lg leading-none">＋</span> Add Product
        </button>
      </div>
    </div>
  );

  const renderTree = () => {
    if (!selectedProduct) {
      return (
        <div className="rounded-2xl border border-slate-700/50 bg-slate-800/40 p-6 min-h-[240px] flex items-center justify-center">
          <div className="text-slate-400">Select a product</div>
        </div>
      );
    }

    const nodes = [
      { type: 'procedure', label: `Electronic Procedure (Rev ${epRevision})`, id: 'procedureRoot' },
      { type: 'sampling', label: 'Sampling Requirements', id: 'samplingRoot', items: selectedProduct.samplingRequirements || [] },
      { type: 'dataPoint', label: 'Data Points', id: 'dataPointRoot', items: selectedProduct.dataPoints || [] },
      { type: 'limit', label: 'Limits', id: 'limitRoot', items: selectedProduct.limits || [] },
      { type: 'value', label: 'Values', id: 'valueRoot', items: selectedProduct.values || [] },
    ];

    return (
      <div className="rounded-2xl border border-slate-700/50 bg-slate-800/40 p-4">
        <div className="text-white font-semibold mb-3">Modeling Objects</div>

        <div className="space-y-2">
          {nodes.map((n) => {
            const isOpen = expandedNodes[n.id];
            const hasChildren = Array.isArray(n.items) && n.items.length > 0;

            return (
              <div key={n.id} className="rounded-xl border border-slate-700/40 bg-slate-900/30">
                <button
                  onClick={() => {
                    if (n.type === 'procedure') {
                      setSelectedItemType('procedure');
                      setSelectedItemId('procedure');
                      setExpandedNodes((p) => ({ ...p, [n.id]: true }));
                      return;
                    }
                    toggleNode(n.id);
                    setSelectedItemType(null);
                    setSelectedItemId(null);
                  }}
                  className="w-full px-3 py-2 flex items-center justify-between text-left text-white"
                  type="button"
                >
                  <span className="text-sm font-semibold">{n.label}</span>
                  <span className="text-slate-400 text-xs">{hasChildren ? `${n.items.length}` : ''}</span>
                </button>

                {isOpen && n.type !== 'procedure' && (
                  <div className="px-3 pb-3 space-y-2">
                    {(n.items || []).map((item) => (
                      <button
                        key={item.id}
                        onClick={() => {
                          setSelectedItemType(n.type);
                          setSelectedItemId(item.id);
                        }}
                        className={[
                          'w-full text-left px-3 py-2 rounded-lg border text-sm',
                          selectedItemId === item.id ? 'border-red-500/40 bg-red-500/10 text-white' : 'border-slate-700/40 bg-slate-900/40 text-slate-300 hover:bg-slate-900/60',
                        ].join(' ')}
                        type="button"
                      >
                        {item.name || item.label || item.id}
                      </button>
                    ))}

                    <button
                      onClick={() => {
                        const newItem = { id: generateId(), name: '' };
                        const keyMap = {
                          sampling: 'samplingRequirements',
                          dataPoint: 'dataPoints',
                          limit: 'limits',
                          value: 'values',
                        };
                        const key = keyMap[n.type];
                        updateSelectedProduct((p) => {
                          const arr = Array.isArray(p[key]) ? p[key] : [];
                          return { ...p, [key]: [...arr, newItem] };
                        });
                        setSelectedItemType(n.type);
                        setSelectedItemId(newItem.id);
                        showToast('Item added.', 'success');
                      }}
                      className="w-full px-3 py-2 rounded-lg border border-slate-700/40 bg-slate-800/30 hover:bg-slate-800/50 text-red-300 text-sm"
                      type="button"
                    >
                      + Add {n.type}
                    </button>
                  </div>
                )}
              </div>
            );
          })}
        </div>

        <button
          onClick={() => setTaskListModal({ open: true, productId: selectedProductId })}
          className="w-full mt-4 px-3 py-2 rounded-xl border border-slate-700/50 bg-slate-900/30 hover:bg-slate-900/50 text-white text-sm"
          type="button"
        >
          + Add Task List
        </button>
      </div>
    );
  };

  const renderDetails = () => {
    if (!selectedProduct) {
      return (
        <div className="rounded-2xl border border-slate-700/50 bg-slate-800/40 p-6 min-h-[240px] flex items-center justify-center">
          <div className="text-slate-400">Select an item</div>
        </div>
      );
    }

    // Procedure view
    if (selectedItemType === 'procedure') {
      return (
        <div className="rounded-2xl border border-slate-700/50 bg-slate-800/40 p-4">
          <div className="text-white font-semibold mb-3">Electronic Procedure</div>

          <div className="grid grid-cols-2 gap-3">
            <div>
              <div className="text-xs text-slate-400 mb-1">Name</div>
              <input
                value={selectedProduct.electronicProcedure?.name || ''}
                onChange={(e) =>
                  updateSelectedProduct((p) => ({
                    ...p,
                    electronicProcedure: { ...(p.electronicProcedure || {}), name: e.target.value },
                  }))
                }
                className="w-full bg-slate-900/40 border border-slate-700/50 rounded-lg px-3 py-2 text-sm text-white"
              />
            </div>

            <div>
              <div className="text-xs text-slate-400 mb-1">Revision</div>
              <input
                value={selectedProduct.electronicProcedure?.revision || '1'}
                onChange={(e) =>
                  updateSelectedProduct((p) => ({
                    ...p,
                    electronicProcedure: { ...(p.electronicProcedure || {}), revision: e.target.value },
                  }))
                }
                className="w-full bg-slate-900/40 border border-slate-700/50 rounded-lg px-3 py-2 text-sm text-white"
              />
            </div>
          </div>

          <div className="mt-4">
            <div className="text-xs text-slate-400 mb-1">Import Excel</div>
            <input
              type="file"
              accept=".xlsx,.xls"
              onChange={(e) => {
                const f = e.target.files?.[0];
                if (f) handleImportExcel(f);
                e.target.value = '';
              }}
              className="text-sm text-slate-300"
            />
          </div>
        </div>
      );
    }

    // Generic item view
    const keyMap = {
      sampling: 'samplingRequirements',
      dataPoint: 'dataPoints',
      limit: 'limits',
      value: 'values',
    };
    const key = keyMap[selectedItemType];
    const item =
      key && selectedItemId
        ? (selectedProduct[key] || []).find((x) => x.id === selectedItemId) || null
        : null;

    if (!item) {
      return (
        <div className="rounded-2xl border border-slate-700/50 bg-slate-800/40 p-6 min-h-[240px] flex items-center justify-center">
          <div className="text-slate-400">Select an item</div>
        </div>
      );
    }

    return (
      <div className="rounded-2xl border border-slate-700/50 bg-slate-800/40 p-4">
        <div className="flex items-center justify-between gap-3 mb-3">
          <div className="text-white font-semibold">Edit {selectedItemType}</div>
          <button
            onClick={deleteItemFromSelectedProduct}
            className="px-3 py-2 rounded-lg bg-red-600/70 hover:bg-red-600 text-white text-sm"
            type="button"
          >
            Delete
          </button>
        </div>

        <div className="space-y-3">
          <div>
            <div className="text-xs text-slate-400 mb-1">Name</div>
            <input
              value={item.name || ''}
              onChange={(e) =>
                updateSelectedProduct((p) => {
                  const arr = Array.isArray(p[key]) ? p[key] : [];
                  const next = arr.map((x) => (x.id === item.id ? { ...x, name: e.target.value } : x));
                  return { ...p, [key]: next };
                })
              }
              className="w-full bg-slate-900/40 border border-slate-700/50 rounded-lg px-3 py-2 text-sm text-white"
            />
          </div>

          <div>
            <div className="text-xs text-slate-400 mb-1">Notes</div>
            <textarea
              value={item.notes || ''}
              onChange={(e) =>
                updateSelectedProduct((p) => {
                  const arr = Array.isArray(p[key]) ? p[key] : [];
                  const next = arr.map((x) => (x.id === item.id ? { ...x, notes: e.target.value } : x));
                  return { ...p, [key]: next };
                })
              }
              rows={5}
              className="w-full bg-slate-900/40 border border-slate-700/50 rounded-lg px-3 py-2 text-sm text-white"
            />
          </div>
        </div>
      </div>
    );
  };

  const renderSettings = () => (
    <div className="space-y-6">
      <div className="rounded-2xl border border-slate-700/50 bg-slate-800/40 p-4">
        <div className="text-sm font-semibold text-white mb-2">Team shared storage (GitLab)</div>
        <div className="text-xs text-slate-300 mb-3">
          This app reads shared data from <code className="text-slate-200">public/data/team-data.json</code> on GitLab Pages. To share changes,
          download <code className="text-slate-200">team-data.json</code> and upload/commit it to that path (then Pages redeploys).
        </div>
        <div className="flex flex-wrap gap-2">
          <button
            onClick={refreshFromTeamData}
            className="px-3 py-2 rounded-lg bg-slate-700/60 hover:bg-slate-700 text-white text-sm"
            type="button"
          >
            Refresh from team-data.json
          </button>
          <button
            onClick={downloadTeamDataJson}
            className="px-3 py-2 rounded-lg bg-red-600/80 hover:bg-red-600 text-white text-sm"
            type="button"
          >
            Download team-data.json
          </button>
        </div>
      </div>

      <div className="rounded-2xl border border-slate-700/50 bg-slate-800/40 p-4">
        <div className="text-white font-semibold mb-2">Settings & Access</div>
        <div className="text-xs text-slate-400 mb-4">
          Settings are currently <span className="text-green-400">unlocked</span>.
        </div>

        <div className="space-y-3">
          <div className="rounded-xl border border-slate-700/40 bg-slate-900/30 p-3">
            <div className="text-sm text-white font-semibold mb-2">Common Objects</div>
            <div className="text-xs text-slate-400 mb-3">Locked by default. Unlock to edit shared/common reference tables.</div>

            <div className="flex items-center gap-2">
              <button
                onClick={() => {
                  if (commonObjectsUnlocked) return;
                  setShowCommonPwDialog(true);
                  setCommonPwInput('');
                  setCommonPwError('');
                }}
                className="px-3 py-2 rounded-lg bg-slate-700/60 hover:bg-slate-700 text-white text-sm flex items-center gap-2"
                type="button"
              >
                <Shield className="w-4 h-4" />
                {commonObjectsUnlocked ? 'Unlocked' : 'Unlock'}
              </button>

              <select
                value={selectedCommonType}
                onChange={(e) => setSelectedCommonType(e.target.value)}
                className="bg-slate-900/40 border border-slate-700/50 rounded-lg px-3 py-2 text-sm text-white"
              >
                <option value="aqlLevels">AQL Levels</option>
                <option value="samplePlans">Sample Plans</option>
                <option value="attributes">Attributes</option>
              </select>
            </div>

            <div className="mt-3 text-xs text-slate-400">
              Selected: <span className="text-slate-200">{selectedCommonType}</span>
            </div>
          </div>

          <button
            onClick={() => setActiveView('main')}
            className="px-3 py-2 rounded-lg bg-slate-700/60 hover:bg-slate-700 text-white text-sm"
            type="button"
          >
            Back to App
          </button>
        </div>
      </div>
    </div>
  );

  return (
    <div className="min-h-screen bg-slate-900 text-slate-100">
      <div className="max-w-[1200px] mx-auto px-4">
        <Header />

        {activeView === 'settings' ? (
          renderSettings()
        ) : (
          <div className="grid grid-cols-1 lg:grid-cols-12 gap-4">
            <div className="lg:col-span-3">{renderLeftPanel()}</div>
            <div className="lg:col-span-4">{renderTree()}</div>
            <div className="lg:col-span-5">{renderDetails()}</div>
          </div>
        )}
      </div>

      {/* Password dialog */}
      {showPasswordDialog && (
        <div className="fixed inset-0 z-50 flex items-center justify-center">
          <div className="absolute inset-0 bg-slate-900/80 backdrop-blur-sm" onClick={() => setShowPasswordDialog(false)} />
          <div className="relative bg-slate-800 rounded-xl shadow-2xl border border-red-500/20 w-full max-w-md p-6">
            <div className="flex items-center gap-3 mb-4">
              <div className="p-2 bg-red-500/20 rounded-lg">
                <Shield className="w-6 h-6 text-red-400" />
              </div>
              <div>
                <div className="text-lg font-semibold text-white">Settings Access</div>
                <div className="text-xs text-slate-400">Enter password to unlock</div>
              </div>
            </div>

            <div className="space-y-3">
              <div className="relative">
                <input
                  type="password"
                  value={passwordInput}
                  onChange={(e) => {
                    setPasswordInput(e.target.value);
                    setPasswordError('');
                  }}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') handleUnlock();
                  }}
                  placeholder="Enter password"
                  autoFocus
                  className="w-full px-3 py-2 bg-slate-900/50 border border-slate-700/50 rounded-lg text-white placeholder:text-slate-500"
                />
              </div>

              {passwordError && <div className="text-red-400 text-sm">{passwordError}</div>}

              <div className="flex gap-2 justify-end">
                <button
                  type="button"
                  onClick={() => setShowPasswordDialog(false)}
                  className="px-4 py-2 rounded-lg bg-slate-700/60 hover:bg-slate-700 text-white text-sm"
                >
                  Cancel
                </button>
                <button
                  type="button"
                  onClick={handleUnlock}
                  className="px-4 py-2 rounded-lg bg-red-600/80 hover:bg-red-600 text-white text-sm"
                >
                  Unlock
                </button>
              </div>

              <div className="text-xs text-slate-500 mt-2">Default: admin123</div>
            </div>
          </div>
        </div>
      )}

      {/* Common objects password dialog */}
      {showCommonPwDialog && (
        <div className="fixed inset-0 z-50 flex items-center justify-center">
          <div className="absolute inset-0 bg-slate-900/80 backdrop-blur-sm" onClick={() => setShowCommonPwDialog(false)} />
          <div className="relative bg-slate-800 rounded-xl shadow-2xl border border-red-500/20 w-full max-w-md p-6">
            <div className="flex items-center gap-3 mb-4">
              <div className="p-2 bg-red-500/20 rounded-lg">
                <Shield className="w-6 h-6 text-red-400" />
              </div>
              <div>
                <div className="text-lg font-semibold text-white">Unlock Common Objects</div>
                <div className="text-xs text-slate-400">Enter password to unlock</div>
              </div>
            </div>

            <div className="space-y-3">
              <div className="relative">
                <input
                  type="password"
                  value={commonPwInput}
                  onChange={(e) => {
                    setCommonPwInput(e.target.value);
                    setCommonPwError('');
                  }}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') handleCommonUnlock();
                  }}
                  placeholder="Enter password"
                  autoFocus
                  className="w-full px-3 py-2 bg-slate-900/50 border border-slate-700/50 rounded-lg text-white placeholder:text-slate-500"
                />
              </div>

              {commonPwError && <div className="text-red-400 text-sm">{commonPwError}</div>}

              <div className="flex gap-2 justify-end">
                <button
                  type="button"
                  onClick={() => setShowCommonPwDialog(false)}
                  className="px-4 py-2 rounded-lg bg-slate-700/60 hover:bg-slate-700 text-white text-sm"
                >
                  Cancel
                </button>
                <button
                  type="button"
                  onClick={handleCommonUnlock}
                  className="px-4 py-2 rounded-lg bg-red-600/80 hover:bg-red-600 text-white text-sm"
                >
                  Unlock
                </button>
              </div>

              <div className="text-xs text-slate-500 mt-2">Default: admin123</div>
            </div>
          </div>
        </div>
      )}

      {/* Toast */}
      {toast && (
        <div className="fixed bottom-6 right-6 z-50">
          <div
            className={[
              'px-4 py-3 rounded-xl shadow-xl border text-sm',
              toast.type === 'success'
                ? 'bg-slate-800 border-green-500/30 text-green-200'
                : 'bg-slate-800 border-red-500/30 text-red-200',
            ].join(' ')}
          >
            {toast.message}
          </div>
        </div>
      )}
    </div>
  );
}
