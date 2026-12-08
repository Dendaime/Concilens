import type { ExtractedImage, ExtractedReceipt, ReconciliationItem } from '../types';

export interface HtmlExportOptions {
  items: ReconciliationItem[];
  allImages: ExtractedImage[];
  minutaMonthsMap: Map<string, string[]>;
  flippedMinutas: Set<string>;
  systemFileName?: string | null;
  selectedCajero?: string;
  filename?: string;
}

interface EmbeddedImage {
  name: string;
  minuta: string;
  dataUrl: string;
}

function resolveReceiptImage(
  receipt: ExtractedReceipt,
  allImages: ExtractedImage[],
  minutaMonthsMap: Map<string, string[]>,
  flippedMinutas: Set<string>
): ExtractedImage | undefined {
  if (
    typeof receipt.resolvedImageIndex === 'number' &&
    allImages[receipt.resolvedImageIndex]
  ) {
    return allImages[receipt.resolvedImageIndex];
  }
  const idMatches = allImages.filter((img) => img.id === receipt.imageId);
  if (idMatches.length === 1) return idMatches[0];
  if (idMatches.length > 1) {
    const key = receipt.minutaFile.toLowerCase();
    const months = minutaMonthsMap.get(key) ?? [];
    const recMonth = receipt.fechaIso?.slice(0, 7) ?? '';
    const monthIdx = recMonth ? months.indexOf(recMonth) : -1;
    let pickIdx = monthIdx >= 0 ? Math.min(monthIdx, idMatches.length - 1) : 0;
    if (flippedMinutas.has(key)) {
      pickIdx = idMatches.length - 1 - pickIdx;
    }
    return idMatches[pickIdx];
  }
  return allImages.find(
    (img) =>
      img.minutaFile.toLowerCase() === receipt.minutaFile.toLowerCase() &&
      img.imageName.toLowerCase() === receipt.imageName.toLowerCase()
  );
}

/**
 * Generates and downloads a 100% self-contained offline interactive HTML report
 * replicating Concilens live consultation: KPIs, tabs, search, cascading Excel-style
 * column filters & sorting, and the full zoom/pan/rotate receipt image modal.
 */
export function exportInteractiveHtmlReport({
  items,
  allImages,
  minutaMonthsMap,
  flippedMinutas,
  systemFileName,
  selectedCajero,
  filename = 'concilens-reporte-interactivo.html',
}: HtmlExportOptions) {
  // Deduplicate embedded images so shared A4 pages are only stored once
  const embeddedImages: EmbeddedImage[] = [];
  const imgRefToIndex = new Map<ExtractedImage, number>();

  const getEmbeddedImgIdx = (receipt: ExtractedReceipt): number | null => {
    const img = resolveReceiptImage(receipt, allImages, minutaMonthsMap, flippedMinutas);
    if (!img) return null;
    const existing = imgRefToIndex.get(img);
    if (existing !== undefined) return existing;
    const nextIdx = embeddedImages.length;
    embeddedImages.push({
      name: img.imageName,
      minuta: img.minutaFile,
      dataUrl: img.dataUrl,
    });
    imgRefToIndex.set(img, nextIdx);
    return nextIdx;
  };

  const serializedItems = items.map((it) => ({
    id: it.id,
    status: it.status,
    reason: it.reason,
    hasDuplicateAlert: it.hasDuplicateAlert,
    duplicateDetails: it.duplicateDetails ?? '',
    auditorNote: it.auditorNote ?? '',
    auditField: it.auditField ?? '',
    systemMovements: it.systemMovements.map((m) => ({
      fecha: m.fecha,
      fechaIso: m.fechaIso,
      numero: m.numero,
      caja: m.caja,
      cajero: m.cajero,
      balance: m.balance,
      razonSocial: m.razonSocial,
      descripcion: m.descripcion,
      total: m.total,
    })),
    receipts: it.receipts.map((r) => ({
      id: r.id,
      minutaFile: r.minutaFile,
      imageName: r.imageName,
      fecha: r.fecha ?? '',
      fechaIso: r.fechaIso ?? '',
      importe: r.importe,
      proveedorOConcepto: r.proveedorOConcepto,
      tipoComprobante: r.tipoComprobante,
      nroComprobante: r.nroComprobante,
      cuit: r.cuit ?? '',
      posicion: r.posicion,
      imgIdx: getEmbeddedImgIdx(r),
    })),
  }));

  const exportedAt = new Date().toLocaleString('es-AR', {
    day: '2-digit',
    month: '2-digit',
    year: 'numeric',
    hour: '2-digit',
    minute: '2-digit',
  });

  const payload = {
    meta: {
      exportedAt,
      systemFileName: systemFileName ?? '',
      selectedCajero: selectedCajero ?? 'TODOS',
      totalImages: embeddedImages.length,
    },
    items: serializedItems,
    images: embeddedImages,
  };

  // Prevent closing </script> tags inside JSON data
  const safeJson = JSON.stringify(payload).replace(/<\/script/gi, '<\\/script');

  const html = `<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>Concilens — Reporte Interactivo de Auditoría</title>
<style>
  :root {
    --bg: #f8fafc;
    --card: #ffffff;
    --border: #e2e8f0;
    --text: #0f172a;
    --muted: #64748b;
    --indigo: #4f46e5;
    --indigo-soft: #eef2ff;
    --teal: #0f766e;
    --teal-soft: #f0fdfa;
    --emerald: #059669;
    --emerald-soft: #ecfdf5;
    --amber: #b45309;
    --amber-soft: #fffbeb;
    --rose: #be123c;
    --rose-soft: #fff1f2;
    --sky: #0369a1;
    --sky-soft: #f0f9ff;
  }
  * { box-sizing: border-box; }
  body {
    margin: 0;
    font-family: Inter, -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
    background: var(--bg);
    color: var(--text);
    font-size: 13px;
    line-height: 1.4;
  }
  .header {
    position: sticky;
    top: 0;
    z-index: 20;
    background: #fff;
    border-bottom: 1px solid var(--border);
    padding: 10px 20px;
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
  }
  .brand { display: flex; align-items: center; gap: 10px; }
  .logo {
    width: 34px; height: 34px; border-radius: 10px;
    background: linear-gradient(135deg, #4f46e5, #6366f1);
    color: #fff; font-weight: 800; font-size: 16px;
    display: flex; align-items: center; justify-content: center;
  }
  .brand h1 { margin: 0; font-size: 15px; font-weight: 700; }
  .brand p { margin: 0; font-size: 11px; color: var(--muted); }
  .meta-badges { display: flex; flex-wrap: wrap; gap: 6px; font-size: 11px; }
  .chip {
    background: #f1f5f9; color: #334155; border: 1px solid var(--border);
    padding: 3px 9px; border-radius: 999px; font-weight: 500;
  }
  .chip.indigo { background: var(--indigo-soft); color: #3730a3; border-color: #c7d2fe; }
  .container { max-width: 1600px; margin: 0 auto; padding: 14px 20px 24px; display: flex; flex-direction: column; gap: 12px; }
  .kpis {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(150px, 1fr));
    gap: 10px;
  }
  .kpi {
    background: var(--card); border: 1px solid var(--border); border-radius: 12px;
    padding: 10px 14px; cursor: pointer; transition: border-color .15s, box-shadow .15s;
  }
  .kpi:hover { border-color: #a5b4fc; box-shadow: 0 2px 8px rgba(79,70,229,.08); }
  .kpi-label { font-size: 11px; color: var(--muted); font-weight: 600; }
  .kpi-val { font-size: 22px; font-weight: 800; margin-top: 2px; font-variant-numeric: tabular-nums; }
  .table-card {
    background: var(--card); border: 1px solid var(--border); border-radius: 14px;
    overflow: hidden; box-shadow: 0 1px 3px rgba(15,23,42,.04);
  }
  .toolbar {
    display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between;
    gap: 8px; padding: 10px 14px; border-bottom: 1px solid var(--border);
  }
  .tabs { display: flex; flex-wrap: wrap; gap: 6px; }
  .tab {
    border: none; background: #f1f5f9; color: #475569;
    padding: 5px 10px; border-radius: 8px; font-size: 12px; font-weight: 600;
    cursor: pointer; transition: .15s;
  }
  .tab:hover { background: #e2e8f0; }
  .tab.active { background: var(--indigo); color: #fff; }
  .search {
    width: 260px; max-width: 100%;
    padding: 6px 10px; border: 1px solid var(--border); border-radius: 8px;
    font-size: 12px; outline: none;
  }
  .search:focus { border-color: var(--indigo); }
  .metabar {
    display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between;
    gap: 8px; padding: 6px 14px; background: #f8fafc; border-bottom: 1px solid #f1f5f9;
    font-size: 11px; color: var(--muted);
  }
  .metabar-left { display: flex; flex-wrap: wrap; align-items: center; gap: 6px; }
  .pill-btn {
    border: none; background: #e0e7ff; color: #3730a3;
    padding: 2px 8px; border-radius: 6px; font-size: 10px; font-weight: 700; cursor: pointer;
  }
  .pill-btn:hover { background: #c7d2fe; }
  .pill-btn.slate { background: #e2e8f0; color: #334155; }
  .table-wrap { max-height: 70vh; overflow: auto; }
  table { width: 100%; border-collapse: collapse; text-align: left; font-size: 12px; }
  thead {
    position: sticky; top: 0; z-index: 10; background: #f8fafc;
    font-size: 10.5px; text-transform: uppercase; letter-spacing: .04em; color: var(--muted);
  }
  th { padding: 9px 10px; border-bottom: 1px solid var(--border); position: relative; white-space: nowrap; }
  th.right, td.right { text-align: right; }
  .th-inner { display: inline-flex; align-items: center; gap: 4px; }
  .col-btn {
    border: none; background: transparent; color: #94a3b8;
    border-radius: 4px; padding: 1px 5px; font-size: 10px; cursor: pointer;
  }
  .col-btn:hover { background: #e2e8f0; color: #334155; }
  .col-btn.active { background: var(--indigo); color: #fff; }
  .popover {
    position: absolute; top: 100%; left: 6px; z-index: 40; margin-top: 4px;
    width: 245px; background: #fff; border: 1px solid var(--border); border-radius: 12px;
    padding: 8px; box-shadow: 0 12px 28px rgba(15,23,42,.16);
    text-transform: none; letter-spacing: normal; font-weight: 400; color: var(--text);
  }
  .popover.align-right { left: auto; right: 6px; }
  .pop-sort { display: flex; flex-direction: column; gap: 2px; border-bottom: 1px solid #f1f5f9; padding-bottom: 6px; margin-bottom: 6px; }
  .pop-sort button {
    border: none; background: transparent; text-align: left; padding: 4px 8px;
    border-radius: 7px; font-size: 11px; color: #334155; cursor: pointer;
    display: flex; justify-content: space-between;
  }
  .pop-sort button:hover { background: #f1f5f9; }
  .pop-sort button.active { background: var(--indigo-soft); color: var(--indigo); font-weight: 700; }
  .pop-search {
    width: 100%; padding: 5px 8px; border: 1px solid var(--border); border-radius: 7px;
    font-size: 11.5px; outline: none; margin-bottom: 6px;
  }
  .pop-search:focus { border-color: var(--indigo); }
  .pop-list { max-height: 190px; overflow-y: auto; display: flex; flex-direction: column; gap: 2px; }
  .pop-opt {
    display: flex; align-items: center; justify-content: space-between; gap: 6px;
    padding: 3px 6px; border-radius: 6px; cursor: pointer; font-size: 11.5px;
  }
  .pop-opt:hover { background: #f1f5f9; }
  .pop-opt-left { display: flex; align-items: center; gap: 6px; min-width: 0; }
  .pop-opt-txt { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .pop-opt-cnt { color: #94a3b8; font-size: 10px; font-variant-numeric: tabular-nums; flex-shrink: 0; }
  .pop-footer {
    margin-top: 6px; padding-top: 6px; border-top: 1px solid #f1f5f9;
    display: flex; justify-content: space-between; align-items: center; font-size: 10.5px;
  }
  .pop-clear { border: none; background: transparent; color: var(--indigo); font-weight: 700; cursor: pointer; font-size: 11px; }
  tbody tr { border-bottom: 1px solid #f1f5f9; cursor: pointer; transition: background .1s; }
  tbody tr:hover { background: rgba(79,70,229,.05) !important; }
  tbody tr.row-validado { background: rgba(22,163,74,.09); box-shadow: inset 3px 0 0 #16a34a; }
  tbody tr.row-revisar { background: rgba(217,119,6,.08); box-shadow: inset 3px 0 0 #d97706; }
  td { padding: 8px 10px; vertical-align: middle; }
  .nowrap { white-space: nowrap; }
  .mono { font-family: ui-monospace, SFMono-Regular, Menlo, monospace; font-size: 11px; }
  .num { font-variant-numeric: tabular-nums; }
  .prov-cell { max-width: 290px; }
  .prov-title { font-weight: 600; color: #1e293b; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .prov-sub { font-size: 10.5px; color: #94a3b8; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .badge {
    display: inline-flex; align-items: center; gap: 4px;
    padding: 2px 8px; border-radius: 999px; font-size: 11px; font-weight: 600; white-space: nowrap;
  }
  .b-validado { background: #059669; color: #fff; }
  .b-conciliado { background: var(--teal-soft); color: var(--teal); border: 1px solid #99f6e4; }
  .b-revisar { background: var(--amber-soft); color: var(--amber); border: 1px solid #fde68a; }
  .b-sin_respaldo { background: var(--rose-soft); color: var(--rose); border: 1px solid #fecdd3; }
  .b-no_registrado { background: var(--sky-soft); color: var(--sky); border: 1px solid #bae6fd; }
  .note-pill {
    display: inline-block; max-width: 175px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;
    padding: 2px 7px; border-radius: 6px; font-size: 10.5px; font-weight: 600;
  }
  .note-conc { background: #fffbeb; color: #92400e; border: 1px solid #fde68a; }
  .note-aud { background: #eef2ff; color: #3730a3; border: 1px solid #c7d2fe; }
  .empty-row { text-align: center; padding: 36px; color: var(--muted); }

  /* Modal */
  .modal-backdrop {
    position: fixed; inset: 0; z-index: 50; background: rgba(15,23,42,.58);
    display: none; align-items: center; justify-content: center; padding: 14px;
  }
  .modal-backdrop.open { display: flex; }
  .modal {
    width: 100%; max-width: 1180px; height: 92vh; background: #fff;
    border-radius: 16px; display: flex; flex-direction: column; overflow: hidden;
    box-shadow: 0 24px 60px rgba(15,23,42,.35);
  }
  .modal-head {
    display: flex; align-items: center; justify-content: space-between; gap: 10px;
    padding: 10px 16px; border-bottom: 1px solid var(--border); background: #f8fafc;
  }
  .modal-title { font-size: 14px; font-weight: 700; margin: 0; }
  .modal-sub { font-size: 11px; color: var(--muted); margin-top: 1px; }
  .modal-nav { display: flex; align-items: center; gap: 8px; }
  .btn {
    border: 1px solid var(--border); background: #fff; color: #334155;
    padding: 5px 10px; border-radius: 8px; font-size: 12px; font-weight: 600; cursor: pointer;
  }
  .btn:hover:not(:disabled) { background: #f1f5f9; }
  .btn:disabled { opacity: .4; cursor: not-allowed; }
  .modal-body { flex: 1; min-height: 0; display: flex; flex-direction: column; gap: 8px; padding: 10px 14px; overflow: hidden; }
  .status-strip {
    display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 8px;
    padding: 6px 10px; background: #f8fafc; border: 1px solid var(--border); border-radius: 10px;
  }
  .match-pills { display: flex; flex-wrap: wrap; gap: 5px; }
  .mpill {
    font-size: 10.5px; font-weight: 700; padding: 2px 8px; border-radius: 999px;
    display: inline-flex; align-items: center; gap: 4px;
  }
  .mp-ok { background: #dcfce7; color: #166534; }
  .mp-warn { background: #fef3c7; color: #92400e; }
  .mp-bad { background: #ffe4e6; color: #9f1239; }
  .cards-2 { display: grid; grid-template-columns: 1fr 1fr; gap: 8px; }
  @media (max-width: 720px) { .cards-2 { grid-template-columns: 1fr; } }
  .info-card {
    background: #f8fafc; border: 1px solid var(--border); border-radius: 10px; padding: 8px 12px;
  }
  .info-card-top { display: flex; justify-content: space-between; align-items: baseline; gap: 8px; }
  .info-tag { font-size: 10px; font-weight: 700; text-transform: uppercase; color: var(--muted); }
  .info-amt { font-size: 14px; font-weight: 800; font-variant-numeric: tabular-nums; }
  .info-line { font-size: 11.5px; color: #334155; margin-top: 2px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .info-line.muted { color: var(--muted); font-size: 11px; }
  .obs-row { display: flex; flex-wrap: wrap; gap: 8px; }
  .obs-box {
    flex: 1; min-width: 220px; padding: 6px 10px; border-radius: 8px; font-size: 11.5px;
  }
  .obs-box.conc { background: #fffbeb; border: 1px solid #fde68a; color: #78350f; }
  .obs-box.aud { background: #eef2ff; border: 1px solid #c7d2fe; color: #312e81; }
  .rec-tabs { display: flex; flex-wrap: wrap; gap: 6px; }
  .viewer {
    flex: 1; min-height: 0; display: flex; flex-direction: column;
    border: 1px solid var(--border); border-radius: 12px; overflow: hidden; background: rgba(15,23,42,.04);
  }
  .viewer-bar {
    display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 8px;
    padding: 6px 12px; background: #fff; border-bottom: 1px solid var(--border); font-size: 11.5px;
  }
  .viewer-tools { display: flex; align-items: center; gap: 5px; }
  .viewer-stage {
    flex: 1; min-height: 0; display: flex; align-items: center; justify-content: center;
    overflow: hidden; position: relative; user-select: none; cursor: grab; padding: 10px;
  }
  .viewer-stage.dragging { cursor: grabbing; }
  .viewer-stage img {
    max-width: 100%; max-height: 100%; object-fit: contain;
    background: #fff; border: 1px solid var(--border); border-radius: 8px;
    box-shadow: 0 4px 16px rgba(15,23,42,.12);
    transform-origin: center center;
    pointer-events: none;
  }
  .no-img { color: #94a3b8; text-align: center; font-size: 12px; }
</style>
</head>
<body>
  <header class="header">
    <div class="brand">
      <div class="logo">C</div>
      <div>
        <h1>Concilens — Reporte Interactivo</h1>
        <p id="metaSub">Consulta offline con filtros, ordenamiento y visor de comprobantes</p>
      </div>
    </div>
    <div class="meta-badges" id="metaBadges"></div>
  </header>

  <main class="container">
    <section class="kpis" id="kpiStrip"></section>

    <section class="table-card">
      <div class="toolbar">
        <div class="tabs" id="tabsBar"></div>
        <input id="globalSearch" class="search" type="text" placeholder="Buscar proveedor, N°, caja, estado u obs…" />
      </div>
      <div class="metabar">
        <div class="metabar-left">
          <span id="showingCount"></span>
          <button id="clearFiltersBtn" class="pill-btn" style="display:none"></button>
          <button id="clearSortBtn" class="pill-btn slate" style="display:none"></button>
        </div>
        <span>Clic en cualquier fila para abrir el comprobante con zoom · Teclas ← / → / Esc</span>
      </div>
      <div class="table-wrap">
        <table>
          <thead><tr id="tableHeadRow"></tr></thead>
          <tbody id="tableBody"></tbody>
        </table>
      </div>
    </section>
  </main>

  <div class="modal-backdrop" id="modalBackdrop">
    <div class="modal" id="modalBox">
      <div class="modal-head">
        <div style="min-width:0">
          <h2 class="modal-title" id="mTitle"></h2>
          <div class="modal-sub" id="mSub"></div>
        </div>
        <div class="modal-nav">
          <button class="btn" id="mPrev">←</button>
          <span id="mCounter" style="font-size:12px;color:#64748b;font-variant-numeric:tabular-nums"></span>
          <button class="btn" id="mNext">→</button>
          <button class="btn" id="mClose">Cerrar</button>
        </div>
      </div>
      <div class="modal-body">
        <div class="status-strip">
          <div id="mBadges" style="display:flex;align-items:center;gap:6px;flex-wrap:wrap"></div>
          <div class="match-pills" id="mMatchPills"></div>
        </div>
        <div class="cards-2" id="mCards"></div>
        <div class="obs-row" id="mObsRow" style="display:none"></div>
        <div class="rec-tabs" id="mRecTabs" style="display:none"></div>
        <div class="viewer">
          <div class="viewer-bar">
            <span id="mImgLabel" style="font-weight:600;color:#334155"></span>
            <div class="viewer-tools">
              <button class="btn" id="vZoomOut" title="Alejar">−</button>
              <span id="vZoomTxt" style="min-width:44px;text-align:center;font-weight:700;font-variant-numeric:tabular-nums">250%</span>
              <button class="btn" id="vZoomIn" title="Acercar">+</button>
              <button class="btn" id="vRotate" title="Rotar 90°">↻ 90°</button>
              <button class="btn" id="vReset" title="Restablecer vista">Reset</button>
            </div>
          </div>
          <div class="viewer-stage" id="vStage"></div>
        </div>
      </div>
    </div>
  </div>

<script id="concilens-data" type="application/json">${safeJson}</script>
<script>
(function() {
  const DATA = JSON.parse(document.getElementById('concilens-data').textContent);
  const ITEMS = DATA.items || [];
  const IMAGES = DATA.images || [];

  const COLS = [
    { key: 'estado', label: 'Estado', sortType: 'text' },
    { key: 'situacion', label: 'Situación', sortType: 'text' },
    { key: 'fecha', label: 'Fecha', sortType: 'date' },
    { key: 'caja', label: 'N° Caja', sortType: 'number' },
    { key: 'numero', label: 'N° Comp.', sortType: 'number' },
    { key: 'proveedor', label: 'Proveedor / Concepto', sortType: 'text' },
    { key: 'importe', label: 'Importe', alignRight: true, sortType: 'number' },
    { key: 'minuta', label: 'Minuta', sortType: 'text' },
    { key: 'observacion', label: 'Obs. Concilens', sortType: 'text' },
    { key: 'auditoria', label: 'Observación Auditoría', sortType: 'text' },
  ];

  const STATUS_LABEL = {
    validado: 'Validado',
    conciliado: 'Conciliado',
    revisar: 'Revisar',
    sin_respaldo: 'Sin respaldo',
    no_registrado: 'No registrado',
  };

  let state = {
    activeTab: 'todos',
    search: '',
    colFilters: Object.fromEntries(COLS.map(c => [c.key, ''])),
    colSelected: Object.fromEntries(COLS.map(c => [c.key, []])),
    openCol: null,
    sort: null, // { key, dir }
    visible: [],
    modalIdx: -1,
    recIdx: 0,
    zoom: 2.5,
    rot: 0,
    panX: 0,
    panY: 0,
  };

  function esc(s) {
    return String(s ?? '').replace(/[&<>"']/g, m => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[m]));
  }
  function fmtARS(v) {
    if (v === null || v === undefined || isNaN(v)) return '—';
    return '$ ' + Number(v).toLocaleString('es-AR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }
  function parseAmt(s) {
    const clean = String(s || '').replace(/[^0-9,.-]/g, '').replace(/\\./g, '').replace(',', '.');
    const n = Number(clean);
    return isNaN(n) ? 0 : n;
  }
  function dmyToIso(s) {
    const m = String(s || '').match(/^(\\d{1,2})\\/(\\d{1,2})\\/(\\d{4})$/);
    if (!m) return '';
    return m[3] + '-' + m[2].padStart(2, '0') + '-' + m[1].padStart(2, '0');
  }
  function getBase(it) {
    if (it.systemMovements.length > 0 && it.receipts.length > 0) return 'conciliado';
    if (it.systemMovements.length > 0) return 'sin_respaldo';
    return 'no_registrado';
  }
  function getAmt(it) {
    const sys = it.systemMovements[0];
    if (sys) return sys.total;
    return it.receipts.reduce((s, r) => s + (r.importe || 0), 0);
  }
  function getColVal(it, key) {
    const sys = it.systemMovements[0];
    const rec = it.receipts[0];
    switch (key) {
      case 'estado': return STATUS_LABEL[getBase(it)];
      case 'situacion': return it.status === 'validado' ? 'Validado' : it.status === 'revisar' ? 'Revisar' : '(Pendiente)';
      case 'fecha': return (sys && sys.fecha) || (rec && rec.fecha) || '(Sin fecha)';
      case 'caja': return (sys && sys.caja) || '(Sin caja)';
      case 'numero': return (sys && sys.numero) || (rec && rec.nroComprobante) || '(Sin número)';
      case 'proveedor': return (sys && (sys.descripcion || sys.razonSocial)) || (rec && rec.proveedorOConcepto) || '(Sin proveedor)';
      case 'importe': return fmtARS(getAmt(it));
      case 'minuta': return rec ? rec.minutaFile : '(Sin minuta)';
      case 'observacion': return it.auditorNote.trim() ? 'Con observación (📝)' : '(Sin observación)';
      case 'auditoria': return it.auditField.trim() ? 'Con nota auditor (✍️)' : '(Vacío)';
    }
    return '';
  }

  function matches(it, excludeCol) {
    const base = getBase(it);
    const isLinked = base === 'conciliado';
    const t = state.activeTab;
    if (t === 'excepciones' && isLinked && it.status !== 'revisar') return false;
    if (t === 'duplicados' && !it.hasDuplicateAlert) return false;
    if (t === 'conciliado' && !isLinked) return false;
    if (t === 'sin_respaldo' && base !== 'sin_respaldo') return false;
    if (t === 'no_registrado' && base !== 'no_registrado') return false;
    if (t === 'validado' && it.status !== 'validado') return false;
    if (t === 'revisar' && it.status !== 'revisar') return false;

    for (const c of COLS) {
      if (c.key === excludeCol) continue;
      const val = getColVal(it, c.key);
      const sel = state.colSelected[c.key];
      if (sel.length > 0 && !sel.includes(val)) return false;
      const q = state.colFilters[c.key].trim().toLowerCase();
      if (q && sel.length === 0) {
        const extra = c.key === 'observacion' ? ' ' + it.auditorNote : c.key === 'auditoria' ? ' ' + it.auditField : c.key === 'proveedor' ? ' ' + it.reason : '';
        if (!(val + extra).toLowerCase().includes(q)) return false;
      }
    }

    const gq = state.search.trim().toLowerCase();
    if (!gq) return true;
    const hay = [
      STATUS_LABEL[it.status], STATUS_LABEL[base], it.reason, it.auditorNote, it.auditField,
      ...it.systemMovements.map(m => [m.numero, m.caja, m.razonSocial, m.descripcion, m.balance, m.fecha, m.total].join(' ')),
      ...it.receipts.map(r => [r.nroComprobante, r.proveedorOConcepto, r.minutaFile, r.fecha, r.importe].join(' ')),
    ].join(' ').toLowerCase();
    return hay.includes(gq);
  }

  function getCounts() {
    const c = { todos: ITEMS.length, excepciones: 0, validado: 0, conciliado: 0, revisar: 0, sin_respaldo: 0, no_registrado: 0, duplicados: 0 };
    for (const it of ITEMS) {
      const base = getBase(it);
      if (base === 'conciliado') c.conciliado++;
      else if (base === 'sin_respaldo') c.sin_respaldo++;
      else c.no_registrado++;
      if (it.status === 'validado') c.validado++;
      if (it.status === 'revisar') c.revisar++;
      if (it.status === 'revisar' || base !== 'conciliado') c.excepciones++;
      if (it.hasDuplicateAlert) c.duplicados++;
    }
    return c;
  }

  function getUniqueOptions(col) {
    const map = new Map();
    for (const it of ITEMS) {
      if (!matches(it, col.key)) continue;
      const v = getColVal(it, col.key);
      map.set(v, (map.get(v) || 0) + 1);
    }
    return Array.from(map.entries())
      .map(([value, count]) => ({ value, count }))
      .sort((a, b) => {
        const ae = a.value.startsWith('('), be = b.value.startsWith('(');
        if (ae !== be) return ae ? 1 : -1;
        if (col.key === 'fecha') return dmyToIso(a.value).localeCompare(dmyToIso(b.value));
        if (col.key === 'importe') return parseAmt(a.value) - parseAmt(b.value);
        return a.value.localeCompare(b.value, 'es', { numeric: true, sensitivity: 'base' });
      });
  }

  function computeVisible() {
    let list = ITEMS.filter(it => matches(it));
    if (state.sort) {
      const { key, dir } = state.sort;
      const mult = dir === 'asc' ? 1 : -1;
      const getSV = (it) => {
        const sys = it.systemMovements[0], rec = it.receipts[0];
        if (key === 'fecha') return (sys && sys.fechaIso) || (rec && rec.fechaIso) || '';
        if (key === 'importe') return getAmt(it);
        if (key === 'caja') return (sys && sys.caja) || '';
        if (key === 'numero') return (sys && sys.numero) || (rec && rec.nroComprobante) || '';
        if (key === 'observacion') return it.auditorNote.trim();
        if (key === 'auditoria') return it.auditField.trim();
        return getColVal(it, key);
      };
      list = [...list].sort((a, b) => {
        const va = getSV(a), vb = getSV(b);
        if (typeof va === 'number' && typeof vb === 'number') return (va - vb) * mult;
        const sa = String(va), sb = String(vb);
        const ae = !sa || sa.startsWith('('), be = !sb || sb.startsWith('(');
        if (ae !== be) return ae ? 1 : -1;
        return sa.localeCompare(sb, 'es', { numeric: true, sensitivity: 'base' }) * mult;
      });
    }
    state.visible = list;
  }

  function renderMeta() {
    const m = DATA.meta || {};
    const badges = [];
    if (m.systemFileName) badges.push('<span class="chip">Sistema: ' + esc(m.systemFileName) + '</span>');
    if (m.selectedCajero && m.selectedCajero !== 'TODOS') badges.push('<span class="chip indigo">Cajero: ' + esc(m.selectedCajero) + '</span>');
    badges.push('<span class="chip">Fotos embebidas: ' + IMAGES.length + '</span>');
    if (m.exportedAt) badges.push('<span class="chip">Exportado: ' + esc(m.exportedAt) + '</span>');
    document.getElementById('metaBadges').innerHTML = badges.join('');
  }

  function renderKpisAndTabs() {
    const c = getCounts();
    const kpiDefs = [
      { tab: 'todos', label: 'Total ítems', val: c.todos, color: '#0f172a' },
      { tab: 'validado', label: '✅ Validados', val: c.validado, color: '#059669' },
      { tab: 'conciliado', label: '🟢 Conciliados', val: c.conciliado, color: '#0f766e' },
      { tab: 'revisar', label: '🟡 A revisar', val: c.revisar, color: '#b45309' },
      { tab: 'sin_respaldo', label: '🔴 Sin respaldo', val: c.sin_respaldo, color: '#be123c' },
      { tab: 'no_registrado', label: '🔵 No registrados', val: c.no_registrado, color: '#0369a1' },
      { tab: 'duplicados', label: '⚠️ Duplicados', val: c.duplicados, color: '#d97706' },
    ];
    document.getElementById('kpiStrip').innerHTML = kpiDefs.map(k =>
      '<div class="kpi" data-tab="' + k.tab + '"><div class="kpi-label">' + k.label + '</div><div class="kpi-val" style="color:' + k.color + '">' + k.val + '</div></div>'
    ).join('');
    document.querySelectorAll('.kpi').forEach(el => {
      el.onclick = () => { state.activeTab = el.dataset.tab; renderAll(); };
    });

    const tabDefs = [
      { key: 'excepciones', label: 'Excepciones (' + c.excepciones + ')' },
      { key: 'todos', label: 'Todos (' + c.todos + ')' },
      { key: 'validado', label: 'Validados (' + c.validado + ')' },
      { key: 'conciliado', label: 'Conciliados (' + c.conciliado + ')' },
      { key: 'revisar', label: 'Revisar (' + c.revisar + ')' },
      { key: 'sin_respaldo', label: 'Sin respaldo (' + c.sin_respaldo + ')' },
      { key: 'no_registrado', label: 'No reg. (' + c.no_registrado + ')' },
    ];
    document.getElementById('tabsBar').innerHTML = tabDefs.map(t =>
      '<button class="tab ' + (state.activeTab === t.key ? 'active' : '') + '" data-tab="' + t.key + '">' + t.label + '</button>'
    ).join('');
    document.querySelectorAll('.tab').forEach(el => {
      el.onclick = () => { state.activeTab = el.dataset.tab; renderAll(); };
    });
  }

  function renderHeader() {
    const tr = document.getElementById('tableHeadRow');
    tr.innerHTML = COLS.map(col => {
      const hasVal = state.colFilters[col.key].trim().length > 0 || state.colSelected[col.key].length > 0;
      const isAsc = state.sort && state.sort.key === col.key && state.sort.dir === 'asc';
      const isDesc = state.sort && state.sort.key === col.key && state.sort.dir === 'desc';
      const isOpen = state.openCol === col.key;
      const arrow = isAsc ? '↑' : isDesc ? '↓' : '▾';
      const active = hasVal || isOpen || isAsc || isDesc;
      let popHtml = '';
      if (isOpen) {
        const ascL = col.sortType === 'date' ? 'Más antiguas primero' : col.sortType === 'number' ? 'Menor a mayor' : 'Ordenar A → Z';
        const descL = col.sortType === 'date' ? 'Más recientes primero' : col.sortType === 'number' ? 'Mayor a menor' : 'Ordenar Z → A';
        const fq = state.colFilters[col.key].trim().toLowerCase();
        const opts = getUniqueOptions(col).filter(o => !fq || o.value.toLowerCase().includes(fq));
        const selSet = new Set(state.colSelected[col.key]);
        const alignCls = (col.key === 'observacion' || col.key === 'auditoria' || col.alignRight) ? ' align-right' : '';
        popHtml = '<div class="popover' + alignCls + '" data-pop="' + col.key + '">' +
          '<div class="pop-sort">' +
            '<button class="' + (isAsc ? 'active' : '') + '" data-sort="asc"><span>↑ ' + ascL + '</span>' + (isAsc ? '<span>✓</span>' : '') + '</button>' +
            '<button class="' + (isDesc ? 'active' : '') + '" data-sort="desc"><span>↓ ' + descL + '</span>' + (isDesc ? '<span>✓</span>' : '') + '</button>' +
          '</div>' +
          '<input class="pop-search" type="text" value="' + esc(state.colFilters[col.key]) + '" placeholder="Buscar en ' + esc(col.label.toLowerCase()) + '…" data-col-search="' + col.key + '" />' +
          '<div class="pop-list">' +
            (opts.length === 0 ? '<div style="text-align:center;color:#94a3b8;padding:8px;font-size:11px">Sin coincidencias</div>' :
              opts.map(o => '<label class="pop-opt"><span class="pop-opt-left"><input type="checkbox" data-col-chk="' + col.key + '" value="' + esc(o.value) + '" ' + (selSet.has(o.value) ? 'checked' : '') + ' /><span class="pop-opt-txt" title="' + esc(o.value) + '">' + esc(o.value) + '</span></span><span class="pop-opt-cnt">' + o.count + '</span></label>').join('')) +
          '</div>' +
          (hasVal ? '<div class="pop-footer"><span style="color:#94a3b8">' + (state.colSelected[col.key].length ? state.colSelected[col.key].length + ' selec.' : 'Filtro texto') + '</span><button class="pop-clear" data-col-clear="' + col.key + '">Limpiar</button></div>' : '') +
        '</div>';
      }
      return '<th class="' + (col.alignRight ? 'right' : '') + '"><div class="th-inner"><span>' + esc(col.label) + '</span><button class="col-btn ' + (active ? 'active' : '') + '" data-open-col="' + col.key + '">' + arrow + '</button></div>' + popHtml + '</th>';
    }).join('');

    tr.querySelectorAll('[data-open-col]').forEach(btn => {
      btn.onclick = (e) => {
        e.stopPropagation();
        const k = btn.dataset.openCol;
        state.openCol = state.openCol === k ? null : k;
        renderHeader();
        const inp = tr.querySelector('[data-col-search]');
        if (inp) { inp.focus(); inp.setSelectionRange(inp.value.length, inp.value.length); }
      };
    });
    tr.querySelectorAll('.popover').forEach(p => { p.onclick = (e) => e.stopPropagation(); });
    tr.querySelectorAll('[data-sort]').forEach(btn => {
      btn.onclick = () => {
        const k = state.openCol;
        const d = btn.dataset.sort;
        state.sort = (state.sort && state.sort.key === k && state.sort.dir === d) ? null : { key: k, dir: d };
        state.openCol = null;
        renderAll();
      };
    });
    tr.querySelectorAll('[data-col-search]').forEach(inp => {
      inp.oninput = () => {
        state.colFilters[inp.dataset.colSearch] = inp.value;
        computeVisible();
        renderMetaBar();
        renderBody();
        const pop = inp.closest('.popover');
        const col = COLS.find(c => c.key === inp.dataset.colSearch);
        const fq = inp.value.trim().toLowerCase();
        const opts = getUniqueOptions(col).filter(o => !fq || o.value.toLowerCase().includes(fq));
        const selSet = new Set(state.colSelected[col.key]);
        pop.querySelector('.pop-list').innerHTML = opts.length === 0
          ? '<div style="text-align:center;color:#94a3b8;padding:8px;font-size:11px">Sin coincidencias</div>'
          : opts.map(o => '<label class="pop-opt"><span class="pop-opt-left"><input type="checkbox" data-col-chk="' + col.key + '" value="' + esc(o.value) + '" ' + (selSet.has(o.value) ? 'checked' : '') + ' /><span class="pop-opt-txt" title="' + esc(o.value) + '">' + esc(o.value) + '</span></span><span class="pop-opt-cnt">' + o.count + '</span></label>').join('');
        bindPopCheckboxes(pop);
      };
    });
    tr.querySelectorAll('.popover').forEach(bindPopCheckboxes);
    tr.querySelectorAll('[data-col-clear]').forEach(btn => {
      btn.onclick = () => {
        const k = btn.dataset.colClear;
        state.colFilters[k] = '';
        state.colSelected[k] = [];
        renderAll();
      };
    });
  }

  function bindPopCheckboxes(pop) {
    pop.querySelectorAll('[data-col-chk]').forEach(chk => {
      chk.onchange = () => {
        const k = chk.dataset.colChk;
        const val = chk.value;
        const arr = state.colSelected[k];
        if (chk.checked) { if (!arr.includes(val)) arr.push(val); }
        else { state.colSelected[k] = arr.filter(x => x !== val); }
        renderAll();
      };
    });
  }

  function renderMetaBar() {
    document.getElementById('showingCount').textContent = 'Mostrando ' + state.visible.length + ' de ' + ITEMS.length + ' registros';
    const activeCnt = COLS.filter(c => state.colFilters[c.key].trim() || state.colSelected[c.key].length).length;
    const cfBtn = document.getElementById('clearFiltersBtn');
    if (activeCnt > 0) {
      cfBtn.style.display = 'inline-block';
      cfBtn.textContent = 'Limpiar ' + activeCnt + (activeCnt === 1 ? ' filtro' : ' filtros') + ' ×';
    } else {
      cfBtn.style.display = 'none';
    }
    const csBtn = document.getElementById('clearSortBtn');
    if (state.sort) {
      const col = COLS.find(c => c.key === state.sort.key);
      csBtn.style.display = 'inline-block';
      csBtn.textContent = 'Orden: ' + col.label + ' ' + (state.sort.dir === 'asc' ? '↑' : '↓') + ' ×';
    } else {
      csBtn.style.display = 'none';
    }
  }

  function renderBody() {
    const tbody = document.getElementById('tableBody');
    if (state.visible.length === 0) {
      tbody.innerHTML = '<tr><td colspan="10" class="empty-row">No hay registros que coincidan con los filtros actuales.</td></tr>';
      return;
    }
    tbody.innerHTML = state.visible.map((it, idx) => {
      const base = getBase(it);
      const sys = it.systemMovements[0];
      const rec = it.receipts[0];
      const rowCls = it.status === 'validado' ? 'row-validado' : it.status === 'revisar' ? 'row-revisar' : '';
      const sitHtml = it.status === 'validado'
        ? '<span class="badge b-validado">✅ Validado</span>'
        : it.status === 'revisar'
          ? '<span class="badge b-revisar">🟡 Revisar</span>'
          : '<span style="color:#cbd5e1">—</span>';
      const prov = (sys && (sys.descripcion || sys.razonSocial)) || (rec && rec.proveedorOConcepto) || '—';
      return '<tr class="' + rowCls + '" data-idx="' + idx + '">' +
        '<td class="nowrap"><span class="badge b-' + base + '">' + STATUS_LABEL[base] + '</span>' + (it.hasDuplicateAlert ? ' <span title="' + esc(it.duplicateDetails || 'Posible duplicado') + '">⚠️</span>' : '') + '</td>' +
        '<td class="nowrap">' + sitHtml + '</td>' +
        '<td class="nowrap num">' + esc((sys && sys.fecha) || (rec && rec.fecha) || '—') + '</td>' +
        '<td class="nowrap num">' + esc((sys && sys.caja) || '—') + '</td>' +
        '<td class="nowrap mono">' + esc((sys && sys.numero) || (rec && rec.nroComprobante) || '—') + '</td>' +
        '<td class="prov-cell"><div class="prov-title" title="' + esc(prov) + '">' + esc(prov) + '</div><div class="prov-sub" title="' + esc(it.reason) + '">' + esc(it.reason) + '</div></td>' +
        '<td class="nowrap right num" style="font-weight:700">' + fmtARS(getAmt(it)) + '</td>' +
        '<td class="nowrap" style="color:#64748b">' + esc(rec ? rec.minutaFile : '—') + '</td>' +
        '<td>' + (it.auditorNote.trim() ? '<span class="note-pill note-conc" title="' + esc(it.auditorNote) + '">📝 ' + esc(it.auditorNote) + '</span>' : '') + '</td>' +
        '<td>' + (it.auditField.trim() ? '<span class="note-pill note-aud" title="' + esc(it.auditField) + '">✍️ ' + esc(it.auditField) + '</span>' : '') + '</td>' +
      '</tr>';
    }).join('');

    tbody.querySelectorAll('tr[data-idx]').forEach(tr => {
      tr.onclick = () => openModal(Number(tr.dataset.idx));
    });
  }

  function renderAll() {
    computeVisible();
    renderKpisAndTabs();
    renderMetaBar();
    renderHeader();
    renderBody();
  }

  // Modal logic
  const backdrop = document.getElementById('modalBackdrop');
  const vStage = document.getElementById('vStage');

  function openModal(idx) {
    if (idx < 0 || idx >= state.visible.length) return;
    state.modalIdx = idx;
    state.recIdx = 0;
    state.zoom = 2.5;
    state.rot = 0;
    state.panX = 0;
    state.panY = 0;
    backdrop.classList.add('open');
    document.body.style.overflow = 'hidden';
    renderModal();
  }
  function closeModal() {
    backdrop.classList.remove('open');
    document.body.style.overflow = '';
    state.modalIdx = -1;
  }

  function normDigits(s) { return String(s || '').replace(/\\D/g, '').replace(/^0+/, ''); }

  function renderModal() {
    const it = state.visible[state.modalIdx];
    if (!it) return;
    const sys = it.systemMovements[0] || null;
    const rec = it.receipts[state.recIdx] || it.receipts[0] || null;
    const base = getBase(it);

    document.getElementById('mTitle').textContent = (sys && (sys.descripcion || sys.razonSocial)) || (rec && rec.proveedorOConcepto) || 'Detalle de comprobante';
    document.getElementById('mSub').textContent = [
      (sys && sys.fecha) || (rec && rec.fecha),
      (sys && sys.numero) ? 'N° ' + sys.numero : (rec && rec.nroComprobante ? 'N° ' + rec.nroComprobante : null),
      sys && sys.caja ? 'Caja ' + sys.caja : null,
      sys && sys.cajero ? 'Cajero ' + sys.cajero : null,
      sys && sys.balance ? sys.balance : null,
    ].filter(Boolean).join(' · ');

    document.getElementById('mCounter').textContent = (state.modalIdx + 1) + ' / ' + state.visible.length;
    document.getElementById('mPrev').disabled = state.modalIdx <= 0;
    document.getElementById('mNext').disabled = state.modalIdx >= state.visible.length - 1;

    let badges = '<span class="badge b-' + base + '">' + STATUS_LABEL[base] + '</span>';
    if (it.status === 'validado') badges += '<span class="badge b-validado">✅ Validado</span>';
    else if (it.status === 'revisar') badges += '<span class="badge b-revisar">🟡 Revisar</span>';
    badges += '<span style="font-size:11px;color:#64748b">· ' + esc(it.reason) + '</span>';
    document.getElementById('mBadges').innerHTML = badges;

    // Match pills
    let pills = '';
    if (sys && rec) {
      const diffAmt = rec.importe !== null ? Math.abs(sys.total - rec.importe) : null;
      const amtOk = diffAmt !== null && diffAmt <= 0.05;
      pills += '<span class="mpill ' + (amtOk ? 'mp-ok' : 'mp-bad') + '">' + (amtOk ? '✓' : '✗') + ' Importe</span>';

      const dateSame = sys.fechaIso && rec.fechaIso && sys.fechaIso === rec.fechaIso;
      pills += '<span class="mpill ' + (dateSame ? 'mp-ok' : (sys.fechaIso && rec.fechaIso ? 'mp-warn' : 'mp-bad')) + '">' + (dateSame ? '✓' : '~') + ' Fecha</span>';

      const nS = normDigits(sys.numero), nR = normDigits(rec.nroComprobante);
      const numOk = nS && nR && (nS === nR || (Math.min(nS.length, nR.length) >= 4 && (nS.endsWith(nR) || nR.endsWith(nS))));
      pills += '<span class="mpill ' + (numOk ? 'mp-ok' : (!nS || !nR ? 'mp-warn' : 'mp-bad')) + '">' + (numOk ? '✓' : (!nS || !nR ? '~' : '✗')) + ' N° Comp.</span>';
    }
    document.getElementById('mMatchPills').innerHTML = pills;

    // Side-by-side cards
    const sysCard = '<div class="info-card"><div class="info-card-top"><span class="info-tag">Sistema</span>' + (sys ? '<span class="info-amt">' + fmtARS(sys.total) + '</span>' : '') + '</div>' +
      (sys ? '<div class="info-line"><strong>' + esc(sys.fecha) + '</strong> · N° <strong>' + esc(sys.numero || '—') + '</strong> · ' + esc(sys.razonSocial) + '</div><div class="info-line muted">' + (sys.descripcion ? esc(sys.descripcion) + ' · ' : '') + 'Caja ' + esc(sys.caja) + ' · ' + esc(sys.balance) + '</div>'
           : '<div class="info-line muted">No registrado en el sistema.</div>') + '</div>';
    const recCard = '<div class="info-card"><div class="info-card-top"><span class="info-tag">Comprobante ' + (rec ? '(' + esc(rec.posicion) + ')' : '') + '</span>' + (rec ? '<span class="info-amt">' + fmtARS(rec.importe) + '</span>' : '') + '</div>' +
      (rec ? '<div class="info-line"><strong>' + esc(rec.fecha || '—') + '</strong> · N° <strong>' + esc(rec.nroComprobante || '—') + '</strong> · ' + esc(rec.proveedorOConcepto) + '</div><div class="info-line muted">' + esc(rec.tipoComprobante) + (rec.cuit ? ' · CUIT ' + esc(rec.cuit) : '') + ' · ' + esc(rec.minutaFile) + ' (' + esc(rec.imageName) + ')</div>'
           : '<div class="info-line muted">Sin comprobante en minutas.</div>') + '</div>';
    document.getElementById('mCards').innerHTML = sysCard + recCard;

    // Observations
    const obsRow = document.getElementById('mObsRow');
    if (it.auditorNote.trim() || it.auditField.trim()) {
      obsRow.style.display = 'flex';
      obsRow.innerHTML =
        (it.auditorNote.trim() ? '<div class="obs-box conc"><strong>📝 Observación Concilens:</strong> ' + esc(it.auditorNote) + '</div>' : '') +
        (it.auditField.trim() ? '<div class="obs-box aud"><strong>✍️ Observación Auditoría:</strong> ' + esc(it.auditField) + '</div>' : '');
    } else {
      obsRow.style.display = 'none';
    }

    // Multiple receipts
    const recTabs = document.getElementById('mRecTabs');
    if (it.receipts.length > 1) {
      recTabs.style.display = 'flex';
      recTabs.innerHTML = it.receipts.map((r, i) =>
        '<button class="tab ' + (i === state.recIdx ? 'active' : '') + '" data-ridx="' + i + '">Comprobante ' + (i + 1) + ' (' + fmtARS(r.importe) + ')</button>'
      ).join('');
      recTabs.querySelectorAll('[data-ridx]').forEach(b => {
        b.onclick = () => { state.recIdx = Number(b.dataset.ridx); state.zoom = 2.5; state.rot = 0; state.panX = 0; state.panY = 0; renderModal(); };
      });
    } else {
      recTabs.style.display = 'none';
    }

    // Image
    const img = rec && rec.imgIdx !== null && IMAGES[rec.imgIdx] ? IMAGES[rec.imgIdx] : null;
    document.getElementById('mImgLabel').textContent = img ? (img.minuta + ' · ' + img.name) : 'Sin imagen vinculada';
    if (img) {
      vStage.innerHTML = '<img id="vImg" src="' + img.dataUrl + '" alt="' + esc(img.name) + '" />';
      applyTransform();
    } else {
      vStage.innerHTML = '<div class="no-img">No hay imagen escaneada vinculada a este registro.</div>';
    }
  }

  function applyTransform() {
    const img = document.getElementById('vImg');
    document.getElementById('vZoomTxt').textContent = Math.round(state.zoom * 100) + '%';
    if (img) {
      img.style.transform = 'translate(' + state.panX + 'px,' + state.panY + 'px) scale(' + state.zoom + ') rotate(' + state.rot + 'deg)';
    }
  }

  // Pan & wheel zoom
  let drag = null;
  vStage.addEventListener('pointerdown', (e) => {
    if (!document.getElementById('vImg')) return;
    drag = { x: e.clientX, y: e.clientY, px: state.panX, py: state.panY };
    vStage.classList.add('dragging');
    vStage.setPointerCapture(e.pointerId);
  });
  vStage.addEventListener('pointermove', (e) => {
    if (!drag) return;
    state.panX = drag.px + (e.clientX - drag.x);
    state.panY = drag.py + (e.clientY - drag.y);
    applyTransform();
  });
  const endDrag = () => { drag = null; vStage.classList.remove('dragging'); };
  vStage.addEventListener('pointerup', endDrag);
  vStage.addEventListener('pointercancel', endDrag);
  vStage.addEventListener('wheel', (e) => {
    if (!document.getElementById('vImg')) return;
    e.preventDefault();
    state.zoom = Math.min(5, Math.max(0.5, +(state.zoom + (e.deltaY < 0 ? 0.25 : -0.25)).toFixed(2)));
    applyTransform();
  }, { passive: false });

  document.getElementById('vZoomIn').onclick = () => { state.zoom = Math.min(5, +(state.zoom + 0.25).toFixed(2)); applyTransform(); };
  document.getElementById('vZoomOut').onclick = () => { state.zoom = Math.max(0.5, +(state.zoom - 0.25).toFixed(2)); applyTransform(); };
  document.getElementById('vRotate').onclick = () => { state.rot = (state.rot + 90) % 360; applyTransform(); };
  document.getElementById('vReset').onclick = () => { state.zoom = 1; state.rot = 0; state.panX = 0; state.panY = 0; applyTransform(); };

  document.getElementById('mPrev').onclick = () => openModal(state.modalIdx - 1);
  document.getElementById('mNext').onclick = () => openModal(state.modalIdx + 1);
  document.getElementById('mClose').onclick = closeModal;
  backdrop.onclick = (e) => { if (e.target === backdrop) closeModal(); };

  document.getElementById('globalSearch').oninput = (e) => { state.search = e.target.value; renderAll(); };
  document.getElementById('clearFiltersBtn').onclick = () => {
    for (const c of COLS) { state.colFilters[c.key] = ''; state.colSelected[c.key] = []; }
    renderAll();
  };
  document.getElementById('clearSortBtn').onclick = () => { state.sort = null; renderAll(); };

  window.addEventListener('click', () => {
    if (state.openCol) { state.openCol = null; renderHeader(); }
  });
  window.addEventListener('keydown', (e) => {
    if (state.modalIdx === -1) return;
    if (e.key === 'Escape') { e.preventDefault(); closeModal(); }
    else if (e.key === 'ArrowLeft' && state.modalIdx > 0) { e.preventDefault(); openModal(state.modalIdx - 1); }
    else if ((e.key === 'ArrowRight' || e.key === 'Enter') && state.modalIdx < state.visible.length - 1) { e.preventDefault(); openModal(state.modalIdx + 1); }
  });

  renderMeta();
  renderAll();
})();
</script>
</body>
</html>`;

  const blob = new Blob([html], { type: 'text/html;charset=utf-8' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}
