/* ==========================================================================
   FISCOIA ESPAÑA v1.0 — CARPETAS TRIMESTRALES (Q1–Q4) Y MENSUALES (YYYY-MM)
   Cada factura del Chat o de Lotes se suma automáticamente al cliente elegido.
   100% local en el navegador (0 almacenamiento en servidor) + descarga Excel / ZIP
   con puentes AEAT, Holded, Quipu, Contasol y A3/Sage + alerta Modelo 347.
   ========================================================================== */
(function () {
  if (window.FiscoCarpetas) return;

  const ACTIVE_KEY = 'fiscoIA_ES_clienteActivoId';
  const CLIENTES_KEY = 'fiscoIA_ES_clientes';
  const HIST_KEY = 'fiscoIA_ES_analisisHistory';
  const UMBRAL_MOD_347 = 3005.06;

  const MESES_ES = [
    'Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio',
    'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'
  ];

  let carpetaAbiertaId = null;
  let modoVista = 'trimestre'; // 'trimestre' (Q1-Q4) | 'mes' (YYYY-MM)
  let periodoSeleccionado = null;
  let filtroTexto = '';

  function esc(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function safeFilename(s) {
    return String(s || 'Sin_Nombre')
      .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
      .replace(/[^a-zA-Z0-9_-]+/g, '_')
      .replace(/^_+|_+$/g, '')
      .slice(0, 60) || 'Cliente';
  }

  function fmtEUR(n) {
    return Number(n || 0).toLocaleString('es-ES', {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2
    }) + ' €';
  }

  function parseNumero(v) {
    if (typeof v === 'number' && !isNaN(v)) return v;
    const s = String(v || '0').trim().replace(/[€$\s]/g, '');
    if (!s) return 0;
    if (s.includes(',') && s.includes('.')) {
      if (s.lastIndexOf(',') > s.lastIndexOf('.')) {
        return Number(s.replace(/\./g, '').replace(',', '.').replace(/[^0-9.-]/g, '')) || 0;
      }
      return Number(s.replace(/,/g, '').replace(/[^0-9.-]/g, '')) || 0;
    }
    if (s.includes(',')) {
      return Number(s.replace(',', '.').replace(/[^0-9.-]/g, '')) || 0;
    }
    return Number(s.replace(/[^0-9.-]/g, '')) || 0;
  }

  function detectarPeriodoYM(fechaStr, fallbackIso) {
    const s = String(fechaStr || '').trim();
    let m = s.match(/^(\d{4})[-/](\d{1,2})/);
    if (m) return `${m[1]}-${m[2].padStart(2, '0')}`;
    m = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/);
    if (m) return `${m[3]}-${m[2].padStart(2, '0')}`;
    const d = fallbackIso ? new Date(fallbackIso) : new Date();
    if (!isNaN(d.getTime())) {
      return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
    }
    const now = new Date();
    return `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}`;
  }

  function ymATrimestre(ym) {
    const m = String(ym || '').match(/^(\d{4})-(\d{2})$/);
    if (!m) return 'Sin trimestre';
    const q = Math.min(4, Math.max(1, Math.ceil(Number(m[2]) / 3)));
    return `${m[1]}-Q${q}`;
  }

  function labelPeriodo(per) {
    const mq = String(per || '').match(/^(\d{4})-Q([1-4])$/);
    if (mq) {
      const rangos = { '1': 'Ene–Mar', '2': 'Abr–Jun', '3': 'Jul–Sep', '4': 'Oct–Dic' };
      return `${mq[2]}T ${mq[1]} (Q${mq[2]} · ${rangos[mq[2]]})`;
    }
    const mm = String(per || '').match(/^(\d{4})-(\d{2})$/);
    if (mm) {
      const idx = Math.max(0, Math.min(11, Number(mm[2]) - 1));
      return `${MESES_ES[idx]} ${mm[1]}`;
    }
    return per || 'Sin período';
  }

  function getClientesMap() {
    try {
      const raw = JSON.parse(localStorage.getItem(CLIENTES_KEY) || '{}');
      if (Array.isArray(raw)) {
        const map = {};
        raw.forEach((c) => { if (c && c.id) map[c.id] = c; });
        return map;
      }
      return raw && typeof raw === 'object' ? raw : {};
    } catch (_) {
      return {};
    }
  }

  function getClientesLista() {
    return Object.values(getClientesMap()).sort((a, b) =>
      String(a.nombre || '').localeCompare(String(b.nombre || ''), 'es')
    );
  }

  function getHistorial() {
    try {
      const arr = JSON.parse(localStorage.getItem(HIST_KEY) || '[]');
      return Array.isArray(arr) ? arr : [];
    } catch (_) {
      return [];
    }
  }

  function saveHistorial(arr) {
    localStorage.setItem(HIST_KEY, JSON.stringify(arr));
  }

  function crearClienteRapido(nombre, nif, email) {
    const cleanName = String(nombre || '').trim();
    if (!cleanName) return null;
    const id = 'cli_' + Date.now() + '_' + Math.random().toString(36).slice(2, 6);
    const nifLimpio = String(nif || '').toUpperCase().trim();
    if (typeof window.guardarCliente === 'function') {
      window.guardarCliente(id, {
        nombre: cleanName,
        nif: nifLimpio,
        cuit: nifLimpio,
        email: String(email || '').trim(),
        telefono: '',
        domicilio: '',
        regimen: 'Autónomo / Pyme',
        notas: 'Carpeta creada desde Carpetas Fiscales Q1–Q4'
      });
    } else {
      const map = getClientesMap();
      map[id] = {
        id,
        nombre: cleanName,
        nif: nifLimpio,
        cuit: nifLimpio,
        email: String(email || '').trim(),
        createdAt: new Date().toISOString(),
        updatedAt: new Date().toISOString(),
        totalAnalisis: 0,
        montoTotalProcesado: 0
      };
      localStorage.setItem(CLIENTES_KEY, JSON.stringify(map));
    }
    setClienteActivo(id);
    if (typeof window.mostrarPanelClientes === 'function') {
      try { window.mostrarPanelClientes(); } catch (_) {}
    }
    return id;
  }

  function getClienteActivoId() {
    const id = localStorage.getItem(ACTIVE_KEY) || '';
    const map = getClientesMap();
    return id && map[id] ? id : '';
  }

  function setClienteActivo(id) {
    const clean = String(id || '').trim();
    if (clean) localStorage.setItem(ACTIVE_KEY, clean);
    else localStorage.removeItem(ACTIVE_KEY);
    syncSelectoresCliente();
  }

  function syncSelectoresCliente() {
    const lista = getClientesLista();
    const activeId = getClienteActivoId();

    const chatSel = document.getElementById('chat-cliente-activo-select');
    if (chatSel) {
      chatSel.innerHTML =
        '<option value="">Sin carpeta activa (elige cliente para sumar automático)</option>' +
        lista.map((c) => {
          const nif = c.nif || c.cuit || '';
          return `<option value="${esc(c.id)}" ${c.id === activeId ? 'selected' : ''}>📁 ${esc(c.nombre)}${nif ? ' (' + esc(nif) + ')' : ''}</option>`;
        }).join('');
    }
    const verBtn = document.getElementById('chat-ver-carpeta-btn');
    if (verBtn) verBtn.style.display = activeId ? 'inline-flex' : 'none';

    const batchSel = document.getElementById('batch-cliente-select');
    if (batchSel) {
      const currentVal = batchSel.value || activeId;
      batchSel.innerHTML =
        '<option value="">— Cliente opcional (si eliges uno, suma a su carpeta trimestral/mensual) —</option>' +
        lista.map((c) => {
          const nif = c.nif || c.cuit || '';
          return `<option value="${esc(c.id)}" ${c.id === currentVal ? 'selected' : ''}>📁 ${esc(c.nombre)}${nif ? ' (' + esc(nif) + ')' : ''}</option>`;
        }).join('');
    }
  }

  function mostrarToastCarpeta(msg, clienteId, periodo) {
    let box = document.getElementById('fia-carpeta-toast');
    if (!box) {
      box = document.createElement('div');
      box.id = 'fia-carpeta-toast';
      box.style.cssText =
        'position:fixed;left:50%;bottom:24px;transform:translateX(-50%) translateY(20px);z-index:9998;' +
        'background:rgba(10,24,22,.96);border:1px solid rgba(52,211,153,.45);color:#EAF0F8;' +
        'padding:11px 16px;border-radius:12px;font-family:Inter,system-ui,sans-serif;font-size:13px;' +
        'display:flex;align-items:center;gap:12px;box-shadow:0 16px 40px rgba(0,0,0,.55);' +
        'opacity:0;pointer-events:none;transition:opacity .25s ease,transform .25s ease;max-width:calc(100vw - 24px);';
      document.body.appendChild(box);
    }
    box.innerHTML =
      `<span>${esc(msg)}</span>` +
      (clienteId
        ? `<button type="button" id="fia-toast-open-btn" style="background:#10B981;color:#03150E;border:none;border-radius:7px;padding:5px 10px;font-weight:700;font-size:12px;cursor:pointer;white-space:nowrap;">Ver carpeta →</button>`
        : '');
    box.style.opacity = '1';
    box.style.pointerEvents = 'auto';
    box.style.transform = 'translateX(-50%) translateY(0)';
    const btn = box.querySelector('#fia-toast-open-btn');
    if (btn) {
      btn.onclick = () => {
        box.style.opacity = '0';
        box.style.pointerEvents = 'none';
        abrirCarpetaCliente(clienteId, periodo);
      };
    }
    clearTimeout(box._t);
    box._t = setTimeout(() => {
      box.style.opacity = '0';
      box.style.pointerEvents = 'none';
      box.style.transform = 'translateX(-50%) translateY(20px)';
    }, 5200);
  }

  function registrarFacturaEnCarpeta(clienteId, item, opciones) {
    if (!clienteId || !item) return null;
    const clientes = getClientesMap();
    const cli = clientes[clienteId];
    if (!cli) return null;

    const fecha = String(item.fecha || new Date().toLocaleDateString('es-ES')).trim();
    const periodo = detectarPeriodoYM(fecha, item.timestamp);
    const trimestre = ymATrimestre(periodo);
    const base = parseNumero(item.base ?? item.neto);
    const iva = parseNumero(item.iva);
    const tipoIva = parseNumero(item.tipoIva) || (base > 0 && iva > 0 ? Math.round((iva / base) * 100) : 21);
    const recargoEq = parseNumero(item.recargoEq ?? item.percepciones);
    const irpf = parseNumero(item.irpf ?? item.retencionIRPF ?? item.retencionesTotal ?? (item.retenciones && item.retenciones.irpf) ?? 0);
    const total = parseNumero(item.total) || (base + iva + recargoEq - irpf);
    const archivo = String(item.archivo || '').trim();
    const emisor = String(item.emisor || item.concepto || 'Factura').trim();
    const nif = String(item.nif || item.cuit || '').toUpperCase().trim();
    const tipoComprobante = String(item.tipoComprobante || item.tipo || 'Factura Completa').trim();
    const serie = String(item.serie || item.puntoVenta || '').trim();
    const numero = String(item.numero || '').trim();
    const libro = String(item.libro || 'Recibidas').trim();

    const historial = getHistorial();
    const fp = `${clienteId}|${periodo}|${archivo.toLowerCase()}|${total.toFixed(2)}|${fecha}|${numero}`;
    if (historial.some((h) => h.fingerprint === fp)) {
      return { duplicado: true, periodo, trimestre, clienteNombre: cli.nombre };
    }

    const registro = {
      id: `analisis_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`,
      fingerprint: fp,
      clienteId,
      periodo,
      trimestre,
      fechaComprobante: fecha,
      timestamp: new Date().toISOString(),
      origen: (opciones && opciones.origen) || 'chat',
      tipo: tipoComprobante,
      libro,
      archivo,
      datos: {
        emisor,
        nif,
        cuit: nif,
        tipoComprobante,
        serie,
        puntoVenta: serie,
        numero,
        libro,
        concepto: String(item.concepto || emisor).trim(),
        base,
        neto: base,
        tipoIva,
        iva,
        recargoEq,
        percepciones: recargoEq,
        irpf,
        total,
        retenciones: { irpf, iva: 0, total: irpf }
      },
      notas: String(item.notas || item.observaciones || '').trim()
    };

    historial.push(registro);
    saveHistorial(historial);

    cli.totalAnalisis = historial.filter((h) => h.clienteId === clienteId).length;
    cli.montoTotalProcesado = historial
      .filter((h) => h.clienteId === clienteId)
      .reduce((s, h) => s + parseNumero(h.datos && h.datos.total), 0);
    cli.ultimoAnalisis = registro.timestamp;
    cli.updatedAt = registro.timestamp;
    clientes[clienteId] = cli;
    localStorage.setItem(CLIENTES_KEY, JSON.stringify(clientes));

    if (!opciones || !opciones.silencioso) {
      mostrarToastCarpeta(`📁 Añadida a "${cli.nombre}" (${labelPeriodo(trimestre)})`, clienteId, trimestre);
    }

    const panel = document.getElementById('panel-carpetas');
    if (panel && panel.classList.contains('active')) render();

    return { duplicado: false, registro, periodo, trimestre, clienteNombre: cli.nombre };
  }

  function autoRegistrarDesdeChat(datos, fileName) {
    const clienteId = getClienteActivoId();
    if (!clienteId || !datos) return null;
    const base = parseNumero(datos.base ?? datos.neto);
    const iva = parseNumero(datos.iva);
    const total = parseNumero(datos.total);
    if (!fileName && base === 0 && iva === 0 && total === 0) return null;
    return registrarFacturaEnCarpeta(clienteId, {
      archivo: fileName || 'Consulta_Chat',
      fecha: datos.fecha || new Date().toLocaleDateString('es-ES'),
      emisor: datos.emisor && datos.emisor !== 'N/A' ? datos.emisor : (datos.tipo || 'Factura'),
      nif: datos.nif && datos.nif !== 'N/A' ? datos.nif : (datos.cuit && datos.cuit !== 'N/A' ? datos.cuit : ''),
      tipoComprobante: datos.tipo && datos.tipo !== 'N/A' ? datos.tipo : 'Factura Completa',
      serie: datos.serie || '',
      numero: datos.numero || '',
      concepto: datos.concepto || (datos.emisor && datos.emisor !== 'N/A' ? datos.emisor : 'Factura'),
      base,
      tipoIva: parseNumero(datos.tipoIva) || 21,
      iva,
      recargoEq: parseNumero(datos.recargoEq ?? datos.percepciones),
      irpf: parseNumero(datos.irpf ?? datos.retIrpf ?? datos.retGan),
      total
    }, { origen: 'chat' });
  }

  function autoRegistrarDesdeLote(row) {
    if (!row || row.error) return null;
    const batchSel = document.getElementById('batch-cliente-select');
    const clienteId = (batchSel && batchSel.value) || getClienteActivoId();
    if (!clienteId) return null;
    return registrarFacturaEnCarpeta(clienteId, {
      archivo: row.archivo || '',
      fecha: row.fecha || new Date().toLocaleDateString('es-ES'),
      emisor: row.emisor || row.archivo || 'Proveedor',
      nif: row.nif || row.cuit || '',
      tipoComprobante: row.tipo || 'Factura Completa',
      serie: row.serie || row.puntoVenta || '',
      numero: row.numero || '',
      libro: row.libro || 'Recibidas',
      concepto: row.concepto || row.emisor || '',
      base: row.base ?? row.neto,
      tipoIva: row.tipoIva ?? 21,
      iva: row.iva,
      recargoEq: row.recargoEq ?? row.percepciones ?? 0,
      irpf: row.irpf ?? row.retenciones ?? 0,
      total: row.total,
      observaciones: row.observaciones || ''
    }, { origen: 'lote', silencioso: true });
  }

  function normRow(h) {
    const d = h.datos || {};
    const periodo = h.periodo || detectarPeriodoYM(h.fechaComprobante || d.fecha, h.timestamp);
    const trimestre = h.trimestre || ymATrimestre(periodo);
    const fecha = h.fechaComprobante || d.fecha || (h.timestamp ? new Date(h.timestamp).toLocaleDateString('es-ES') : '');
    const retObj = d.retenciones && typeof d.retenciones === 'object' ? d.retenciones : {};
    const irpfVal = parseNumero(d.irpf ?? retObj.irpf ?? retObj.total ?? (typeof d.retenciones === 'number' ? d.retenciones : 0));
    const baseVal = parseNumero(d.base ?? d.neto);
    const ivaVal = parseNumero(d.iva);
    const recargoVal = parseNumero(d.recargoEq ?? d.percepciones);
    const tipoIva = parseNumero(d.tipoIva) || (baseVal > 0 && ivaVal > 0 ? Math.round((ivaVal / baseVal) * 100) : 21);
    return {
      id: h.id,
      clienteId: h.clienteId,
      periodo,
      trimestre,
      anio: periodo.slice(0, 4),
      fecha,
      origen: h.origen || 'chat',
      archivo: h.archivo || '',
      libro: h.libro || d.libro || 'Recibidas',
      emisor: d.emisor || d.concepto || 'Factura',
      nif: String(d.nif || d.cuit || '').toUpperCase(),
      tipo: d.tipoComprobante || h.tipo || 'Factura Completa',
      serie: d.serie || d.puntoVenta || '',
      numero: d.numero || '',
      concepto: d.concepto || d.emisor || '',
      base: baseVal,
      tipoIva,
      iva: ivaVal,
      recargoEq: recargoVal,
      irpf: irpfVal,
      total: parseNumero(d.total),
      notas: h.notas || ''
    };
  }

  function agruparPorClave(rows, modo) {
    const grupos = {};
    rows.forEach((r) => {
      const k = modo === 'mes' ? r.periodo : r.trimestre;
      if (!grupos[k]) grupos[k] = [];
      grupos[k].push(r);
    });
    return grupos;
  }

  function calcularTotales(rows) {
    return rows.reduce(
      (acc, r) => {
        acc.cantidad += 1;
        acc.base += r.base;
        acc.iva += r.iva;
        acc.recargoEq += r.recargoEq;
        acc.irpf += r.irpf;
        acc.total += r.total;
        if (r.tipoIva === 21) acc.iva21 += r.iva;
        else if (r.tipoIva === 10) acc.iva10 += r.iva;
        else if (r.tipoIva === 4) acc.iva4 += r.iva;
        return acc;
      },
      { cantidad: 0, base: 0, iva: 0, iva21: 0, iva10: 0, iva4: 0, recargoEq: 0, irpf: 0, total: 0 }
    );
  }

  // Detecta contrapartes que superan 3.005,06 EUR anuales (obligación Modelo 347)
  function detectarAlertas347(allRowsCliente) {
    const acum = {};
    allRowsCliente.forEach((r) => {
      const k = (r.nif || r.emisor || 'SIN_NIF').toUpperCase() + '|' + r.anio;
      if (!acum[k]) acum[k] = { nif: r.nif || 'Sin NIF', emisor: r.emisor, anio: r.anio, total: 0, count: 0 };
      acum[k].total += r.total;
      acum[k].count += 1;
    });
    return Object.values(acum)
      .filter((x) => x.total >= UMBRAL_MOD_347)
      .sort((a, b) => b.total - a.total);
  }

  // =========================================================================
  // GENERADORES ESPAÑA: EXCEL, LIBRO REGISTRO AEAT, HOLDED, QUIPU, CONTASOL, A3/SAGE
  // =========================================================================
  function buildWorkbookBytes(cliente, periodo, rows) {
    if (typeof XLSX === 'undefined') throw new Error('Librería Excel no disponible');
    const tot = calcularTotales(rows);
    const wb = XLSX.utils.book_new();

    const compSheetData = rows.map((r) => ({
      Fecha_Expedicion: r.fecha,
      Periodo_Mensual: r.periodo,
      Trimestre: r.trimestre,
      Libro: r.libro,
      Tipo_Factura: r.tipo,
      Serie: r.serie,
      Numero: r.numero,
      NIF_CIF: r.nif,
      Emisor_Contraparte: r.emisor,
      Concepto: r.concepto,
      Base_Imponible_EUR: Number(r.base.toFixed(2)),
      Tipo_IVA_Pct: r.tipoIva,
      Cuota_IVA_EUR: Number(r.iva.toFixed(2)),
      Recargo_Eq_EUR: Number(r.recargoEq.toFixed(2)),
      Retencion_IRPF_EUR: Number(r.irpf.toFixed(2)),
      Total_Factura_EUR: Number(r.total.toFixed(2)),
      Origen: r.origen,
      Archivo: r.archivo,
      Notas: r.notas
    }));
    const ws1 = XLSX.utils.json_to_sheet(compSheetData.length ? compSheetData : [{ Mensaje: 'Sin facturas en este período' }]);
    XLSX.utils.book_append_sheet(wb, ws1, 'Libro_Facturas');

    const alertas347 = detectarAlertas347(rows);
    const ws2 = XLSX.utils.json_to_sheet([
      { Campo: 'Cliente', Valor: cliente.nombre },
      { Campo: 'NIF / CIF Cliente', Valor: cliente.nif || cliente.cuit || '-' },
      { Campo: 'Período fiscal', Valor: `${labelPeriodo(periodo)} (${periodo})` },
      { Campo: 'Cantidad de facturas', Valor: tot.cantidad },
      { Campo: 'Base Imponible acumulada (EUR)', Valor: Number(tot.base.toFixed(2)) },
      { Campo: 'Cuota IVA Total (Modelo 303)', Valor: Number(tot.iva.toFixed(2)) },
      { Campo: '  - IVA 21% (General)', Valor: Number(tot.iva21.toFixed(2)) },
      { Campo: '  - IVA 10% (Reducido)', Valor: Number(tot.iva10.toFixed(2)) },
      { Campo: '  - IVA 4% (Superreducido)', Valor: Number(tot.iva4.toFixed(2)) },
      { Campo: 'Recargo de Equivalencia (EUR)', Valor: Number(tot.recargoEq.toFixed(2)) },
      { Campo: 'Retenciones IRPF (Modelos 111/130)', Valor: Number(tot.irpf.toFixed(2)) },
      { Campo: 'Total Facturado / Recibido (EUR)', Valor: Number(tot.total.toFixed(2)) },
      { Campo: 'Contrapartes > 3.005,06 € (Mod. 347)', Valor: alertas347.length },
      { Campo: 'Generado por', Valor: 'FiscoIA España — Libro Registro Fiscal' }
    ]);
    XLSX.utils.book_append_sheet(wb, ws2, 'Resumen_303_130_347');

    return XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  }

  function qCsv(v) {
    return `"${String(v == null ? '' : v).replace(/"/g, '""')}"`;
  }

  function numEs(n) {
    return Number(n || 0).toFixed(2).replace('.', ',');
  }

  // 1) Libro Registro Facturas Emitidas / Recibidas AEAT (CSV)
  function buildAeatCsv(rows) {
    const head = [
      'Ejercicio', 'Periodo', 'Libro', 'Fecha Expedicion', 'Fecha Operacion',
      'Serie', 'Numero Factura', 'Tipo Factura', 'NIF Contraparte', 'Nombre o Razon Social',
      'Clave Operacion', 'Base Imponible', 'Tipo IVA %', 'Cuota IVA',
      'Tipo RE %', 'Cuota RE', 'Retencion IRPF', 'Total Factura'
    ].join(';');
    const lines = rows.map((r) => {
      const ej = r.periodo.slice(0, 4);
      const trim = r.trimestre.replace(/^\d{4}-Q/, '') + 'T';
      const tipoCod = /simplificada/i.test(r.tipo) ? 'F2' : (/rectificativa/i.test(r.tipo) ? 'R1' : 'F1');
      const tipoRe = r.recargoEq > 0 ? (r.tipoIva === 21 ? '5,20' : r.tipoIva === 10 ? '1,40' : '0,50') : '0,00';
      return [
        qCsv(ej), qCsv(trim), qCsv(r.libro), qCsv(r.fecha), qCsv(r.fecha),
        qCsv(r.serie), qCsv(r.numero), qCsv(tipoCod), qCsv(r.nif), qCsv(r.emisor),
        qCsv('01'), numEs(r.base), numEs(r.tipoIva), numEs(r.iva),
        tipoRe, numEs(r.recargoEq), numEs(r.irpf), numEs(r.total)
      ].join(';');
    });
    return '\uFEFF' + [head].concat(lines).join('\r\n');
  }

  // 2) Puente Holded (CSV)
  function buildHoldedCsv(rows) {
    const head = ['Fecha', 'Número de factura', 'Nombre contacto', 'NIF/CIF', 'Descripción', 'Subtotal', 'IVA %', 'Cuota IVA', 'Retención IRPF', 'Recargo Eq.', 'Total', 'Moneda', 'Tags'].join(';');
    const lines = rows.map((r) => [
      qCsv(r.fecha), qCsv((r.serie ? r.serie + '-' : '') + (r.numero || 'S/N')),
      qCsv(r.emisor), qCsv(r.nif), qCsv(r.concepto || r.emisor),
      numEs(r.base), numEs(r.tipoIva), numEs(r.iva), numEs(r.irpf), numEs(r.recargoEq),
      numEs(r.total), qCsv('EUR'), qCsv(`${r.trimestre},${r.libro}`)
    ].join(';'));
    return '\uFEFF' + [head].concat(lines).join('\r\n');
  }

  // 3) Puente Quipu (CSV)
  function buildQuipuCsv(rows) {
    const head = ['Tipo', 'Fecha emisión', 'Número', 'Proveedor/Cliente', 'NIF', 'Concepto', 'Base Imponible', '% IVA', 'Cuota IVA', 'Retención IRPF', 'Total', 'Divisa'].join(';');
    const lines = rows.map((r) => [
      qCsv(r.libro === 'Emitidas' ? 'Ingreso' : 'Gasto'),
      qCsv(r.fecha), qCsv((r.serie ? r.serie + '-' : '') + (r.numero || 'S/N')),
      qCsv(r.emisor), qCsv(r.nif), qCsv(r.concepto || r.emisor),
      numEs(r.base), numEs(r.tipoIva), numEs(r.iva), numEs(r.irpf), numEs(r.total), qCsv('EUR')
    ].join(';'));
    return '\uFEFF' + [head].concat(lines).join('\r\n');
  }

  // 4) Puente Contasol (CSV)
  function buildContasolCsv(rows) {
    const head = ['FECHA', 'FACTURA', 'NIF', 'NOMBRE', 'CONCEPTO', 'BASE_IMP', 'PCT_IVA', 'CUOTA_IVA', 'CUOTA_RE', 'RET_IRPF', 'TOTAL'].join(';');
    const lines = rows.map((r) => [
      qCsv(r.fecha), qCsv((r.serie ? r.serie + '-' : '') + (r.numero || '1')),
      qCsv(r.nif), qCsv(r.emisor), qCsv(r.concepto || 'Factura'),
      r.base.toFixed(2), r.tipoIva.toFixed(2), r.iva.toFixed(2), r.recargoEq.toFixed(2), r.irpf.toFixed(2), r.total.toFixed(2)
    ].join(';'));
    return '\uFEFF' + [head].concat(lines).join('\r\n');
  }

  // 5) Puente A3 / Sage (CSV)
  function buildA3SageCsv(rows) {
    const head = ['EJERCICIO', 'PERIODO', 'LIBRO', 'FECHA_DOC', 'NUM_FACTURA', 'NIF_TERCERO', 'RAZON_SOCIAL', 'BASE_IMPONIBLE', 'TIPO_IVA', 'CUOTA_IVA', 'CUOTA_RE', 'RETENCION_IRPF', 'TOTAL_FACTURA'].join(';');
    const lines = rows.map((r) => [
      qCsv(r.periodo.slice(0, 4)), qCsv(r.trimestre.replace(/^\d{4}-Q/, '') + 'T'), qCsv(r.libro.toUpperCase()),
      qCsv(r.fecha), qCsv((r.serie ? r.serie + '-' : '') + (r.numero || '1')),
      qCsv(r.nif), qCsv(r.emisor),
      r.base.toFixed(2), r.tipoIva.toFixed(2), r.iva.toFixed(2), r.recargoEq.toFixed(2), r.irpf.toFixed(2), r.total.toFixed(2)
    ].join(';'));
    return '\uFEFF' + [head].concat(lines).join('\r\n');
  }

  function buildResumenTxt(cliente, periodo, rows) {
    const tot = calcularTotales(rows);
    const alertas = detectarAlertas347(rows);
    return [
      `FISCOIA ESPAÑA — EXPEDIENTE FISCAL DE CLIENTE`,
      `==================================================`,
      `Cliente: ${cliente.nombre}`,
      `NIF / CIF: ${cliente.nif || cliente.cuit || 'Sin indicar'}`,
      `Período: ${labelPeriodo(periodo)} (${periodo})`,
      `Generado: ${new Date().toLocaleString('es-ES')}`,
      ``,
      `TOTALES ACUMULADOS DEL PERÍODO (EUR):`,
      `- Facturas registradas:          ${tot.cantidad}`,
      `- Base Imponible acumulada:      ${fmtEUR(tot.base)}`,
      `- Cuota IVA total (Mod. 303):    ${fmtEUR(tot.iva)} (21%: ${fmtEUR(tot.iva21)} | 10%: ${fmtEUR(tot.iva10)} | 4%: ${fmtEUR(tot.iva4)})`,
      `- Recargo de Equivalencia:       ${fmtEUR(tot.recargoEq)}`,
      `- Retenciones IRPF (111 / 130):  ${fmtEUR(tot.irpf)}`,
      `- TOTAL FACTURADO / RECIBIDO:    ${fmtEUR(tot.total)}`,
      ...(alertas.length ? [
        ``,
        `ALERTA MODELO 347 (> 3.005,06 EUR ANUALES):`,
        ...alertas.map((a) => `  * ${a.emisor} (${a.nif}) — ${fmtEUR(a.total)} en ${a.count} facturas (${a.anio})`)
      ] : []),
      ``,
      `DETALLE DE FACTURAS:`,
      ...rows.map((r, i) => `${i + 1}. [${r.fecha}] ${r.tipo} ${r.serie ? r.serie + '-' : ''}${r.numero} | ${r.emisor} (${r.nif || '-'}) | Base ${fmtEUR(r.base)} | IVA ${r.tipoIva}% ${fmtEUR(r.iva)} | IRPF ${fmtEUR(r.irpf)} | Total ${fmtEUR(r.total)}`)
    ].join('\r\n');
  }

  function triggerDownload(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => {
      URL.revokeObjectURL(url);
      a.remove();
    }, 1000);
  }

  function filtrarPorPeriodo(rows, periodo) {
    if (!periodo) return rows;
    if (/^\d{4}-Q[1-4]$/.test(periodo)) return rows.filter((r) => r.trimestre === periodo);
    return rows.filter((r) => r.periodo === periodo);
  }

  function descargarExcelPeriodo(clienteId, periodo) {
    const cli = getClientesMap()[clienteId];
    if (!cli) return;
    const rows = filtrarPorPeriodo(getHistorial().filter((h) => h.clienteId === clienteId).map(normRow), periodo);
    if (!rows.length) { alert('No hay facturas registradas en este período.'); return; }
    const bytes = buildWorkbookBytes(cli, periodo, rows);
    triggerDownload(
      new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
      `${safeFilename(cli.nombre)}_${periodo}.xlsx`
    );
  }

  function addSpainFilesToFolder(folder, cli, per, list) {
    folder.file(`Facturas_${per}.xlsx`, buildWorkbookBytes(cli, per, list));
    folder.file(`Libro_Registro_AEAT_${per}.csv`, buildAeatCsv(list));
    folder.file(`Importar_Holded_${per}.csv`, buildHoldedCsv(list));
    folder.file(`Importar_Quipu_${per}.csv`, buildQuipuCsv(list));
    folder.file(`Importar_Contasol_${per}.csv`, buildContasolCsv(list));
    folder.file(`Importar_A3_Sage_${per}.csv`, buildA3SageCsv(list));
    folder.file(`Resumen_Fiscal_${per}.txt`, buildResumenTxt(cli, per, list));
  }

  async function descargarZipPeriodo(clienteId, periodo) {
    if (typeof JSZip === 'undefined') { alert('JSZip no está cargado.'); return; }
    const cli = getClientesMap()[clienteId];
    if (!cli) return;
    const rows = filtrarPorPeriodo(getHistorial().filter((h) => h.clienteId === clienteId).map(normRow), periodo);
    if (!rows.length) { alert('No hay facturas registradas en este período.'); return; }

    const zip = new JSZip();
    const folderName = `${safeFilename(cli.nombre)}_${periodo}`;
    const folder = zip.folder(folderName);
    addSpainFilesToFolder(folder, cli, periodo, rows);

    const blob = await zip.generateAsync({ type: 'blob' });
    triggerDownload(blob, `${folderName}.zip`);
  }

  async function descargarTodoHistorialCliente(clienteId) {
    if (typeof JSZip === 'undefined') { alert('JSZip no está cargado.'); return; }
    const cli = getClientesMap()[clienteId];
    if (!cli) return;
    const rows = getHistorial().filter((h) => h.clienteId === clienteId).map(normRow);
    if (!rows.length) { alert('Esta carpeta todavía no tiene facturas registradas.'); return; }

    const grupos = agruparPorClave(rows, modoVista);
    const zip = new JSZip();
    const root = zip.folder(safeFilename(cli.nombre));
    Object.keys(grupos).sort().forEach((per) => {
      const sub = root.folder(per);
      addSpainFilesToFolder(sub, cli, per, grupos[per]);
    });

    const blob = await zip.generateAsync({ type: 'blob' });
    triggerDownload(blob, `Expediente_Completo_${safeFilename(cli.nombre)}.zip`);
  }

  async function descargarTodoGestoriaPeriodo(periodo) {
    if (typeof JSZip === 'undefined') { alert('JSZip no está cargado.'); return; }
    const clientes = getClientesMap();
    const allRows = filtrarPorPeriodo(getHistorial().map(normRow), periodo);
    if (!allRows.length) { alert('Todavía no hay facturas guardadas en carpetas para ese período.'); return; }

    const zip = new JSZip();
    const perTag = periodo || 'Todo_El_Historial';
    const root = zip.folder(`FiscoIA_Espana_Gestoria_${perTag}`);

    const porCliente = {};
    allRows.forEach((r) => {
      if (!porCliente[r.clienteId]) porCliente[r.clienteId] = [];
      porCliente[r.clienteId].push(r);
    });

    const resumenGlobal = [];
    Object.keys(porCliente).forEach((cid) => {
      const cli = clientes[cid] || { id: cid, nombre: cid, nif: '' };
      const cRows = porCliente[cid];
      const tot = calcularTotales(cRows);
      resumenGlobal.push({
        Cliente: cli.nombre,
        NIF_CIF: cli.nif || cli.cuit || '-',
        Periodo: perTag,
        Facturas: tot.cantidad,
        Base_Imponible_EUR: Number(tot.base.toFixed(2)),
        IVA_EUR: Number(tot.iva.toFixed(2)),
        Recargo_Eq_EUR: Number(tot.recargoEq.toFixed(2)),
        IRPF_EUR: Number(tot.irpf.toFixed(2)),
        Total_EUR: Number(tot.total.toFixed(2))
      });

      const grupos = agruparPorClave(cRows, modoVista);
      const cFolder = root.folder(safeFilename(cli.nombre));
      Object.keys(grupos).sort().forEach((per) => {
        const target = periodo ? cFolder : cFolder.folder(per);
        addSpainFilesToFolder(target, cli, per, grupos[per]);
      });
    });

    if (typeof XLSX !== 'undefined' && resumenGlobal.length) {
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(resumenGlobal), 'Resumen_Gestoria');
      root.file(`00_Resumen_General_${perTag}.xlsx`, XLSX.write(wb, { bookType: 'xlsx', type: 'array' }));
    }

    const blob = await zip.generateAsync({ type: 'blob' });
    triggerDownload(blob, `FiscoIA_Espana_Gestoria_${perTag}.zip`);
  }

  function eliminarComprobante(id) {
    if (!confirm('¿Eliminar esta factura del historial del cliente?')) return;
    const hist = getHistorial().filter((h) => h.id !== id);
    saveHistorial(hist);
    render();
  }

  function abrirModalNuevoCliente() {
    const nombre = prompt('Nombre o Razón Social de la nueva carpeta de cliente:\n(Ej: Reformas Ibérica S.L. o María López Autónomo)');
    if (!nombre || !nombre.trim()) return;
    const nif = prompt('NIF / CIF del cliente (opcional, puedes dejarlo vacío):') || '';
    const id = crearClienteRapido(nombre.trim(), nif.trim(), '');
    if (id) {
      carpetaAbiertaId = id;
      periodoSeleccionado = null;
      render();
      mostrarToastCarpeta(`✓ Carpeta "${nombre.trim()}" creada y seleccionada como activa`, id, null);
    }
  }

  function abrirModalFacturaManual(clienteId) {
    const cli = getClientesMap()[clienteId];
    if (!cli) return;
    const emisor = prompt(`Añadir factura manual a "${cli.nombre}"\n1/5 · Proveedor / Emisor:`);
    if (!emisor || !emisor.trim()) return;
    const fecha = prompt('2/5 · Fecha de expedición (DD/MM/AAAA):', new Date().toLocaleDateString('es-ES')) || new Date().toLocaleDateString('es-ES');
    const baseStr = prompt('3/5 · Base Imponible en EUR (ej: 1000):', '0') || '0';
    const tipoIvaStr = prompt('4/5 · Tipo de IVA % (21, 10, 4 o 0):', '21') || '21';
    const irpfStr = prompt('5/5 · Retención IRPF en EUR (0 si no aplica, ej: 150):', '0') || '0';
    const base = parseNumero(baseStr);
    const tipoIva = parseNumero(tipoIvaStr);
    const iva = Number(((base * tipoIva) / 100).toFixed(2));
    const irpf = parseNumero(irpfStr);
    registrarFacturaEnCarpeta(clienteId, {
      archivo: 'Carga_Manual',
      fecha,
      emisor: emisor.trim(),
      tipoComprobante: 'Factura Completa',
      base,
      tipoIva,
      iva,
      irpf,
      total: Number((base + iva - irpf).toFixed(2))
    }, { origen: 'manual' });
    const ym = detectarPeriodoYM(fecha);
    periodoSeleccionado = modoVista === 'trimestre' ? ymATrimestre(ym) : ym;
    render();
  }

  function abrirCarpetaCliente(clienteId, periodo) {
    carpetaAbiertaId = clienteId;
    periodoSeleccionado = periodo || null;
    if (typeof window.switchTab === 'function') window.switchTab('carpetas');
    render();
  }

  // =========================================================================
  // RENDERIZADO DEL PANEL "📁 CARPETAS" (TRIMESTRES Q1-Q4 + MESES YYYY-MM)
  // =========================================================================
  function render() {
    syncSelectoresCliente();
    const root = document.getElementById('panel-carpetas');
    if (!root) return;

    const clientes = getClientesLista();
    const historialNorm = getHistorial().map(normRow);
    const periodosEstudio = Array.from(new Set(historialNorm.map((r) => modoVista === 'trimestre' ? r.trimestre : r.periodo))).sort().reverse();

    if (carpetaAbiertaId) {
      const cli = getClientesMap()[carpetaAbiertaId];
      if (!cli) {
        carpetaAbiertaId = null;
      } else {
        renderVistaCliente(root, cli, historialNorm.filter((r) => r.clienteId === cli.id));
        return;
      }
    }

    const filtrados = clientes.filter((c) => {
      if (!filtroTexto) return true;
      const q = filtroTexto.toLowerCase();
      return String(c.nombre || '').toLowerCase().includes(q) || String(c.nif || c.cuit || '').toLowerCase().includes(q);
    });

    const totalFacturas = historialNorm.length;
    const totalImporte = historialNorm.reduce((s, r) => s + r.total, 0);

    root.innerHTML = `
      <div style="display:flex;justify-content:space-between;align-items:flex-start;flex-wrap:wrap;gap:14px;padding-bottom:14px;border-bottom:1px solid var(--border);">
        <div>
          <div class="section-title" style="margin-bottom:4px;">📁 Carpetas por Cliente · Trimestres (Q1–Q4) y Meses</div>
          <div style="font-size:12.5px;color:var(--text-dim);">
            Cada factura del <strong>Chat</strong> o de <strong>Lotes (50 PDFs)</strong> se acumula automáticamente en el trimestre y mes del cliente · <strong>${totalFacturas}</strong> facturas (${fmtEUR(totalImporte)})
          </div>
        </div>
        <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;">
          <div style="display:inline-flex;background:var(--surface2);border:1px solid var(--border);border-radius:9px;padding:2px;">
            <button type="button" id="carp-modo-q" style="border:none;border-radius:7px;padding:6px 10px;font-size:12px;font-weight:700;cursor:pointer;background:${modoVista === 'trimestre' ? '#10B981' : 'transparent'};color:${modoVista === 'trimestre' ? '#03150E' : 'var(--text-dim)'};">Trimestres (Q1–Q4)</button>
            <button type="button" id="carp-modo-m" style="border:none;border-radius:7px;padding:6px 10px;font-size:12px;font-weight:700;cursor:pointer;background:${modoVista === 'mes' ? '#10B981' : 'transparent'};color:${modoVista === 'mes' ? '#03150E' : 'var(--text-dim)'};">Meses (YYYY-MM)</button>
          </div>
          <button type="button" id="carp-btn-nuevo" style="background:linear-gradient(135deg,#10B981,#059669);color:#03150E;border:none;border-radius:9px;padding:9px 14px;font-size:12.5px;font-weight:700;cursor:pointer;">+ Nueva Carpeta</button>
          ${periodosEstudio.length ? `
            <select id="carp-per-estudio" style="background:var(--surface2);color:var(--text);border:1px solid var(--border);border-radius:9px;padding:8px 10px;font-size:12.5px;">
              <option value="">Todos los períodos</option>
              ${periodosEstudio.map((p) => `<option value="${esc(p)}">${esc(labelPeriodo(p))}</option>`).join('')}
            </select>
            <button type="button" id="carp-btn-zip-estudio" style="background:var(--surface2);color:var(--text);border:1px solid rgba(52,211,153,.4);border-radius:9px;padding:8px 13px;font-size:12.5px;font-weight:600;cursor:pointer;">📦 Descargar Gestoría (.ZIP)</button>
          ` : ''}
        </div>
      </div>

      <div style="display:flex;gap:10px;align-items:center;flex-wrap:wrap;">
        <input type="search" id="carp-search" value="${esc(filtroTexto)}" placeholder="Buscar carpeta por nombre o NIF/CIF..." style="flex:1;min-width:220px;background:var(--surface2);border:1px solid var(--border);border-radius:9px;padding:9px 13px;color:var(--text);font-size:13px;">
        <span style="font-size:12px;color:var(--text-dim);">Guardado 100% local en tu navegador · Compatible con AEAT, Holded, Quipu, Contasol y A3/Sage</span>
      </div>

      ${filtrados.length === 0 ? `
        <div style="background:var(--surface2);border:1px dashed var(--border);border-radius:14px;padding:34px 20px;text-align:center;">
          <div style="font-size:32px;margin-bottom:8px;">📁</div>
          <div style="font-weight:700;font-size:15px;color:var(--text);margin-bottom:6px;">Todavía no has creado carpetas de clientes</div>
          <div style="font-size:13px;color:var(--text-dim);max-width:480px;margin:0 auto 16px;">Crea una carpeta para cada autónomo o pyme de tu gestoría. Cada factura que analices en el Chat o por Lotes se acumulará por trimestre (Q1–Q4) y mes (YYYY-MM), lista para presentar los Modelos 303, 130 y 347.</div>
          <button type="button" id="carp-btn-nuevo-empty" style="background:linear-gradient(135deg,#10B981,#059669);color:#03150E;border:none;border-radius:9px;padding:10px 18px;font-size:13px;font-weight:700;cursor:pointer;">+ Crear mi primera carpeta de cliente</button>
        </div>
      ` : `
        <div style="display:grid;grid-template-columns:repeat(auto-fill,minmax(275px,1fr));gap:14px;">
          ${filtrados.map((c) => {
            const cRows = historialNorm.filter((r) => r.clienteId === c.id);
            const tot = calcularTotales(cRows);
            const trimestres = Object.keys(agruparPorClave(cRows, 'trimestre')).sort().reverse();
            const alertas347 = detectarAlertas347(cRows);
            const esActivo = c.id === getClienteActivoId();
            const nif = c.nif || c.cuit || '';
            return `
              <div class="carpeta-card" data-cid="${esc(c.id)}" style="background:var(--surface2);border:1px solid ${esActivo ? '#10B981' : 'var(--border)'};border-radius:14px;padding:16px;display:flex;flex-direction:column;justify-content:space-between;gap:12px;cursor:pointer;transition:transform .16s ease,border-color .16s ease;">
                <div>
                  <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:8px;margin-bottom:8px;">
                    <span style="font-size:22px;">📁</span>
                    <div style="display:flex;gap:5px;flex-wrap:wrap;justify-content:flex-end;">
                      ${alertas347.length ? `<span style="background:rgba(245,158,11,.18);color:#FBBF24;font-size:10px;font-weight:700;padding:3px 7px;border-radius:999px;">Mod. 347 (${alertas347.length})</span>` : ''}
                      ${esActivo ? '<span style="background:rgba(16,185,129,.16);color:#34D399;font-size:10.5px;font-weight:700;padding:3px 8px;border-radius:999px;">ACTIVO EN CHAT</span>' : `<button type="button" class="btn-activar-carp" data-cid="${esc(c.id)}" style="background:transparent;border:1px solid var(--border);color:var(--text-dim);font-size:10.5px;padding:3px 8px;border-radius:999px;cursor:pointer;">Usar en chat</button>`}
                    </div>
                  </div>
                  <div style="font-weight:700;font-size:15px;color:var(--text);margin-bottom:2px;">${esc(c.nombre)}</div>
                  <div style="font-size:11.5px;color:var(--text-dim);font-family:var(--mono,monospace);">${nif ? 'NIF/CIF ' + esc(nif) : 'Sin NIF/CIF cargado'}</div>
                </div>
                <div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;padding-top:10px;border-top:1px solid var(--border);font-size:12px;">
                  <div><span style="color:var(--text-dim);display:block;font-size:10.5px;">Facturas</span><strong style="color:var(--text);">${tot.cantidad} (${trimestres.length} ${trimestres.length === 1 ? 'trim.' : 'trims.'})</strong></div>
                  <div style="text-align:right;"><span style="color:var(--text-dim);display:block;font-size:10.5px;">Total acumulado</span><strong style="color:#34D399;">${fmtEUR(tot.total)}</strong></div>
                </div>
              </div>
            `;
          }).join('')}
        </div>
      `}
    `;

    const mqBtn = root.querySelector('#carp-modo-q');
    if (mqBtn) mqBtn.onclick = () => { modoVista = 'trimestre'; periodoSeleccionado = null; render(); };
    const mmBtn = root.querySelector('#carp-modo-m');
    if (mmBtn) mmBtn.onclick = () => { modoVista = 'mes'; periodoSeleccionado = null; render(); };
    const btnN = root.querySelector('#carp-btn-nuevo');
    if (btnN) btnN.onclick = abrirModalNuevoCliente;
    const btnNE = root.querySelector('#carp-btn-nuevo-empty');
    if (btnNE) btnNE.onclick = abrirModalNuevoCliente;
    const btnZE = root.querySelector('#carp-btn-zip-estudio');
    if (btnZE) {
      btnZE.onclick = () => {
        const sel = root.querySelector('#carp-per-estudio');
        descargarTodoGestoriaPeriodo(sel ? sel.value : '');
      };
    }
    const search = root.querySelector('#carp-search');
    if (search) {
      search.oninput = (e) => {
        filtroTexto = e.target.value;
        render();
        const s2 = document.getElementById('carp-search');
        if (s2) { s2.focus(); s2.setSelectionRange(s2.value.length, s2.value.length); }
      };
    }
    root.querySelectorAll('.btn-activar-carp').forEach((b) => {
      b.onclick = (e) => {
        e.stopPropagation();
        setClienteActivo(b.dataset.cid);
        render();
      };
    });
    root.querySelectorAll('.carpeta-card').forEach((card) => {
      card.onclick = () => {
        carpetaAbiertaId = card.dataset.cid;
        periodoSeleccionado = null;
        render();
      };
    });
  }

  function renderVistaCliente(root, cli, allRows) {
    const grupos = agruparPorClave(allRows, modoVista);
    const periodos = Object.keys(grupos).sort().reverse();
    if (!periodoSeleccionado || !grupos[periodoSeleccionado]) {
      const ymHoy = detectarPeriodoYM('');
      periodoSeleccionado = periodos[0] || (modoVista === 'trimestre' ? ymATrimestre(ymHoy) : ymHoy);
    }
    const rowsPer = grupos[periodoSeleccionado] || [];
    const totPer = calcularTotales(rowsPer);
    const alertas347 = detectarAlertas347(allRows);
    const esActivo = cli.id === getClienteActivoId();
    const nif = cli.nif || cli.cuit || '';

    root.innerHTML = `
      <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px;padding-bottom:14px;border-bottom:1px solid var(--border);">
        <div style="display:flex;align-items:center;gap:10px;flex-wrap:wrap;">
          <button type="button" id="carp-volver" style="background:var(--surface2);border:1px solid var(--border);color:var(--text);border-radius:8px;padding:7px 12px;font-size:12.5px;font-weight:600;cursor:pointer;">← Todas las carpetas</button>
          <div>
            <div style="font-size:17px;font-weight:800;color:var(--text);">📁 ${esc(cli.nombre)}</div>
            <div style="font-size:11.5px;color:var(--text-dim);">${nif ? 'NIF/CIF ' + esc(nif) + ' · ' : ''}${allRows.length} facturas en ${periodos.length} ${modoVista === 'trimestre' ? 'trimestre(s)' : 'mes(es)'}</div>
          </div>
        </div>
        <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;">
          <div style="display:inline-flex;background:var(--surface2);border:1px solid var(--border);border-radius:8px;padding:2px;">
            <button type="button" id="carp-cli-q" style="border:none;border-radius:6px;padding:6px 10px;font-size:11.5px;font-weight:700;cursor:pointer;background:${modoVista === 'trimestre' ? '#10B981' : 'transparent'};color:${modoVista === 'trimestre' ? '#03150E' : 'var(--text-dim)'};">Q1–Q4</button>
            <button type="button" id="carp-cli-m" style="border:none;border-radius:6px;padding:6px 10px;font-size:11.5px;font-weight:700;cursor:pointer;background:${modoVista === 'mes' ? '#10B981' : 'transparent'};color:${modoVista === 'mes' ? '#03150E' : 'var(--text-dim)'};">YYYY-MM</button>
          </div>
          <button type="button" id="carp-set-activo" style="background:${esActivo ? 'rgba(16,185,129,.18)' : 'var(--surface2)'};border:1px solid ${esActivo ? '#10B981' : 'var(--border)'};color:${esActivo ? '#34D399' : 'var(--text)'};border-radius:8px;padding:8px 12px;font-size:12px;font-weight:600;cursor:pointer;">${esActivo ? '✓ Activo en Chat y Lotes' : 'Activar para sumar facturas'}</button>
          <button type="button" id="carp-add-manual" style="background:var(--surface2);border:1px solid var(--border);color:var(--text);border-radius:8px;padding:8px 12px;font-size:12px;font-weight:600;cursor:pointer;">+ Factura manual</button>
          ${allRows.length ? `<button type="button" id="carp-zip-todo-cli" style="background:var(--surface2);border:1px solid rgba(96,165,250,.4);color:#93C5FD;border-radius:8px;padding:8px 12px;font-size:12px;font-weight:600;cursor:pointer;">🗂️ Todo el expediente (.ZIP)</button>` : ''}
        </div>
      </div>

      <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;">
        <span style="font-size:12px;color:var(--text-dim);font-weight:600;">${modoVista === 'trimestre' ? 'Trimestres:' : 'Meses:'}</span>
        ${periodos.length ? periodos.map((p) => `
          <button type="button" class="carp-per-tab" data-per="${esc(p)}" style="background:${p === periodoSeleccionado ? 'linear-gradient(135deg,#10B981,#059669)' : 'var(--surface2)'};color:${p === periodoSeleccionado ? '#03150E' : 'var(--text)'};border:1px solid ${p === periodoSeleccionado ? '#10B981' : 'var(--border)'};border-radius:999px;padding:6px 13px;font-size:12px;font-weight:700;cursor:pointer;">
            📂 ${esc(labelPeriodo(p))} (${grupos[p].length})
          </button>
        `).join('') : `<span style="font-size:12.5px;color:var(--text-dim);">Aún sin facturas cargadas — activa esta carpeta y sube facturas en el Chat o en Lotes.</span>`}
      </div>

      ${alertas347.length ? `
        <div style="background:rgba(245,158,11,.1);border:1px solid rgba(245,158,11,.45);border-radius:11px;padding:11px 14px;font-size:12.5px;color:var(--text);">
          <strong style="color:#FBBF24;">⚠️ Aviso Modelo 347 (&gt; 3.005,06 € anuales):</strong>
          ${alertas347.map((a) => `<span style="margin-left:8px;"><strong>${esc(a.emisor)}</strong> (${esc(a.nif)}): ${fmtEUR(a.total)}</span>`).join(' · ')}
        </div>
      ` : ''}

      <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:10px;">
        <div style="background:var(--surface2);border:1px solid var(--border);border-radius:12px;padding:13px;">
          <div style="font-size:11px;color:var(--text-dim);text-transform:uppercase;">Facturas (${esc(periodoSeleccionado)})</div>
          <div style="font-size:20px;font-weight:800;color:var(--text);margin-top:3px;">${totPer.cantidad}</div>
        </div>
        <div style="background:var(--surface2);border:1px solid var(--border);border-radius:12px;padding:13px;">
          <div style="font-size:11px;color:var(--text-dim);text-transform:uppercase;">Base Imponible</div>
          <div style="font-size:18px;font-weight:800;color:var(--text);margin-top:3px;">${fmtEUR(totPer.base)}</div>
        </div>
        <div style="background:var(--surface2);border:1px solid var(--border);border-radius:12px;padding:13px;">
          <div style="font-size:11px;color:var(--text-dim);text-transform:uppercase;">IVA (Mod. 303)</div>
          <div style="font-size:18px;font-weight:800;color:#60A5FA;margin-top:3px;">${fmtEUR(totPer.iva)}</div>
        </div>
        <div style="background:var(--surface2);border:1px solid var(--border);border-radius:12px;padding:13px;">
          <div style="font-size:11px;color:var(--text-dim);text-transform:uppercase;">IRPF / Recargo Eq.</div>
          <div style="font-size:18px;font-weight:800;color:#FBBF24;margin-top:3px;">${fmtEUR(totPer.irpf + totPer.recargoEq)}</div>
        </div>
        <div style="background:rgba(16,185,129,.12);border:1px solid rgba(52,211,153,.4);border-radius:12px;padding:13px;">
          <div style="font-size:11px;color:#34D399;text-transform:uppercase;font-weight:700;">Total período</div>
          <div style="font-size:19px;font-weight:800;color:#34D399;margin-top:3px;">${fmtEUR(totPer.total)}</div>
        </div>
      </div>

      ${rowsPer.length ? `
        <div style="display:flex;gap:10px;flex-wrap:wrap;align-items:center;background:var(--surface2);border:1px solid var(--border);border-radius:12px;padding:12px 14px;">
          <span style="font-size:12.5px;font-weight:700;color:var(--text);">Descargar ${esc(labelPeriodo(periodoSeleccionado))}:</span>
          <button type="button" id="carp-dl-xlsx" style="background:linear-gradient(135deg,#10B981,#059669);color:#03150E;border:none;border-radius:8px;padding:8px 14px;font-size:12.5px;font-weight:700;cursor:pointer;">📊 Excel (.xlsx)</button>
          <button type="button" id="carp-dl-zip" style="background:linear-gradient(135deg,#2563EB,#1D4ED8);color:#fff;border:none;border-radius:8px;padding:8px 14px;font-size:12.5px;font-weight:700;cursor:pointer;">📦 ZIP completo (AEAT + Holded + Quipu + Contasol + A3/Sage)</button>
        </div>

        <div style="overflow-x:auto;border:1px solid var(--border);border-radius:12px;background:var(--surface2);">
          <table style="width:100%;border-collapse:collapse;font-size:12.5px;min-width:720px;">
            <thead>
              <tr style="background:var(--surface);border-bottom:1px solid var(--border);text-align:left;color:var(--text-dim);font-size:11px;text-transform:uppercase;">
                <th style="padding:10px 12px;">Fecha</th>
                <th style="padding:10px 12px;">Factura / Serie</th>
                <th style="padding:10px 12px;">Emisor / NIF</th>
                <th style="padding:10px 12px;text-align:right;">Base Imp.</th>
                <th style="padding:10px 12px;text-align:right;">IVA</th>
                <th style="padding:10px 12px;text-align:right;">IRPF / RE</th>
                <th style="padding:10px 12px;text-align:right;">Total</th>
                <th style="padding:10px 10px;"></th>
              </tr>
            </thead>
            <tbody>
              ${rowsPer.slice().reverse().map((r) => `
                <tr style="border-bottom:1px solid var(--border);">
                  <td style="padding:9px 12px;white-space:nowrap;">${esc(r.fecha)}</td>
                  <td style="padding:9px 12px;white-space:nowrap;"><strong>${esc(r.tipo)}</strong>${r.numero ? ' ' + esc((r.serie ? r.serie + '-' : '') + r.numero) : ''}</td>
                  <td style="padding:9px 12px;">${esc(r.emisor)}${r.nif ? '<div style="font-size:11px;color:var(--text-dim);">' + esc(r.nif) + '</div>' : ''}</td>
                  <td style="padding:9px 12px;text-align:right;white-space:nowrap;">${fmtEUR(r.base)}</td>
                  <td style="padding:9px 12px;text-align:right;white-space:nowrap;color:#60A5FA;">${fmtEUR(r.iva)} <span style="font-size:10px;opacity:.75;">(${r.tipoIva}%)</span></td>
                  <td style="padding:9px 12px;text-align:right;white-space:nowrap;color:#FBBF24;">${fmtEUR(r.irpf + r.recargoEq)}</td>
                  <td style="padding:9px 12px;text-align:right;white-space:nowrap;font-weight:700;color:#34D399;">${fmtEUR(r.total)}</td>
                  <td style="padding:9px 10px;text-align:center;"><button type="button" class="carp-del-row" data-rid="${esc(r.id)}" title="Quitar del historial" style="background:none;border:none;color:#F87171;cursor:pointer;font-size:14px;">🗑️</button></td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
      ` : `
        <div style="background:var(--surface2);border:1px dashed var(--border);border-radius:12px;padding:26px;text-align:center;color:var(--text-dim);font-size:13px;">
          No hay facturas en ${esc(labelPeriodo(periodoSeleccionado))}. Deja esta carpeta activa, analiza una factura en el Chat o en Lotes y se sumará aquí al instante.
        </div>
      `}
    `;

    root.querySelector('#carp-volver').onclick = () => { carpetaAbiertaId = null; render(); };
    root.querySelector('#carp-cli-q').onclick = () => { modoVista = 'trimestre'; periodoSeleccionado = null; render(); };
    root.querySelector('#carp-cli-m').onclick = () => { modoVista = 'mes'; periodoSeleccionado = null; render(); };
    root.querySelector('#carp-set-activo').onclick = () => { setClienteActivo(cli.id); render(); };
    root.querySelector('#carp-add-manual').onclick = () => abrirModalFacturaManual(cli.id);
    const btnAll = root.querySelector('#carp-zip-todo-cli');
    if (btnAll) btnAll.onclick = () => descargarTodoHistorialCliente(cli.id);
    const btnXlsx = root.querySelector('#carp-dl-xlsx');
    if (btnXlsx) btnXlsx.onclick = () => descargarExcelPeriodo(cli.id, periodoSeleccionado);
    const btnZip = root.querySelector('#carp-dl-zip');
    if (btnZip) btnZip.onclick = () => descargarZipPeriodo(cli.id, periodoSeleccionado);
    root.querySelectorAll('.carp-per-tab').forEach((b) => {
      b.onclick = () => { periodoSeleccionado = b.dataset.per; render(); };
    });
    root.querySelectorAll('.carp-del-row').forEach((b) => {
      b.onclick = () => eliminarComprobante(b.dataset.rid);
    });
  }

  function init() {
    syncSelectoresCliente();
    const chatSel = document.getElementById('chat-cliente-activo-select');
    if (chatSel) chatSel.addEventListener('change', () => setClienteActivo(chatSel.value));
    const newBtn = document.getElementById('chat-nueva-carpeta-btn');
    if (newBtn) newBtn.addEventListener('click', abrirModalNuevoCliente);
    const verBtn = document.getElementById('chat-ver-carpeta-btn');
    if (verBtn) {
      verBtn.addEventListener('click', () => {
        const cid = getClienteActivoId();
        if (cid) abrirCarpetaCliente(cid, null);
      });
    }
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();

  window.FiscoCarpetas = {
    render,
    syncSelectoresCliente,
    getClienteActivoId,
    setClienteActivo,
    registrarFacturaEnCarpeta,
    autoRegistrarDesdeChat,
    autoRegistrarDesdeLote,
    abrirCarpetaCliente,
    abrirModalNuevoCliente,
    descargarExcelMes: descargarExcelPeriodo,
    descargarZipMes: descargarZipPeriodo,
    descargarTodoHistorialCliente,
    descargarTodoEstudioMes: descargarTodoGestoriaPeriodo
  };
})();
