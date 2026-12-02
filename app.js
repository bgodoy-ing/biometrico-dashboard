/* Panel de asistencia BETON — lee SharePoint con Microsoft Graph usando la sesión del usuario. */
'use strict';

const CFG = {
  clientId: '52abcaa1-b8f3-4c59-bf90-69b03c2cf823',
  tenantId: 'cabd6ee6-577e-40d0-905d-75336bb52c02',
  siteHost: 'workmsp.sharepoint.com',
  sitePath: '/sites/BiometricoBETON',
  diasLaborables: [1, 2, 3, 4, 5], // lunes a viernes (0 = domingo). Sábado y domingo: si marcan se muestra normal; si no, "Fin de semana" (no es falta)
  utcOffsetHoras: -5,            // Colombia, sin horario de verano
  maxDiasConsulta: 93,
  inactividadMin: 30,            // cierra sesión tras 30 min sin actividad
  scopes: ['User.Read', 'Sites.ReadWrite.All'],
};
const DEMO = new URLSearchParams(location.search).has('demo');

// Colores de marcadores en el mapa (3 grupos, paleta validada para daltonismo)
const GRUPO = { 'Entrada': '#2a78d6', 'Salida': '#eb6834', 'Inicio almuerzo': '#1baf7a', 'Fin almuerzo': '#1baf7a' };

const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => [...r.querySelectorAll(s)];
const esc = (v) => String(v ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const pad = (n) => String(n).padStart(2, '0');
const iniciales = (n) => (n || '?').split(/\s+/).filter(Boolean).slice(0, 2).map((p) => p[0]).join('').toUpperCase();
const ICO = {
  users: '<svg viewBox="0 0 24 24"><path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M22 21v-2a4 4 0 0 0-3-3.9M16 3.1a4 4 0 0 1 0 7.8"/></svg>',
  check: '<svg viewBox="0 0 24 24"><path d="M20 6 9 17l-5-5"/></svg>',
  clock: '<svg viewBox="0 0 24 24"><circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/></svg>',
  alert: '<svg viewBox="0 0 24 24"><path d="M10.3 3.9 1.8 18a2 2 0 0 0 1.7 3h17a2 2 0 0 0 1.7-3L13.7 3.9a2 2 0 0 0-3.4 0Z"/><path d="M12 9v4M12 17h.01"/></svg>',
  exit: '<svg viewBox="0 0 24 24"><path d="M9 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h4M16 17l5-5-5-5M21 12H9"/></svg>',
  timer: '<svg viewBox="0 0 24 24"><path d="M10 2h4M12 14l3-3"/><circle cx="12" cy="14" r="8"/></svg>',
};

const state = {
  account: null, me: null, siteId: null, selfiesDriveId: null,
  empleados: [], recs: [], filtrados: [], jornadas: [],
  map: null, mapLayer: null, rango: null, tab: 'resumen',
};

/* ---------------- Autenticación ---------------- */
const redirectUri = location.origin + location.pathname.replace(/index\.html$/, '');
const pca = DEMO ? null : new msal.PublicClientApplication({
  auth: { clientId: CFG.clientId, authority: `https://login.microsoftonline.com/${CFG.tenantId}`, redirectUri },
  cache: { cacheLocation: 'sessionStorage' },
});

async function token() {
  const req = { scopes: CFG.scopes, account: state.account };
  try { return (await pca.acquireTokenSilent(req)).accessToken; }
  catch (e) {
    if (e instanceof msal.InteractionRequiredAuthError) await pca.acquireTokenRedirect(req);
    throw e;
  }
}

async function graph(path, opts = {}) {
  const t = await token();
  const url = path.startsWith('http') ? path : 'https://graph.microsoft.com/v1.0' + path;
  const res = await fetch(url, {
    method: opts.method || 'GET',
    headers: {
      Authorization: 'Bearer ' + t,
      Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly',
      ...(opts.body ? { 'Content-Type': 'application/json' } : {}),
    },
    body: opts.body ? JSON.stringify(opts.body) : undefined,
  });
  if (!res.ok) {
    let msg = res.status + ' ' + res.statusText;
    try { const j = await res.json(); msg = j.error?.message || msg; } catch (_) {}
    const err = new Error(msg); err.status = res.status; throw err;
  }
  return opts.raw ? res : res.json();
}
async function graphAll(path) {
  let out = [], next = path;
  while (next) { const j = await graph(next); out = out.concat(j.value || []); next = j['@odata.nextLink']; }
  return out;
}

/* ---------------- Fechas (hora Colombia) ---------------- */
const offMs = CFG.utcOffsetHoras * 3600e3;
const local = (d) => new Date(d.getTime() + offMs);
const ymdLocal = (d) => { const l = local(d); return `${l.getUTCFullYear()}-${pad(l.getUTCMonth() + 1)}-${pad(l.getUTCDate())}`; };
const minutosLocal = (d) => { const l = local(d); return l.getUTCHours() * 60 + l.getUTCMinutes(); };
const hoy = () => ymdLocal(new Date());
const utcInicioDia = (ymd) => new Date(Date.parse(ymd + 'T00:00:00Z') - offMs);
const addDias = (ymd, n) => { const d = new Date(ymd + 'T00:00:00Z'); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); };
const DIAS = ['dom', 'lun', 'mar', 'mié', 'jue', 'vie', 'sáb'];
const MESES = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
const dow = (ymd) => new Date(ymd + 'T12:00:00Z').getUTCDay();
const fmtFecha = (ymd) => { const [y, m, d] = ymd.split('-'); return `${d}/${m}/${y}`; };
const fmtFechaLarga = (ymd) => { const [, m, d] = ymd.split('-'); return `${DIAS[dow(ymd)]} ${+d} ${MESES[+m - 1]}`; };
const fmtHora = (min) => {
  if (min == null) return '—';
  const h = Math.floor(min / 60), m = min % 60, ap = h < 12 ? 'a. m.' : 'p. m.', h12 = ((h + 11) % 12) + 1;
  return `${h12}:${pad(m)} ${ap}`;
};
const fmtDur = (min) => (min == null ? '—' : `${Math.floor(min / 60)} h ${pad(min % 60)} min`);
const esLaborable = (ymd) => CFG.diasLaborables.includes(dow(ymd));
const fmtHoras = (min) => (min == null ? '' : +(min / 60).toFixed(2));

/* ---------------- UI helpers ---------------- */
function show(view) { ['vLogin', 'vLoading', 'vApp'].forEach((v) => ($('#' + v).hidden = v !== view)); }
function loading(msg) { $('#loadingMsg').textContent = msg; show('vLoading'); }
let toastT;
function toast(msg, err = false) {
  const t = $('#toast'); t.textContent = msg; t.className = 'toast' + (err ? ' err' : ''); t.hidden = false;
  clearTimeout(toastT); toastT = setTimeout(() => (t.hidden = true), 4500);
}
function busy(btn, on) { btn.disabled = on; btn.classList.toggle('spin', on); }

const tip = $('#tip');
function showTip(html, ev) {
  tip.innerHTML = html; tip.hidden = false;
  const r = tip.getBoundingClientRect();
  let x = ev.clientX + 14, y = ev.clientY + 14;
  if (x + r.width > innerWidth - 8) x = ev.clientX - r.width - 14;
  if (y + r.height > innerHeight - 8) y = ev.clientY - r.height - 14;
  tip.style.left = x + 'px'; tip.style.top = y + 'px';
}
document.addEventListener('mousemove', (e) => { const h = e.target.closest('[data-tip]'); if (h) showTip(h.dataset.tip, e); else tip.hidden = true; });

/* ---------------- Arranque ---------------- */
async function init() {
  if (DEMO) return arrancarDemo();
  try {
    await pca.initialize();
    const r = await pca.handleRedirectPromise();
    state.account = r?.account || pca.getAllAccounts()[0] || null;
  } catch (e) {
    console.error(e); show('vLogin'); $('#loginMsg').textContent = 'Error al iniciar sesión: ' + e.message; return;
  }
  if (!state.account) { show('vLogin'); return; }
  await arrancarApp();
}

function mapEmpleado(f) {
  return {
    cedula: f.Title, nombre: `${f.Nombres || ''} ${f.Apellidos || ''}`.trim(),
    correo: (f.Correo || '').toLowerCase().trim(), cargo: f.Cargo || '', area: f.Area || '', sede: f.Sede || '',
    rol: f.Rol || '', activo: f.Activo !== false,
  };
}

async function arrancarApp() {
  try {
    loading('Verificando tu acceso…');
    state.me = await graph('/me?$select=displayName,mail,userPrincipalName');
    state.siteId = (await graph(`/sites/${CFG.siteHost}:${CFG.sitePath}?$select=id`)).id;
    const correos = [state.me.mail, state.me.userPrincipalName].filter(Boolean).map((s) => s.toLowerCase());
    // Llave de acceso: solo el grupo "Administradores Panel" (y los propietarios) pueden leer LogCambios.
    // Los celulares (grupo Dispositivos) no tienen acceso a esa lista, así que no pueden entrar al panel.
    try { await graph(`/sites/${state.siteId}/lists/LogCambios/items?$top=1&$select=id`); }
    catch (e) {
      if (e.status !== 403 && e.status !== 404) throw e;
      show('vLogin');
      $('#btnLogin').lastChild.textContent = ' Ingresar con otra cuenta';
      $('#loginMsg').textContent = `La cuenta ${correos[0] || ''} no pertenece al grupo Administradores Panel. Pide acceso al administrador del sitio.`;
      return;
    }
    const emps = await graphAll(`/sites/${state.siteId}/lists/Empleados/items?$top=999&$expand=fields($select=Title,Nombres,Apellidos,Correo,Cargo,Area,Sede,Rol,Activo)`);
    state.empleados = emps.map((i) => mapEmpleado(i.fields));

    const yo = state.empleados.find((e) => e.correo && correos.includes(e.correo));
    entrar((yo && yo.nombre) || state.me.displayName);
    await consultar();
  } catch (e) {
    console.error(e);
    show('vLogin');
    $('#loginMsg').textContent = e.status === 403 || e.status === 404
      ? 'Tu cuenta no tiene permiso para leer el sitio del biométrico.'
      : 'No se pudo cargar la información: ' + e.message;
  }
}

function entrar(nombre) {
  $('#userName').textContent = nombre;
  $('#userIni').textContent = iniciales(nombre);
  const sel = $('#fEmpleado');
  sel.innerHTML = '<option value="">Todos los empleados</option>' + [...state.empleados]
    .sort((a, b) => a.nombre.localeCompare(b.nombre, 'es'))
    .map((e) => `<option value="${esc(e.cedula)}">${esc(e.nombre)}</option>`).join('');
  aplicarPreset('hoy', false);
  show('vApp');
}

/* ---------------- Periodo ---------------- */
function aplicarPreset(p, run = true) {
  const t = hoy();
  const desde = p === 'hoy' ? t : p === 'mes' ? t.slice(0, 8) + '01' : addDias(t, -(+p - 1));
  $('#fDesde').value = desde; $('#fHasta').value = t;
  $$('.seg button').forEach((b) => b.setAttribute('aria-pressed', b.dataset.preset === p));
  if (run) consultar();
}

/* ---------------- Consulta ---------------- */
async function consultar() {
  const desde = $('#fDesde').value, hasta = $('#fHasta').value;
  if (!desde || !hasta) return toast('Selecciona las fechas desde y hasta.', true);
  if (hasta < desde) return toast('La fecha final debe ser igual o posterior a la inicial.', true);
  const dias = (Date.parse(hasta) - Date.parse(desde)) / 864e5 + 1;
  if (dias > CFG.maxDiasConsulta) return toast(`El periodo máximo es de ${CFG.maxDiasConsulta} días.`, true);

  const btn = $('#btnRefrescar'); busy(btn, true);
  try {
    const fields = DEMO ? demoMarcaciones(desde, hasta) : await leerMarcaciones(desde, hasta);
    state.recs = fields.filter((f) => f.FechaHora).map((f) => {
      const fh = new Date(f.FechaHora);
      return {
        id: f.Title, cedula: f.Cedula || '', nombre: f.NombreEmpleado || '', tipo: f.TipoMarcacion || '',
        fh, dia: ymdLocal(fh), min: minutosLocal(fh),
        lat: Number(f.Latitud), lon: Number(f.Longitud),
        municipio: f.Municipio || '', depto: f.Departamento || '', dispositivo: f.Dispositivo || '',
      };
    }).sort((a, b) => a.fh - b.fh);
    state.rango = { desde, hasta };

    const mpios = [...new Set(state.recs.map((r) => r.municipio).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'es'));
    const cur = $('#fMunicipio').value;
    $('#fMunicipio').innerHTML = '<option value="">Todos los municipios</option>' + mpios.map((m) => `<option ${m === cur ? 'selected' : ''}>${esc(m)}</option>`).join('');
    $('#lblActualizado').textContent = 'Actualizado ' + new Date().toLocaleTimeString('es-CO', { hour: 'numeric', minute: '2-digit' });
    aplicarFiltros();
  } catch (e) {
    console.error(e); toast('Error al consultar: ' + e.message, true);
  } finally { busy(btn, false); }
}

async function leerMarcaciones(desde, hasta) {
  const ini = utcInicioDia(desde).toISOString(), fin = utcInicioDia(addDias(hasta, 1)).toISOString();
  const filtro = encodeURIComponent(`fields/FechaHora ge '${ini}' and fields/FechaHora lt '${fin}'`);
  const sel = 'Title,Cedula,NombreEmpleado,TipoMarcacion,FechaHora,Latitud,Longitud,Municipio,Departamento,Dispositivo';
  const items = await graphAll(`/sites/${state.siteId}/lists/Marcaciones/items?$top=999&$expand=fields($select=${sel})&$filter=${filtro}`);
  return items.map((i) => i.fields);
}

function aplicarFiltros() {
  const emp = $('#fEmpleado').value, tipo = $('#fTipo').value, mpio = $('#fMunicipio').value;
  state.filtrados = state.recs.filter((r) => (!emp || r.cedula === emp) && (!tipo || r.tipo === tipo) && (!mpio || r.municipio === mpio));
  state.jornadas = calcularJornadas(state.recs.filter((r) => (!emp || r.cedula === emp) && (!mpio || r.municipio === mpio)));
  state.planilla = calcularPlanilla(emp, mpio);
  pagina.jornadas = 1; pagina.detalle = 1;
  const { desde, hasta } = state.rango;
  $('#pageSub').textContent = desde === hasta ? `${cap(fmtFechaLarga(desde))} · ${fmtFecha(desde)}` : `Del ${fmtFecha(desde)} al ${fmtFecha(hasta)}`;
  renderTodo();
}
const cap = (s) => s.charAt(0).toUpperCase() + s.slice(1);

function calcularJornadas(recs) {
  const m = new Map();
  for (const r of recs) {
    const k = r.cedula + '|' + r.dia;
    if (!m.has(k)) m.set(k, { dia: r.dia, cedula: r.cedula, nombre: r.nombre, entrada: null, salida: null, ialm: null, falm: null, municipio: r.municipio });
    const j = m.get(k);
    if (r.tipo === 'Entrada' && (j.entrada == null || r.min < j.entrada)) j.entrada = r.min;
    if (r.tipo === 'Salida' && (j.salida == null || r.min > j.salida)) j.salida = r.min;
    if (r.tipo === 'Inicio almuerzo' && (j.ialm == null || r.min < j.ialm)) j.ialm = r.min;
    if (r.tipo === 'Fin almuerzo' && (j.falm == null || r.min > j.falm)) j.falm = r.min;
  }
  return [...m.values()].map((j) => {
    const alm = j.ialm != null && j.falm != null && j.falm > j.ialm ? j.falm - j.ialm : 0;
    const horas = j.entrada != null && j.salida != null && j.salida > j.entrada ? j.salida - j.entrada - alm : null;
    const esHoy = j.dia === hoy();
    const faltan = [];
    if (j.entrada == null) faltan.push('entrada');
    if (j.ialm == null && !(esHoy && j.salida == null)) faltan.push('inicio almuerzo');
    if (j.falm == null && !(esHoy && j.salida == null)) faltan.push('fin almuerzo');
    if (j.salida == null && !esHoy) faltan.push('salida');
    const estado = faltan.length ? 'inc' : esHoy && j.salida == null ? 'curso' : 'ok';
    return { ...j, alm, horas, faltan, estado };
  }).sort((a, b) => (a.dia === b.dia ? a.nombre.localeCompare(b.nombre, 'es') : a.dia < b.dia ? 1 : -1));
}

/* Planilla: cada empleado activo × cada día del periodo, incluidos los días sin registro */
function calcularPlanilla(emp, mpio) {
  const { desde, hasta } = state.rango, t = hoy();
  const porClave = new Map(state.jornadas.map((j) => [j.cedula + '|' + j.dia, j]));
  let emps = state.empleados.filter((e) => e.activo && (!emp || e.cedula === emp));
  if (mpio) { const con = new Set(state.jornadas.map((j) => j.cedula)); emps = emps.filter((e) => con.has(e.cedula)); }
  // Personas con marcaciones que no están en la lista de activos (p. ej. inactivadas después)
  state.jornadas.forEach((j) => { if (!emps.some((e) => e.cedula === j.cedula)) emps.push({ cedula: j.cedula, nombre: j.nombre, activo: false }); });
  emps.sort((a, b) => a.nombre.localeCompare(b.nombre, 'es'));
  const filas = [];
  for (const e of emps) for (let d = desde; d <= hasta; d = addDias(d, 1)) {
    const j = porClave.get(e.cedula + '|' + d);
    if (j) filas.push({ ...j, nombre: e.nombre || j.nombre });
    else {
      const estado = d === t ? 'pend' : e.activo === false ? 'inact' : esLaborable(d) ? 'no' : 'off';
      filas.push({ dia: d, cedula: e.cedula, nombre: e.nombre, entrada: null, salida: null, ialm: null, falm: null, horas: null, faltan: [], estado });
    }
  }
  return { emps, filas };
}
const ESTADO = {
  ok: { txt: 'Registró', pill: 'p-ok', cell: 'c-ok', ico: '✓' },
  curso: { txt: 'En jornada', pill: 'p-info', cell: 'c-ok', ico: '✓' },
  inc: { txt: 'Incompleta', pill: 'p-warn', cell: 'c-inc', ico: '!' },
  no: { txt: 'Sin registro', pill: 'p-bad', cell: 'c-no', ico: '✕' },
  off: { txt: 'Fin de semana', pill: 'p-neutral', cell: 'c-off', ico: '·' },
  inact: { txt: 'Inactivo', pill: 'p-neutral', cell: 'c-off', ico: '·' },
  pend: { txt: 'Pendiente', pill: 'p-neutral', cell: 'c-pend', ico: '…' },
};

/* ---------------- Render ---------------- */
function renderTodo() {
  renderKpis(); renderChartDias(); renderLlegada(); renderSinEntrada(); renderRankAusencias(); renderMunicipios();
  renderJornadas(); renderDetalle();
  if (state.tab === 'mapa') renderMapa();
}

function renderKpis() {
  const P = state.planilla.filas, f = state.filtrados;
  const activos = state.empleados.filter((e) => e.activo).length;
  const conMarca = new Set(f.map((r) => r.cedula)).size;
  const esperados = P.filter((p) => ['ok', 'curso', 'inc', 'no'].includes(p.estado) && esLaborable(p.dia) && p.dia !== hoy());
  const presentes = esperados.filter((p) => p.estado !== 'no').length;
  const sinReg = esperados.length - presentes;
  const pctAs = esperados.length ? Math.round((presentes / esperados.length) * 100) : null;
  const inc = P.filter((p) => p.estado === 'inc').length;
  const completas = state.jornadas.filter((j) => j.horas != null);
  const prom = completas.length ? Math.round(completas.reduce((s, j) => s + j.horas, 0) / completas.length) : null;
  const pct = activos ? Math.min(100, Math.round((conMarca / activos) * 100)) : 0;

  const k = ({ label, ico, cls = '', val, small = '', sub, meter }) => `<div class="kpi">
      <div class="kpi-top"><span>${label}</span><span class="kpi-ico ${cls}">${ico}</span></div>
      <div class="kpi-val">${val}${small ? `<small>${small}</small>` : ''}</div>
      ${meter != null ? `<div class="meter" aria-hidden="true"><i style="width:${meter}%"></i></div>` : ''}
      <div class="kpi-sub">${sub}</div></div>`;
  $('#kpis').innerHTML =
    k({ label: 'Personal que marcó', ico: ICO.users, val: conMarca, small: `/ ${activos}`, meter: pct, sub: `${pct}% de los empleados activos` }) +
    k({ label: 'Asistencia', ico: ICO.check, cls: 'good', val: pctAs == null ? '—' : pctAs, small: pctAs == null ? '' : '%', sub: esperados.length ? `${presentes} de ${esperados.length} días laborables con registro` : 'Sin días laborables cerrados' }) +
    k({ label: 'Días sin registro', ico: ICO.alert, cls: sinReg ? 'bad' : '', val: sinReg, sub: 'Lunes a sábado, sin contar hoy' }) +
    k({ label: 'Horas promedio', ico: ICO.timer, val: prom == null ? '—' : `${Math.floor(prom / 60)}<small>h</small> ${pad(prom % 60)}`, small: prom == null ? '' : 'min', sub: `${completas.length} jornadas con entrada y salida` }) +
    k({ label: 'Jornadas incompletas', ico: ICO.exit, cls: inc ? 'warn' : '', val: inc, sub: 'Falta entrada, almuerzo o salida' });
}

/* Asistencia por día: barras apiladas registraron / sin registro */
function renderChartDias() {
  const { desde, hasta } = state.rango;
  const dias = []; for (let d = desde; d <= hasta; d = addDias(d, 1)) dias.push(d);
  const c = Object.fromEntries(dias.map((d) => [d, { ok: 0, no: 0 }]));
  state.planilla.filas.forEach((p) => {
    if (!c[p.dia]) return;
    if (['ok', 'curso', 'inc'].includes(p.estado)) c[p.dia].ok++;
    else if (p.estado === 'no') c[p.dia].no++;
  });
  const totals = dias.map((d) => c[d].ok + c[d].no);
  const el = $('#chartDias');
  if (!totals.some(Boolean)) { el.innerHTML = '<div class="empty">Sin datos en el periodo</div>'; return; }

  const W = 720, H = 260, L = 34, R = 8, T = 12, B = 30;
  const max = niceMax(Math.max(...totals));
  const y = (v) => T + (H - T - B) * (1 - v / max);
  const step = (W - L - R) / dias.length, bw = Math.min(42, step * 0.62);
  const ticks = [0, max / 2, max];
  const lblEvery = Math.ceil(dias.length / 10);
  let s = `<g class="grid">${ticks.map((t) => `<line x1="${L}" x2="${W - R}" y1="${y(t)}" y2="${y(t)}"/>`).join('')}</g>`;
  s += `<g class="axis">${ticks.map((t) => `<text x="${L - 8}" y="${y(t) + 4}" text-anchor="end">${t}</text>`).join('')}</g>`;
  dias.forEach((d, i) => {
    const x = L + i * step + (step - bw) / 2, { ok, no } = c[d];
    const yOk = y(ok), yTop = y(ok + no), gap = ok && no ? 2 : 0;
    const extra = d === hoy() ? '<div>Hoy: aún pueden marcar</div>' : !esLaborable(d) ? '<div>Fin de semana (no cuenta como falta)</div>' : '';
    const tipHtml = esc(`<b>${cap(fmtFechaLarga(d))}</b><div class="t-row"><i class="sw sw-ok"></i>Registraron: ${ok}</div><div class="t-row"><i class="sw sw-late"></i>Sin registro: ${no}</div>${extra}`);
    s += `<g class="col" data-tip="${tipHtml}">`;
    if (ok) s += barPath(x, yOk, bw, H - B - yOk, !no, 'seg-ok');
    if (no) s += barPath(x, yTop, bw, yOk - yTop - gap, true, 'seg-late');
    s += `<rect class="hit" x="${L + i * step}" y="${T}" width="${step}" height="${H - T - B}"/></g>`;
    if (i % lblEvery === 0) s += `<text class="lab" x="${x + bw / 2}" y="${H - 10}" text-anchor="middle">${dias.length <= 7 ? DIAS[dow(d)] + ' ' + +d.slice(8) : +d.slice(8) + ' ' + MESES[+d.slice(5, 7) - 1]}</text>`;
  });
  s += `<line class="baseline" x1="${L}" x2="${W - R}" y1="${H - B}" y2="${H - B}"/>`;
  el.innerHTML = `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Asistencia por día">${s}</svg>`;
}

/* Barra con extremo superior redondeado (4px) y base recta */
function barPath(x, y, w, h, roundTop, cls) {
  if (h <= 0) return '';
  const r = roundTop ? Math.min(4, h, w / 2) : 0;
  return `<path class="${cls}" d="M${x},${y + h}V${y + r}Q${x},${y} ${x + r},${y}H${x + w - r}Q${x + w},${y} ${x + w},${y + r}V${y + h}Z"/>`;
}
function niceMax(v) {
  if (v <= 4) return 4;
  const p = Math.pow(10, Math.floor(Math.log10(v)));
  for (const m of [1, 1.2, 1.6, 2, 3, 4, 5, 6, 8, 10]) { const c = m * p; if (c >= v && Number.isInteger(c / 2)) return c; }
  return Math.ceil(v / 2) * 2;
}

/* Distribución de las horas de entrada, franjas de 15 min */
function renderLlegada() {
  const el = $('#chartLlegada');
  const ent = state.jornadas.filter((j) => j.entrada != null).map((j) => j.entrada);
  if (!ent.length) { el.innerHTML = '<div class="empty">Sin entradas en el periodo</div>'; return; }
  const ini = Math.floor(Math.min(...ent) / 60) * 60;
  const fin = Math.max(ini + 120, Math.ceil((Math.max(...ent) + 1) / 60) * 60);
  const bins = []; for (let m = ini; m < fin; m += 15) bins.push({ m, n: 0 });
  ent.forEach((v) => { const b = bins[Math.floor((v - ini) / 15)]; if (b) b.n++; });
  const W = 360, H = 260, L = 28, R = 8, T = 12, B = 30;
  const max = niceMax(Math.max(...bins.map((b) => b.n)));
  const y = (v) => T + (H - T - B) * (1 - v / max);
  const step = (W - L - R) / bins.length, bw = step - 2;
  const xOf = (min) => L + ((min - ini) / 15) * step;
  let s = `<g class="grid">${[0, max / 2, max].map((t) => `<line x1="${L}" x2="${W - R}" y1="${y(t)}" y2="${y(t)}"/>`).join('')}</g>`;
  s += `<g class="axis">${[0, max / 2, max].map((t) => `<text x="${L - 6}" y="${y(t) + 4}" text-anchor="end">${t}</text>`).join('')}</g>`;
  bins.forEach((b, i) => {
    const x = L + i * step + 1;
    const t = esc(`<b>${fmtHora(b.m)} – ${fmtHora(b.m + 14)}</b><div>${b.n} ${b.n === 1 ? 'entrada' : 'entradas'}</div>`);
    s += `<g class="col" data-tip="${t}">${b.n ? barPath(x, y(b.n), bw, H - B - y(b.n), true, 'seg-ok') : ''}<rect class="hit" x="${x - 1}" y="${T}" width="${step}" height="${H - T - B}"/></g>`;
  });
  const every = bins.length > 16 ? 120 : 60;
  bins.forEach((b) => { if (b.m % every === 0) s += `<text class="lab" x="${xOf(b.m)}" y="${H - 10}" text-anchor="middle">${fmtHora(b.m).replace(':00', '')}</text>`; });
  s += `<line class="baseline" x1="${L}" x2="${W - R}" y1="${H - B}" y2="${H - B}"/>`;
  el.innerHTML = `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Distribución de las horas de entrada">${s}</svg>`;
}

function renderSinEntrada() {
  const t = hoy(), card = $('#cardSinEntrada');
  if (!state.rango || t < state.rango.desde || t > state.rango.hasta) { card.hidden = true; return; }
  card.hidden = false;
  const conEntrada = new Set(state.recs.filter((r) => r.dia === t && r.tipo === 'Entrada').map((r) => r.cedula));
  const faltan = state.empleados.filter((e) => e.activo && !conEntrada.has(e.cedula)).sort((a, b) => a.nombre.localeCompare(b.nombre, 'es'));
  $('#sinEntradaCount').textContent = faltan.length;
  $('#sinEntrada').innerHTML = faltan.length
    ? faltan.map((e) => `<div class="pitem"><span class="avatar">${esc(iniciales(e.nombre))}</span><div class="p-txt"><div class="p-name">${esc(e.nombre)}</div><div class="p-sub">${esc([e.cargo, e.sede].filter(Boolean).join(' · ') || 'CC ' + e.cedula)}</div></div></div>`).join('')
    : `<div class="allgood">${ICO.check}Todo el personal activo marcó entrada hoy.</div>`;
}

function renderRankAusencias() {
  const m = new Map();
  state.planilla.filas.filter((p) => p.estado === 'no').forEach((p) => {
    const r = m.get(p.cedula) || { nombre: p.nombre, n: 0, ult: p.dia }; r.n++; if (p.dia > r.ult) r.ult = p.dia; m.set(p.cedula, r);
  });
  const arr = [...m.values()].sort((a, b) => b.n - a.n).slice(0, 8);
  $('#rankAusencias').innerHTML = arr.length
    ? arr.map((r) => `<div class="pitem"><span class="avatar">${esc(iniciales(r.nombre))}</span><div class="p-txt"><div class="p-name">${esc(r.nombre)}</div><div class="p-sub">Último: ${cap(fmtFechaLarga(r.ult))}</div></div><span class="pill p-bad">${r.n} ${r.n === 1 ? 'día' : 'días'}</span></div>`).join('')
    : `<div class="allgood">${ICO.check}Todos registraron en los días laborables.</div>`;
}

function renderMunicipios() {
  const c = {};
  state.filtrados.forEach((r) => { const k = r.municipio || 'Sin municipio'; c[k] = (c[k] || 0) + 1; });
  const arr = Object.entries(c).sort((a, b) => b[1] - a[1]).slice(0, 8);
  const max = Math.max(1, ...arr.map((a) => a[1]));
  $('#chartMpios').innerHTML = arr.length
    ? arr.map(([m, n]) => `<div class="hbar" data-tip="${esc(`<b>${esc(m)}</b><div>${n} marcaciones</div>`)}"><span class="hb-name">${esc(m)}</span><span class="hb-n">${n}</span><span class="hb-track"><span class="hb-fill" style="display:block;width:${(n / max) * 100}%"></span></span></div>`).join('')
    : '<div class="empty">Sin marcaciones en el periodo</div>';
}

/* ---------------- Asistencia ---------------- */
function tipPlanilla(p) {
  const e = ESTADO[p.estado];
  let h = `<b>${esc(p.nombre)}</b><div>${cap(fmtFechaLarga(p.dia))} · ${e.txt}</div>`;
  if (p.entrada != null || p.salida != null || p.ialm != null) {
    h += `<div>Entrada: ${fmtHora(p.entrada)}</div><div>Almuerzo: ${fmtHora(p.ialm)} – ${fmtHora(p.falm)}</div><div>Salida: ${fmtHora(p.salida)}</div>`;
    if (p.horas != null) h += `<div>Horas: ${fmtDur(p.horas)}</div>`;
  }
  if (p.faltan?.length) h += `<div>Falta: ${p.faltan.join(', ')}</div>`;
  return esc(h);
}
/* Sábana: un renglón por empleado y por día (incluidos los días sin marcación), ordenada por fecha y nombre */
function estadoTexto(p) {
  if (p.estado === 'inc') return 'Incompleta (falta ' + p.faltan.join(', ') + ')';
  return ESTADO[p.estado].txt;
}
function sabana() {
  const q = $('#qJornadas').value.trim().toLowerCase(), est = $('#fEstado').value;
  return state.planilla.filas
    .filter((p) => !q || p.nombre.toLowerCase().includes(q) || p.cedula.includes(q))
    .filter((p) => !est || (est === 'ok' ? ['ok', 'curso'].includes(p.estado) : p.estado === est))
    .sort((a, b) => (a.dia === b.dia ? a.nombre.localeCompare(b.nombre, 'es') : a.dia < b.dia ? -1 : 1));
}
/* Paginación: 50 renglones por página */
const POR_PAGINA = 50;
const pagina = { jornadas: 1, detalle: 1 };
function paginar(clave, total, render) {
  const paginas = Math.max(1, Math.ceil(total / POR_PAGINA));
  if (pagina[clave] > paginas) pagina[clave] = paginas;
  const p = pagina[clave], ini = (p - 1) * POR_PAGINA;
  const nav = $(clave === 'jornadas' ? '#pgJornadas' : '#pgDetalle');
  nav.hidden = !total;
  nav.innerHTML = `<span class="pg-info">Mostrando <b>${total ? ini + 1 : 0}–${Math.min(ini + POR_PAGINA, total)}</b> de <b>${total.toLocaleString('es-CO')}</b></span>
    <div class="pg-btns">
      <button data-pg="${clave}" data-to="1" ${p === 1 ? 'disabled' : ''} aria-label="Primera página">«</button>
      <button data-pg="${clave}" data-to="${p - 1}" ${p === 1 ? 'disabled' : ''}>‹ Anterior</button>
      <span class="pg-cur">Página ${p} de ${paginas}</span>
      <button data-pg="${clave}" data-to="${p + 1}" ${p === paginas ? 'disabled' : ''}>Siguiente ›</button>
      <button data-pg="${clave}" data-to="${paginas}" ${p === paginas ? 'disabled' : ''} aria-label="Última página">»</button>
    </div>`;
  return [ini, ini + POR_PAGINA];
}
document.addEventListener('click', (e) => {
  const b = e.target.closest('[data-pg]'); if (!b || b.disabled) return;
  pagina[b.dataset.pg] = +b.dataset.to;
  (b.dataset.pg === 'jornadas' ? renderJornadas : renderDetalle)();
  b.closest('.card').scrollIntoView({ behavior: 'smooth', block: 'start' });
});

function renderJornadas() {
  const tb = $('#tblJornadas tbody');
  const filas = sabana();
  const [a, z] = paginar('jornadas', filas.length);
  if (!filas.length) { tb.innerHTML = '<tr><td colspan="8" class="empty">Sin días para mostrar</td></tr>'; return; }
  tb.innerHTML = filas.slice(a, z).map((p) => {
    const vacio = ['no', 'off', 'inact', 'pend'].includes(p.estado);
    const c = (v) => (vacio ? '' : fmtHora(v));
    return `<tr class="r-${p.estado}"><td>${cap(fmtFechaLarga(p.dia))}</td>
      <td><div class="w-name">${esc(p.nombre)}</div><div class="w-sub">CC ${esc(p.cedula)}</div></td>
      <td>${c(p.entrada)}</td><td>${c(p.ialm)}</td><td>${c(p.falm)}</td><td>${c(p.salida)}</td>
      <td class="num">${vacio ? '' : fmtDur(p.horas)}</td>
      <td><span class="pill ${ESTADO[p.estado].pill}">${esc(estadoTexto(p))}</span></td></tr>`;
  }).join('');
}

function renderDetalle() {
  const q = $('#qDetalle').value.trim().toLowerCase();
  const f = [...state.filtrados].reverse().filter((r) => !q || r.nombre.toLowerCase().includes(q) || r.cedula.includes(q));
  $('#detCount').textContent = `${f.length} ${f.length === 1 ? 'registro' : 'registros'} en el periodo`;
  const tb = $('#tblDetalle tbody');
  const [a, z] = paginar('detalle', f.length);
  if (!f.length) { tb.innerHTML = '<tr><td colspan="8" class="empty">Sin marcaciones para mostrar</td></tr>'; return; }
  tb.innerHTML = f.slice(a, z).map((r) => `<tr>
    <td><span class="thumb" data-selfie="${esc(r.id)}">${esc(iniciales(r.nombre))}</span></td>
    <td><div class="w-name">${esc(r.nombre)}</div><div class="w-sub">CC ${esc(r.cedula)}</div></td>
    <td><span class="tipo"><i class="dot" style="background:${GRUPO[r.tipo] || '#98A2B3'}"></i>${esc(r.tipo)}</span></td>
    <td>${fmtFecha(r.dia)}</td><td>${fmtHora(r.min)}</td>
    <td>${esc(r.municipio || '—')}${r.depto && r.depto !== r.municipio ? `<div class="w-sub">${esc(r.depto)}</div>` : ''}</td>
    <td class="muted">${esc((r.dispositivo || '').split('@')[0])}</td>
    <td><button class="link" data-ver="${esc(r.id)}">Ver detalle</button></td></tr>`).join('');
  observarSelfies();
}

/* ---------------- Mapa ---------------- */
function renderMapa() {
  if (!state.map) {
    state.map = L.map('map', { zoomControl: true }).setView([4.6, -74.1], 6);
    L.tileLayer('https://tile.openstreetmap.org/{z}/{x}/{y}.png', {
      maxZoom: 19, attribution: '&copy; OpenStreetMap',
    }).addTo(state.map);
  }
  setTimeout(() => state.map.invalidateSize(), 60);
  if (state.mapLayer) state.mapLayer.remove();
  const pts = state.filtrados.filter((r) => Number.isFinite(r.lat) && Number.isFinite(r.lon) && (r.lat || r.lon));
  state.mapLayer = L.featureGroup(pts.map((r) => L.circleMarker([r.lat, r.lon], {
    radius: 7, color: '#fff', weight: 2, fillColor: GRUPO[r.tipo] || '#98A2B3', fillOpacity: 0.95,
  }).bindPopup(`<b>${esc(r.nombre)}</b><br>${esc(r.tipo)} · ${fmtFecha(r.dia)} · ${fmtHora(r.min)}<br>${esc(r.municipio)}${r.depto && r.depto !== r.municipio ? ', ' + esc(r.depto) : ''}<br><button class="link" data-ver="${esc(r.id)}">Ver detalle y selfie</button>`))).addTo(state.map);
  if (pts.length) state.map.fitBounds(state.mapLayer.getBounds().pad(0.25), { maxZoom: 15 });

  const g = new Map();
  pts.forEach((r) => {
    const k = r.municipio || 'Sin municipio';
    const o = g.get(k) || { nombre: k, depto: r.depto, n: 0, personas: new Set(), lat: 0, lon: 0 };
    o.n++; o.personas.add(r.cedula); o.lat += r.lat; o.lon += r.lon; g.set(k, o);
  });
  const arr = [...g.values()].sort((a, b) => b.n - a.n);
  $('#mapList').innerHTML = arr.length
    ? arr.map((o) => `<button class="loc" data-lat="${o.lat / o.n}" data-lon="${o.lon / o.n}"><div class="l-txt"><div class="l-name">${esc(o.nombre)}</div><div class="l-sub">${esc(o.depto && o.depto !== o.nombre ? o.depto + ' · ' : '')}${o.personas.size} ${o.personas.size === 1 ? 'persona' : 'personas'}</div></div><span class="l-n">${o.n}</span></button>`).join('')
    : '<div class="empty">Sin ubicaciones en el periodo</div>';
}

/* ---------------- Selfies ---------------- */
const selfieCache = new Map();
async function cargarSelfie(id) {
  if (selfieCache.has(id)) return selfieCache.get(id);
  const p = (async () => {
    if (DEMO) return null;
    if (!state.selfiesDriveId) {
      const drives = await graph(`/sites/${state.siteId}/drives?$select=id,name`);
      state.selfiesDriveId = (drives.value.find((d) => d.name === 'Selfies') || {}).id;
    }
    if (!state.selfiesDriveId) return null;
    try {
      const res = await graph(`/drives/${state.selfiesDriveId}/root:/${encodeURIComponent(id)}.jpg:/content`, { raw: true });
      return URL.createObjectURL(await res.blob());
    } catch (e) { return null; }
  })();
  selfieCache.set(id, p);
  return p;
}
let io;
function observarSelfies() {
  io?.disconnect();
  io = new IntersectionObserver((ents) => ents.forEach(async (en) => {
    if (!en.isIntersecting) return;
    io.unobserve(en.target);
    const url = await cargarSelfie(en.target.dataset.selfie);
    if (url) en.target.outerHTML = `<img class="thumb" src="${url}" alt="">`;
  }), { rootMargin: '200px' });
  $$('[data-selfie]').forEach((el) => io.observe(el));
}

async function verDetalle(id) {
  const r = state.recs.find((x) => x.id === id); if (!r) return;
  const extra = '';
  $('#dlgBody').innerHTML = `<div class="d-photo" id="dPhoto">${DEMO ? 'Selfie (no disponible en demostración)' : 'Cargando selfie…'}</div>
    <div class="d-body"><h3>${esc(r.nombre)}</h3><div class="muted">CC ${esc(r.cedula)}</div>
    <dl class="d-grid"><dt>Marcación</dt><dd><span class="tipo"><i class="dot" style="background:${GRUPO[r.tipo] || '#98A2B3'}"></i>${esc(r.tipo)}</span> ${extra}</dd>
    <dt>Fecha y hora</dt><dd>${cap(fmtFechaLarga(r.dia))} · ${fmtHora(r.min)}</dd>
    <dt>Ubicación</dt><dd>${esc(r.municipio || '—')}${r.depto && r.depto !== r.municipio ? ', ' + esc(r.depto) : ''}</dd>
    <dt>Coordenadas</dt><dd><a href="https://www.google.com/maps?q=${r.lat},${r.lon}" target="_blank" rel="noopener">${r.lat.toFixed(5)}, ${r.lon.toFixed(5)} ↗</a></dd>
    <dt>Dispositivo</dt><dd>${esc(r.dispositivo || '—')}</dd></dl></div>`;
  $('#dlg').showModal();
  if (DEMO) return;
  const url = await cargarSelfie(id);
  const box = $('#dPhoto'); if (!box) return;
  if (url) box.outerHTML = `<img class="d-photo" src="${url}" alt="Selfie de ${esc(r.nombre)}">`;
  else box.textContent = 'Esta marcación no tiene selfie';
}

/* ---------------- Auditoría de exportaciones ---------------- */
async function renderAuditoria() {
  const tb = $('#tblAuditoria tbody');
  tb.innerHTML = '<tr><td colspan="4" class="empty">Cargando…</td></tr>';
  try {
    const items = DEMO ? demoAuditoria() : (await graph(`/sites/${state.siteId}/lists/Exportaciones/items?$top=200&$orderby=createdDateTime desc&$expand=fields($select=Usuario,Filtros,Registros)`)).value;
    tb.innerHTML = items.length ? items.map((i) => {
      const d = new Date(i.createdDateTime);
      return `<tr><td>${fmtFecha(ymdLocal(d))} · ${fmtHora(minutosLocal(d))}</td><td>${esc(i.fields.Usuario)}</td><td style="white-space:normal">${esc(i.fields.Filtros)}</td><td class="num">${esc(i.fields.Registros)}</td></tr>`;
    }).join('') : '<tr><td colspan="4" class="empty">Aún no hay exportaciones registradas</td></tr>';
  } catch (e) {
    tb.innerHTML = `<tr><td colspan="4" class="empty">No se pudo leer el registro: ${esc(e.message)}</td></tr>`;
  }
}

/* ---------------- Log de cambios (lista LogCambios, la llena el flujo de alertas) ---------------- */
const fmtFH = (iso) => { if (!iso) return ''; const d = new Date(iso); return `${fmtFecha(ymdLocal(d))} · ${fmtHora(minutosLocal(d))}`; };
async function renderCambios() {
  const tb = $('#tblCambios tbody');
  tb.innerHTML = '<tr><td colspan="6" class="empty">Cargando…</td></tr>';
  try {
    const items = DEMO ? demoCambios() : (await graph(`/sites/${state.siteId}/lists/LogCambios/items?$top=200&$orderby=createdDateTime desc&$expand=fields($select=Title,Registro,ModificadoPor,FechaCreacion,FechaModificacion,Detalle)`)).value;
    tb.innerHTML = items.length ? items.map((i) => {
      const f = i.fields, reg = String(f.Registro || ''), k = reg.indexOf(' - ');
      const regHtml = k > 0 ? `<div>${esc(reg.slice(k + 3))}</div><div class="muted" style="font-size:12px">${esc(reg.slice(0, k))}</div>` : esc(reg);
      return `<tr><td><b>${fmtFH(f.FechaModificacion || i.createdDateTime)}</b></td><td>${esc(f.ModificadoPor)}</td><td>${regHtml}</td><td><span class="pill p-warn">${esc(f.Title)}</span></td><td>${fmtFH(f.FechaCreacion)}</td><td>${esc(f.Detalle)}</td></tr>`;
    }).join('') : '<tr><td colspan="6" class="empty">Sin cambios detectados: nadie ha modificado registros por fuera de la app</td></tr>';
  } catch (e) {
    const sinPermiso = /403|denied|forbidden|itemNotFound|404/i.test(e.message);
    tb.innerHTML = `<tr><td colspan="6" class="empty">${sinPermiso ? 'Tu cuenta no tiene permiso para ver el log de cambios. Pide acceso de lectura a la lista LogCambios.' : 'No se pudo leer el log: ' + esc(e.message)}</td></tr>`;
  }
}

/* ---------------- Exportación controlada ---------------- */
async function exportar() {
  if (!state.filtrados.length) return toast('No hay datos para exportar con estos filtros.', true);
  const btn = $('#btnExportar'); btn.disabled = true;
  const usuario = DEMO ? 'demo' : state.me.mail || state.me.userPrincipalName;
  const filtros = [`Desde ${fmtFecha(state.rango.desde)}`, `Hasta ${fmtFecha(state.rango.hasta)}`,
    $('#fEmpleado').value && `Empleado ${$('#fEmpleado').selectedOptions[0].text}`,
    $('#fTipo').value && `Tipo ${$('#fTipo').value}`, $('#fMunicipio').value && `Municipio ${$('#fMunicipio').value}`].filter(Boolean).join(' · ');
  try {
    // 1) Registrar la exportación. Si no se puede registrar, no se descarga.
    if (!DEMO) await graph(`/sites/${state.siteId}/lists/Exportaciones/items`, {
      method: 'POST',
      body: { fields: { Title: 'Exportación ' + new Date().toISOString(), Usuario: usuario, Filtros: filtros, Registros: String(state.filtrados.length) } },
    });
  } catch (e) {
    console.error(e); btn.disabled = false;
    return toast('No se pudo registrar la exportación, por eso no se descargó. ' + e.message, true);
  }
  // 2) Generar el Excel
  const wb = XLSX.utils.book_new();
  const marc = state.filtrados.map((r) => ({
    Fecha: fmtFecha(r.dia), Hora: fmtHora(r.min), Cedula: r.cedula, Empleado: r.nombre, Tipo: r.tipo,
    Municipio: r.municipio, Departamento: r.depto, Latitud: r.lat, Longitud: r.lon,
    Mapa: `https://www.google.com/maps?q=${r.lat},${r.lon}`, Dispositivo: r.dispositivo, IdMarcacion: r.id,
  }));
  const hm = (min) => (min == null ? '' : fmtHora(min));
  // Sábana: la misma tabla de la pantalla (respeta búsqueda y filtro de estado)
  const sabanaXls = sabana().map((p) => {
    const vacio = ['no', 'off', 'inact', 'pend'].includes(p.estado);
    const v = (m) => (vacio ? '' : hm(m));
    return {
      Fecha: fmtFecha(p.dia), Dia: cap(DIAS[dow(p.dia)]), Empleado: p.nombre, Cedula: p.cedula,
      Entrada: v(p.entrada), 'Inicio almuerzo': v(p.ialm), 'Fin almuerzo': v(p.falm), Salida: v(p.salida),
      Horas: vacio ? '' : fmtHoras(p.horas), Estado: p.estado === 'no' ? 'SIN REGISTRO' : estadoTexto(p),
    };
  });
  const info = [
    { Campo: 'Exportado por', Valor: usuario }, { Campo: 'Fecha de exportación', Valor: new Date().toLocaleString('es-CO', { timeZone: 'America/Bogota' }) },
    { Campo: 'Filtros', Valor: filtros }, { Campo: 'Marcaciones', Valor: state.filtrados.length },
    { Campo: 'Días laborables', Valor: 'Lunes a viernes: un día sin marcaciones figura como "Sin registro". Sábado y domingo: si no hay marcaciones figura como "Fin de semana" y no cuenta como falta.' },
    { Campo: 'Horas trabajadas', Valor: 'Salida − entrada − almuerzo. Vacío si falta la entrada o la salida.' },
    { Campo: 'Aviso', Valor: 'Información confidencial de BETON INGENIEROS. Esta exportación quedó registrada.' },
  ];
  const ws = (rows, widths) => { const s = XLSX.utils.json_to_sheet(rows); s['!cols'] = widths.map((w) => ({ wch: w })); return s; };
  const sab = ws(sabanaXls, [12, 6, 32, 14, 12, 15, 13, 12, 8, 40]);
  sab['!autofilter'] = { ref: `A1:J${sabanaXls.length + 1}` };
  XLSX.utils.book_append_sheet(wb, sab, 'Sábana');
  XLSX.utils.book_append_sheet(wb, ws(marc, [12, 12, 14, 30, 16, 18, 18, 12, 12, 44, 28, 38]), 'Marcaciones');
  XLSX.utils.book_append_sheet(wb, ws(info, [26, 80]), 'Info');
  XLSX.writeFile(wb, `Asistencia_BETON_${state.rango.desde}_a_${state.rango.hasta}.xlsx`);
  btn.disabled = false;
  toast('Exportación generada y registrada.');
}

/* ---------------- Navegación y eventos ---------------- */
const TITULOS = { resumen: 'Resumen', mapa: 'Mapa de marcaciones', jornadas: 'Asistencia', detalle: 'Marcaciones', auditoria: 'Registro de exportaciones', cambios: 'Log de cambios' };
function irA(tab) {
  state.tab = tab;
  $$('.nav-item').forEach((b) => (b.dataset.tab === tab ? b.setAttribute('aria-current', 'page') : b.removeAttribute('aria-current')));
  $$('.tab').forEach((t) => (t.hidden = t.id !== 'tab-' + tab));
  $('#pageTitle').textContent = TITULOS[tab];
  $('.filterbar').hidden = tab === 'auditoria' || tab === 'cambios';
  if (tab === 'mapa' && state.rango) renderMapa();
  if (tab === 'auditoria') renderAuditoria();
  if (tab === 'cambios') { $('#pageSub').textContent = 'Alertas de ediciones hechas por fuera de la app'; renderCambios(); }
  else if (state.rango) $('#pageSub').textContent = state.rango.desde === state.rango.hasta ? `${cap(fmtFechaLarga(state.rango.desde))} · ${fmtFecha(state.rango.desde)}` : `Del ${fmtFecha(state.rango.desde)} al ${fmtFecha(state.rango.hasta)}`;
}
$$('.nav-item').forEach((b) => b.addEventListener('click', () => irA(b.dataset.tab)));
$$('.seg button').forEach((b) => b.addEventListener('click', () => aplicarPreset(b.dataset.preset)));
['#fDesde', '#fHasta'].forEach((s) => $(s).addEventListener('change', () => { $$('.seg button').forEach((b) => b.setAttribute('aria-pressed', 'false')); consultar(); }));
['#fEmpleado', '#fTipo', '#fMunicipio'].forEach((s) => $(s).addEventListener('change', () => state.rango && aplicarFiltros()));
$('#qJornadas').addEventListener('input', () => { pagina.jornadas = 1; renderJornadas(); });
$('#fEstado').addEventListener('change', () => { pagina.jornadas = 1; renderJornadas(); });
$('#qDetalle').addEventListener('input', () => { pagina.detalle = 1; renderDetalle(); });
$('#btnRefrescar').addEventListener('click', consultar);
$('#btnExportar').addEventListener('click', exportar);
$('#btnLogin').addEventListener('click', () => {
  $('#loginMsg').textContent = '';
  pca.loginRedirect({ scopes: CFG.scopes, prompt: state.account ? 'select_account' : undefined });
});
$('#btnLogout').addEventListener('click', () => (DEMO ? location.assign(redirectUri) : pca.logoutRedirect({ account: state.account, postLogoutRedirectUri: redirectUri })));
document.addEventListener('click', (e) => {
  const v = e.target.closest('[data-ver]'); if (v) return verDetalle(v.dataset.ver);
  const l = e.target.closest('.loc'); if (l && state.map) state.map.setView([+l.dataset.lat, +l.dataset.lon], 14);
});

let idleT;
function resetIdle() {
  clearTimeout(idleT);
  if (state.account && !DEMO) idleT = setTimeout(() => pca.logoutRedirect({ account: state.account, postLogoutRedirectUri: redirectUri }), CFG.inactividadMin * 60e3);
}
['click', 'keydown', 'touchstart'].forEach((ev) => document.addEventListener(ev, resetIdle, { passive: true }));

/* ---------------- Modo demostración (?demo) ---------------- */
function rnd(seed) { let s = seed; return () => ((s = (s * 16807) % 2147483647) / 2147483647); }
const DEMO_EMP = [
  ['1010', 'Carlos Rodríguez', 'Maestro de obra', 'Bogotá'], ['1011', 'Luisa Fernández', 'Residente de obra', 'Bogotá'],
  ['1012', 'Andrés Gómez', 'Oficial', 'Soacha'], ['1013', 'Diana Martínez', 'Inspectora SST', 'Chía'],
  ['1014', 'Jorge Herrera', 'Ayudante', 'Soacha'], ['1015', 'Paola Castillo', 'Almacenista', 'Bogotá'],
  ['1016', 'Miguel Torres', 'Oficial', 'Funza'], ['1017', 'Sandra López', 'Auxiliar administrativa', 'Bogotá'],
  ['1018', 'Felipe Ramírez', 'Ayudante', 'Mosquera'], ['1019', 'Natalia Rojas', 'Topógrafa', 'Chía'],
  ['1020', 'Óscar Vargas', 'Operador', 'Funza'], ['1021', 'Camila Pérez', 'Ingeniera de costos', 'Bogotá'],
];
const DEMO_MP = { 'Bogotá': [4.651, -74.092, 'Bogotá, D.C.'], 'Soacha': [4.579, -74.218, 'Cundinamarca'], 'Chía': [4.862, -74.036, 'Cundinamarca'], 'Funza': [4.716, -74.212, 'Cundinamarca'], 'Mosquera': [4.706, -74.231, 'Cundinamarca'] };
function arrancarDemo() {
  $('#demoBanner').hidden = false;
  state.empleados = DEMO_EMP.map(([c, n, cargo, sede]) => ({ cedula: c, nombre: n, cargo, sede, activo: true, rol: 'Empleado' }));
  entrar('Usuario demostración');
  const q = new URLSearchParams(location.search);
  if (q.get('preset')) aplicarPreset(q.get('preset'), false);
  consultar().then(() => q.get('tab') && irA(q.get('tab')));
}
function demoMarcaciones(desde, hasta) {
  const out = [];
  for (let d = desde; d <= hasta; d = addDias(d, 1)) {
    if (dow(d) === 0) continue;
    const r = rnd(+d.replace(/-/g, ''));
    const esHoy = d === hoy(), ahora = minutosLocal(new Date());
    DEMO_EMP.forEach(([ced, nom, , sede], i) => {
      if (r() < 0.08) return;
      const [la, lo, dep] = DEMO_MP[sede];
      const base = i === 4 || i === 8 ? 405 + r() * 45 : 385 + r() * 40;
      const t = [['Entrada', base], ['Inicio almuerzo', 720 + r() * 15], ['Fin almuerzo', 775 + r() * 15], ['Salida', 1020 + r() * 40]];
      t.forEach(([tipo, min], k) => {
        if (esHoy && min > ahora) return;
        if (!esHoy && tipo === 'Salida' && r() < 0.05) return;
        const m = Math.round(min), iso = new Date(utcInicioDia(d).getTime() + m * 60e3).toISOString();
        out.push({ Title: `${d}-${ced}-${k}`, Cedula: ced, NombreEmpleado: nom, TipoMarcacion: tipo, FechaHora: iso,
          Latitud: la + (r() - 0.5) * 0.03, Longitud: lo + (r() - 0.5) * 0.03, Municipio: sede === 'Bogotá' ? 'Bogotá, D.C.' : sede, Departamento: dep, Dispositivo: 'marcacion.obra@empresa.com' });
      });
    });
  }
  return out;
}
function demoAuditoria() {
  return [3, 26, 50].map((h, i) => ({ createdDateTime: new Date(Date.now() - h * 3600e3).toISOString(),
    fields: { Usuario: 'admin@empresa.com', Filtros: ['Desde 01/11/2026 · Hasta 30/11/2026', 'Desde 24/11/2026 · Hasta 30/11/2026 · Municipio Soacha', 'Desde 01/11/2026 · Hasta 15/11/2026'][i], Registros: ['1180', '96', '540'][i] } }));
}

function demoCambios() {
  const h = (x) => new Date(Date.now() - x * 3600e3).toISOString();
  return [{ createdDateTime: h(5), fields: { Title: 'Marcaciones', Registro: 'e4512de4-9112-4424-bce4-075b8d02a09a - Camila Pérez', ModificadoPor: 'cuenta.celular@empresa.com', FechaCreacion: h(30), FechaModificacion: h(5.1), Detalle: 'Tipo: Fin almuerzo / Fecha marcada: 01/12/2026 02:00 PM / Versión: 3.0' } }];
}

init().then(resetIdle);
