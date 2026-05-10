// ═══════════════════════════════════════════════
//  EXTRA COMPANIES — edit freely, not from CSV
// ═══════════════════════════════════════════════
let extraCompanies = [];

// ═══════════════════════════════════════════════
//  CSV PARSING
// ═══════════════════════════════════════════════
function parseExcel(arrayBuffer) {
  const wb = XLSX.read(arrayBuffer, { type: 'array' });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const raw = XLSX.utils.sheet_to_json(ws, { defval: '', raw: false });

  // Normalizar: años como string, limpiar espacios
  return raw.map(row => {
    const clean = {};
    for (const [k, v] of Object.entries(row)) {
      //const key = String(k).trim();
      //clean[key] = String(v).trim();
      const raw = String(k).trim();
      const key = /^\d{4}(\.\d+)?$/.test(raw) ? String(parseInt(raw)) : raw;
      clean[key] = String(v).trim();
    }
    return clean;
  });
}

// ═══════════════════════════════════════════════
//  RUBRO COLORS
// ═══════════════════════════════════════════════
const RUBRO_COLORS = {
  'Minería': { bg: 'rgba(251,191,36,0.12)', color: '#FBbf24' },
  'Industria Eléctrica (Energía)': { bg: 'rgba(52,211,153,0.12)', color: '#34D399' },
  'Hidrocarburos': { bg: 'rgba(249,115,22,0.12)', color: '#F97316' },
  'Fertilizantes': { bg: 'rgba(132,204,22,0.12)', color: '#84CC16' },
  'Industria': { bg: 'rgba(139,92,246,0.12)', color: '#8B5CF6' },
  'Transportes': { bg: 'rgba(59,130,246,0.12)', color: '#3B82F6' },
  'Telecomunicaciones': { bg: 'rgba(236,72,153,0.12)', color: '#EC4899' },
  'Servicios': { bg: 'rgba(20,184,166,0.12)', color: '#14B8A6' },
  'Logística': { bg: 'rgba(99,102,241,0.12)', color: '#6366F1' },
  'Salud y Belleza': { bg: 'rgba(244,63,94,0.12)', color: '#F43F5E' },
  'Alimento Balanceado': { bg: 'rgba(245,158,11,0.12)', color: '#F59E0B' },
  'Industria Automotriz': { bg: 'rgba(6,182,212,0.12)', color: '#06B2D4' },
  'Forestal': { bg: 'rgba(34,197,94,0.12)', color: '#22C55E' },
  'Industria Química': { bg: 'rgba(168,85,247,0.12)', color: '#A855F7' },
  'Vestimenta': { bg: 'rgba(251,113,133,0.12)', color: '#FB7185' },
  'Industria de Calzado': { bg: 'rgba(251,146,60,0.12)', color: '#FB923C' },
};
function getRubroStyle(rubro) {
  const r = (rubro || '').trim();
  for (const key of Object.keys(RUBRO_COLORS)) {
    if (r.toLowerCase().includes(key.toLowerCase())) return RUBRO_COLORS[key];
  }
  return { bg: 'rgba(255,255,255,0.08)', color: '#9CA3AF' };
}

// ═══════════════════════════════════════════════
//  APP STATE
// ═══════════════════════════════════════════════
let allCompanies = [];
let allYears = [];
let latestYear = '';
let activeRubro = 'ALL';
let searchTerm = '';
let sortMode = 'ranking';
let sortDir  = 'desc';
let sortExtraDir = 'asc';
let userHasSorted = false;


//Boton ordenar extra companies
function toggleSortMenuExtra() {
  document.getElementById('sortMenuExtra').classList.toggle('open');
}

document.addEventListener('click', e => {
  const wrapper = document.getElementById('sortWrapperExtra');
  if (wrapper && !wrapper.contains(e.target)) {
    document.getElementById('sortMenuExtra').classList.remove('open');
  }
});

document.addEventListener('click', e => {
  const opt = e.target.closest('.sort-opt-extra');
  if (!opt) return;
  sortExtraDir = opt.dataset.dir;
  document.getElementById('sortLabelExtra').textContent = opt.textContent.trim();
  document.getElementById('sortArrowExtra').textContent = sortExtraDir === 'asc' ? '↑' : '↓';
  document.querySelectorAll('.sort-opt-extra').forEach(o => o.classList.remove('active'));
  opt.classList.add('active');
  document.getElementById('sortMenuExtra').classList.remove('open');
  renderExtra();
});


//Boton ordenar principal
function toggleSortMenu() {
  document.getElementById('sortMenu').classList.toggle('open');
}

document.addEventListener('click', e => {
  const wrapper = document.getElementById('sortWrapper');
  if (wrapper && !wrapper.contains(e.target)) {
    document.getElementById('sortMenu').classList.remove('open');
  }
});

document.addEventListener('click', e => {
  const opt = e.target.closest('.sort-opt');
  if (!opt) return;
  sortMode = opt.dataset.sort;
  sortDir  = opt.dataset.dir;
  document.getElementById('sortLabel').textContent = opt.textContent.trim();
  document.getElementById('sortArrow').textContent = sortDir === 'asc' ? '↑' : '↓';
  document.querySelectorAll('.sort-opt').forEach(o => o.classList.remove('active'));
  opt.classList.add('active');
  document.getElementById('sortMenu').classList.remove('open');
  userHasSorted = true;
  renderAll();
});
// ═══════════════════════════════════════════════
//  LOAD & RENDER
// ═══════════════════════════════════════════════
async function loadFuentes() {
  const paths = ['Fuentes.xlsx', './Fuentes.xlsx'];
  for (const p of paths) {
    try {
      const r = await fetch(p);
      if (r.ok) {
        const buffer = await r.arrayBuffer();
        const wb = XLSX.read(buffer, { type: 'array' });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(ws, { defval: '', raw: false });

        const list = document.getElementById('fuentesList');
        list.innerHTML = '';

        [...rows].reverse().forEach(row => {
          const year = String(row['Año'] || row['Ano'] || row['año'] || '').trim();
          const link = String(row['Link'] || row['link'] || row['URL'] || '').trim();
          if (!year) return;

          const item = document.createElement('div');
          item.className = 'fuente-item';
          item.innerHTML = `
            <span class="fuente-year">${year}</span>
            ${link
              ? `<a class="fuente-link" href="${link}" target="_blank" rel="noopener">Ver fuente →</a>`
              : `<span class="fuente-no-link">Sin link</span>`
            }`;
          list.appendChild(item);
        });
        return;
      }
    } catch(e) { /* silencioso */ }
  }
  document.getElementById('fuentesList').innerHTML = '<span class="fuentes-loading">Fuentes.xlsx no encontrado</span>';
}
async function loadExtraData() {
  const paths = ['EmpresasRecomendadas.xlsx', './EmpresasRecomendadas.xlsx'];
  for (const p of paths) {
    try {
      const r = await fetch(p);
      if (r.ok) {
        const buffer = await r.arrayBuffer();
        extraCompanies = parseExcel(buffer);
        console.log(`EmpresasRecomendadas cargado: ${extraCompanies.length} empresas`);
        return;
      }
    } catch(e) { /* silencioso */ }
  }
  console.warn('EmpresasRecomendadas.xlsx no encontrado');
}
async function loadData() {
  const paths = [
    'PosiblesEmpresasCandidatas.xlsx',
    './PosiblesEmpresasCandidatas.xlsx',
  ];

  let buffer = null;
  for (const p of paths) {
    try {
      console.log(`Intentando cargar Excel desde: ${p}`);
      const r = await fetch(p);
      if (r.ok) {
        buffer = await r.arrayBuffer();
        console.log(`Excel cargado exitosamente desde: ${p}`);
        break;
      }
    } catch(e) {
      console.warn(`No se pudo cargar Excel desde: ${p}`);
    }
  }

  if (!buffer) {
    document.getElementById('loadingState').innerHTML = `
      <div class="icon">📂</div>
      <p style="color:var(--gold);font-weight:600;margin-bottom:8px">Archivo no encontrado</p>
      <p style="color:var(--muted);font-size:0.85rem;max-width:400px;margin:0 auto;line-height:1.6">
        Asegúrate de que <strong style="color:var(--white)">PosiblesEmpresasCandidatas.xlsx</strong>
        esté en la misma carpeta y que el servidor esté corriendo.
      </p>`;
    return;
  }

  allCompanies = parseExcel(buffer);

  const headers = Object.keys(allCompanies[0] || {});
  allYears = Object.keys(allCompanies[0] || {}).filter(h => /^\d{4}$/.test(h)).sort();
  latestYear = allYears[allYears.length - 1] || '';

  const currentYear = new Date().getFullYear();
  document.getElementById('latestYearLbl').textContent =  parseInt(latestYear);
  document.getElementById('rankYear').textContent = currentYear;
  document.getElementById('primaryTag').querySelector('span').textContent = currentYear;

  const withLatest = allCompanies.filter(c => (c[latestYear] || '').toLowerCase() === 'x').length;
  const rubros = new Set(allCompanies.map(c => (c['Rubro'] || '').trim()).filter(Boolean));
  document.getElementById('statTotal').textContent = allCompanies.length;
  document.getElementById('statLatest').textContent = withLatest;
  document.getElementById('statRubros').textContent = rubros.size;

  buildRubroFilters(rubros);
  renderAll();
  await loadFuentes();
  await loadExtraData();
  renderExtra();

  document.getElementById('loadingState').style.display = 'none';
  document.getElementById('appContent').style.display = 'block';
}

function countYears(company) {
  return allYears.filter(y => (company[y] || '').toLowerCase() === 'x').length;
}

function hasLatest(company) {
  return (company[latestYear] || '').toLowerCase() === 'x';
}

function getTopYearCounts() {
  const counts = allCompanies
    .filter(c => countYears(c) > 0)
    .map(c => countYears(c));
  const unique = [...new Set(counts)].sort((a, b) => b - a);
  return [unique[0], unique[1], unique[2]]; // top 3 valores distintos
}

function sortedCompanies(companies) {
  return [...companies].sort((a, b) => {

    if (sortMode === 'alpha') {
      const aName = (a['Marca'] || a['Empresa (Razon Social)'] || '').toLowerCase();
      const bName = (b['Marca'] || b['Empresa (Razon Social)'] || '').toLowerCase();
      return sortDir === 'asc' ? aName.localeCompare(bName) : bName.localeCompare(aName);
    }

    if (sortMode === 'year') {
      if (sortDir === 'desc') {
        // Año más reciente con utilidades primero
        const aY = [...allYears].reverse().find(y => (a[y] || '').toLowerCase() === 'x') || '0000';
        const bY = [...allYears].reverse().find(y => (b[y] || '').toLowerCase() === 'x') || '0000';
        return bY.localeCompare(aY);
      } else {
        // Año más antiguo con utilidades primero
        const aY = allYears.find(y => (a[y] || '').toLowerCase() === 'x') || '9999';
        const bY = allYears.find(y => (b[y] || '').toLowerCase() === 'x') || '9999';
        return aY.localeCompare(bY);
      }
    }

    // ranking: SOLO por cantidad de años
    const aYears = countYears(a);
    const bYears = countYears(b);
    if (aYears !== bYears) {
      return sortDir === 'desc' ? bYears - aYears : aYears - bYears;
    }
    // empate: alfabético
    const aName = (a['Marca'] || a['Empresa (Razon Social)'] || '').toLowerCase();
    const bName = (b['Marca'] || b['Empresa (Razon Social)'] || '').toLowerCase();
    return aName.localeCompare(bName);
  });
}

function getFilteredCompanies() {
  let list = allCompanies.filter(c => countYears(c) > 0);
  if (activeRubro !== 'ALL') {
    list = list.filter(c => (c['Rubro'] || '').trim().toLowerCase().includes(activeRubro.toLowerCase()));
  }
  if (searchTerm) {
    const t = searchTerm.toLowerCase();
    list = list.filter(c =>
      (c['Marca'] || '').toLowerCase().includes(t) ||
      (c['Empresa (Razon Social)'] || '').toLowerCase().includes(t) ||
      (c['Rubro'] || '').toLowerCase().includes(t)
    );
  }

  // Orden inicial: primero las del último año, luego por cantidad de años
  if (!userHasSorted) {
    return [...list].sort((a, b) => {
      const aL = hasLatest(a) ? 1 : 0;
      const bL = hasLatest(b) ? 1 : 0;
      if (bL !== aL) return bL - aL;
      return countYears(b) - countYears(a);
    });
  }

  return sortedCompanies(list);
}

function renderAll() {
  const companies = getFilteredCompanies();
  const grid = document.getElementById('cardsGrid');
  const empty = document.getElementById('emptyState');
  grid.innerHTML = '';

  if (companies.length === 0) {
    empty.style.display = 'block';
    return;
  }
  empty.style.display = 'none';

  companies.forEach((c, idx) => {
    grid.appendChild(buildCard(c, idx));
  });
}

function buildCard(c, idx) {
  const brand = c['Marca'] || c['Empresa (Razon Social)'] || '—';
  const rubro = (c['Rubro'] || '').trim();
  const link = c['Link'] || '';
    const favicon = link 
    ? `<img src="https://www.google.com/s2/favicons?domain=${link}&sz=64" 
            onerror="this.style.display='none'" 
            style="width:32px;height:32px;border-radius:6px;object-fit:contain;background:rgba(255,255,255,0.06);padding:4px;">`
    : `<div style="width:32px;height:32px;border-radius:6px;background:rgba(255,255,255,0.06);display:flex;align-items:center;justify-content:center;font-size:14px;">🏢</div>`;
    const razonSocial = c['Empresa (Razon Social)'] || '';
  const trabajo = c['Trabajo'] || '';
  const years = countYears(c);
  const isLatest = hasLatest(c);
  const rs = getRubroStyle(rubro);
  //const rankClass = idx === 0 ? 'rank-1' : idx === 1 ? 'rank-2' : idx === 2 ? 'rank-3' : '';
  const [top1, top2, top3] = getTopYearCounts();
  const rankClass = years === top1 ? 'rank-1' : years === top2 ? 'rank-2' : years === top3 ? 'rank-3' : '';

  // Build year dots
  //const dotsHtml = allYears.map(y => {
  const dotsHtml = [...allYears].reverse().map(y => {
    const filled = (c[y] || '').toLowerCase() === 'x';
    const isLast = y === latestYear;
    const cls = filled ? (isLast ? 'dot latest' : 'dot filled') : 'dot empty';
    return `<div class="${cls}" title="${y}">${y.slice(2)}</div>`;
  }).join('');

  // Build work links
  let actionsHtml = '';
  if (link) {
    actionsHtml += `<a class="btn-web" href="${link}" target="_blank" rel="noopener">🌐 Web</a>`;
  }
  if (trabajo) {
    const jobLinks = trabajo.split('\n').map(s => s.trim()).filter(Boolean);
    if (jobLinks.length === 1) {
      actionsHtml += `<a class="btn-jobs" href="${jobLinks[0]}" target="_blank" rel="noopener">💼 Ver empleos</a>`;
    } else if (jobLinks.length > 1) {
      const dropItems = jobLinks.map((u, i) => {
        const label = u.includes('linkedin') ? 'LinkedIn' :
                      u.includes('bumeran') ? 'Bumeran' :
                      u.includes('computrabajo') ? 'Computrabajo' :
                      u.includes('hiringroom') ? 'HiringRoom' :
                      u.includes('myworkday') ? 'Workday' :
                      `Portal ${i+1}`;
        return `<a href="${u}" target="_blank" rel="noopener">📌 ${label}</a>`;
      }).join('');
      actionsHtml += `<div class="btn-jobs btn-jobs-multi" tabindex="0">💼 Ver empleos ▾<div class="multi-dropdown">${dropItems}</div></div>`;
    }
  } else {
    actionsHtml += `<span class="no-jobs-tag">Sin portal de empleo</span>`;
  }

  //const rankBadge = idx < 3 ? `<div class="rank-badge">${['🥇','🥈','🥉'][idx]}</div>` : '';
  const medal = years === top1 ? '🥇' : years === top2 ? '🥈' : years === top3 ? '🥉' : '';
  const rankBadge = medal ? `<div class="rank-badge">${medal}</div>` : '';
  const latestBadge = isLatest ? `<span style="font-size:10px;color:var(--green);font-weight:700;background:var(--green-bg);color:#065F46;padding:2px 7px;border-radius:4px">✓ ${latestYear}</span>` : '';

  const card = document.createElement('div');
  card.className = `card ${rankClass}`;
  card.innerHTML = `
    ${rankBadge}
    <div class="card-top">
      <div>
        <div style="display:flex;align-items:center;gap:10px;">
            ${favicon}
            <div class="card-brand">${brand}</div>
        </div>
        <div class="card-rubro">
          <span class="rubro-chip" style="background:${rs.bg};color:${rs.color}">${rubro || 'Sin rubro'}</span>
          ${latestBadge}
        </div>
      </div>
      <div class="badge-years">${years} año${years !== 1 ? 's' : ''}</div>
    </div>
    <div class="years-dots">${dotsHtml}</div>
    <div class="card-actions">${actionsHtml}</div>
    ${razonSocial && razonSocial !== brand ? `<div style="font-size:10px;color:var(--muted);margin-top:10px">${razonSocial}</div>` : ''}
  `;
  return card;
}

function renderExtra() {
  const grid = document.getElementById('extraGrid');
  grid.innerHTML = '';

  const sorted = [...extraCompanies].sort((a, b) => {
    const aName = (a['Marca'] || a['Empresa (Razon Social)'] || '').toLowerCase();
    const bName = (b['Marca'] || b['Empresa (Razon Social)'] || '').toLowerCase();
    return sortExtraDir === 'asc' ? aName.localeCompare(bName) : bName.localeCompare(aName);
  });

  sorted.forEach(co => {
    const brand = co['Marca'] || co['Empresa (Razon Social)'] || '—';
    const desc  = co['Rubro'] || '';
    const link  = co['Link'] || '';
    const trabajo = co['Trabajo'] || '';

    const favicon = link
      ? `<img src="https://www.google.com/s2/favicons?domain=${link}&sz=64"
             onerror="this.style.display='none'"
             class="extra-favicon">`
      : `<div class="extra-favicon-placeholder">🏢</div>`;

    const jobLinks = trabajo.split('\n').map(s => s.trim()).filter(Boolean);
    const linksHtml = [
      link ? `<a class="ext-link" href="${link}" target="_blank" rel="noopener">🌐 Web</a>` : '',
      ...jobLinks.map((u, i) => {
        const label = u.includes('linkedin')     ? 'LinkedIn'     :
                      u.includes('bumeran')      ? 'Bumeran'      :
                      u.includes('computrabajo') ? 'Computrabajo' :
                      u.includes('hiringroom')   ? 'HiringRoom'   :
                      u.includes('myworkday')    ? 'Workday'      :
                      `Portal ${i+1}`;
        return `<a class="ext-link" href="${u}" target="_blank" rel="noopener">💼 ${label}</a>`;
      })
    ].join('');

    const div = document.createElement('div');
    div.className = 'extra-card';
    div.innerHTML = `
      <div class="extra-card-top">
        ${favicon}
        <div class="extra-card-name">${brand}</div>
      </div>
      <div class="desc">${desc}</div>
      <div class="links">${linksHtml || '<span class="no-jobs-tag">Sin portal de empleo</span>'}</div>`;
    grid.appendChild(div);
  });
}

function buildRubroFilters(rubros) {
  const group = document.querySelector('.filter-group');
  const allBtn = group.querySelector('[data-rubro="ALL"]');
  // normalize rubros
  const normalized = [...rubros].map(r => r.trim()).filter(Boolean).sort();
  normalized.forEach(r => {
    const btn = document.createElement('button');
    btn.className = 'filter-btn';
    btn.dataset.rubro = r;
    btn.textContent = r;
    group.appendChild(btn);
  });
  group.addEventListener('click', e => {
    const btn = e.target.closest('.filter-btn');
    if (!btn) return;
    group.querySelectorAll('.filter-btn').forEach(b => b.classList.remove('active'));
    btn.classList.add('active');
    activeRubro = btn.dataset.rubro;
    renderAll();
  });
}

document.getElementById('searchInput').addEventListener('input', e => {
  searchTerm = e.target.value;
  renderAll();
});

// ═══════════════════════════════════════════════
//  BOOT
// ═══════════════════════════════════════════════
loadData();