
const $ = id => document.getElementById(id);

let allRows = [], currentRows = [];
let allTvpRows = [];
let vehiclePage = 1;
const VEHICLES_PER_PAGE = 10;

const aliases = {
  route: ['Route Name', 'Route', 'RouteName'],
  vehicle: ['Vehicle No.', 'Vehicle No', 'Vehicle Number', 'VehicleNo'],
  cars: ['Cars', 'No. of Cars', 'Car'],
  consigner: ['Consigner', 'Consignor'],
  region: ['From Region', 'FromRegion', 'Start Region'],
  mode: ['Trip Mode', 'TripMode'],
  date: ['Start Date', 'Trip Start Date', 'StartDate']
};

function norm(v) {
  return String(v ?? '').trim().toLowerCase().replace(/\s+/g, ' ');
}

function findCol(headers, names) {
  for (const n of names) {
    const i = headers.findIndex(h => norm(h) === norm(n));
    if (i >= 0) return i;
  }
  return -1;
}

function routeQualifies(route) {
  return /(?:^|[-–—\s])(?:tvp\s+bangalore|tvp|bangalore)\s*$/i.test(String(route || '').trim());
}

function routeStart(route) {
  const raw = String(route || '').split(/[-–—]/)[0].trim() || '(Unknown)';
  const key = norm(raw);
  const known = { 'tvp': 'TVP', 'tvp bangalore': 'TVP', 'bidadi': 'Bidadi' };
  return known[key] || raw;
}

function num(v) {
  if (typeof v === 'number') return Number.isFinite(v) ? v : 0;
  const x = Number(String(v ?? '').replace(/,/g, '').trim());
  return Number.isFinite(x) ? x : 0;
}

function parseDate(v) {
  if (v instanceof Date && !isNaN(v)) return v;
  if (typeof v === 'number' && v > 20000) {
    const d = XLSX.SSF.parse_date_code(v);
    if (d) return new Date(d.y, d.m - 1, d.d);
  }
  const s = String(v ?? '').trim();
  if (!s) return null;
  const m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
  if (m) return new Date(+m[3], +m[2] - 1, +m[1]);
  const d = new Date(s);
  return isNaN(d) ? null : d;
}

function dateISO(d) {
  if (!d) return '';
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

function clean(v) {
  const s = String(v ?? '').trim();
  return s || '(Blank)';
}

function routeStartsWithTVP(route) {
  return /^tvp/i.test(String(route || '').trim());
}

function makeRows(matrix) {
  let headerAt = -1, headers = [];

  for (let i = 0; i < Math.min(matrix.length, 30); i++) {
    const row = (matrix[i] || []).map(x => String(x ?? '').trim());
    if (
      findCol(row, aliases.route) >= 0 &&
      findCol(row, aliases.vehicle) >= 0 &&
      findCol(row, aliases.cars) >= 0
    ) {
      headerAt = i;
      headers = row;
      break;
    }
  }

  if (headerAt < 0) {
    throw new Error('Could not find the required headers: Route Name, Vehicle No. and Cars.');
  }

  const ix = {};
  for (const k in aliases) ix[k] = findCol(headers, aliases[k]);

  const rows = [];

  for (const raw of matrix.slice(headerAt + 1)) {
    if (!raw || !String(raw[ix.route] ?? '').trim()) continue;

    const route = String(raw[ix.route]).trim();
    const date = parseDate(ix.date >= 0 ? raw[ix.date] : null);
    const source = {};

    headers.forEach((header, i) => {
      const key = String(header || `Column ${i + 1}`).trim();
      if (key) {
        source[key] = raw[i] instanceof Date
          ? raw[i].toISOString()
          : (raw[i] ?? '');
      }
    });

    rows.push({
      route,
      vehicle: clean(raw[ix.vehicle]),
      cars: num(raw[ix.cars]),
      consigner: clean(ix.consigner >= 0 ? raw[ix.consigner] : ''),
      region: clean(ix.region >= 0 ? raw[ix.region] : ''),
      mode: clean(ix.mode >= 0 ? raw[ix.mode] : ''),
      date,
      location: routeStart(route),
      source
    });
  }

  const preferred = {
    'tvp': 'TVP',
    'tvp bangalore': 'TVP',
    'bidadi': 'Bidadi'
  };

  const displayByKey = new Map();
  for (const row of rows) {
    const key = norm(row.location);
    if (!displayByKey.has(key)) {
      displayByKey.set(key, preferred[key] || row.location);
    }
  }
  for (const row of rows) {
    row.location = displayByKey.get(norm(row.location));
  }

  return {
    qualifyingRows: rows.filter(r => routeQualifies(r.route)),
    tvpRows: rows.filter(r => routeStartsWithTVP(r.route))
  };
}

async function readFile(file) {
  const buf = await file.arrayBuffer();
  let wb;

  try {
    wb = XLSX.read(buf, { type: 'array', cellDates: true });
  } catch (e) {
    throw new Error('Unable to read this report. Please upload an .xls, .xlsx or HTML-exported Excel file.');
  }

  let best = null;

  for (const name of wb.SheetNames) {
    const matrix = XLSX.utils.sheet_to_json(
      wb.Sheets[name],
      { header: 1, raw: true, defval: '' }
    );

    try {
      const result = makeRows(matrix);
      if (!best || result.qualifyingRows.length > best.qualifyingRows.length) {
        best = result;
      }
    } catch (e) {}
  }

  if (!best || !best.qualifyingRows.length) {
    throw new Error('No qualifying records found. Check that the report contains Route Name, Vehicle No. and Cars columns, and qualifying routes ending in TVP, TVP Bangalore or Bangalore.');
  }

  return best;
}

function uniqCount(rows, key) {
  return new Set(
    rows.map(r => r[key]).filter(x => x && x !== '(Blank)')
  ).size;
}

function sum(rows, key) {
  return rows.reduce((a, r) => a + (Number(r[key]) || 0), 0);
}

function group(rows, key) {
  const m = new Map();

  for (const r of rows) {
    const k = r[key] || '(Blank)';
    if (!m.has(k)) m.set(k, []);
    m.get(k).push(r);
  }

  return [...m].map(([name, rs]) => ({
    name,
    trips: rs.length,
    cars: sum(rs, 'cars'),
    vehicles: uniqCount(rs, 'vehicle'),
    records: rs
  })).sort((a, b) => b.trips - a.trips || b.cars - a.cars);
}

function esc(s) {
  return String(s ?? '').replace(/[&<>"']/g, c => ({
    '&': '&amp;',
    '<': '&lt;',
    '>': '&gt;',
    '"': '&quot;',
    "'": '&#39;'
  }[c]));
}

function table(rows, cols) {
  if (!rows.length) {
    return '<p class="muted">No records for the selected filters.</p>';
  }

  return `<div class="tablewrap"><table>
    <thead><tr>${cols.map(c => `<th>${c.label}</th>`).join('')}</tr></thead>
    <tbody>
      ${rows.map(r => `<tr>${cols.map(c => `<td>${esc(c.value(r))}</td>`).join('')}</tr>`).join('')}
    </tbody>
  </table></div>`;
}

const metricCols = [
  { label: 'Trips', value: r => r.trips.toLocaleString() },
  { label: 'Cars lifted', value: r => r.cars.toLocaleString() },
  { label: 'Distinct vehicles', value: r => r.vehicles.toLocaleString() }
];

function bars(target, items, clickable = false, type = '') {
  const max = Math.max(1, ...items.map(x => x.trips));

  $(target).innerHTML = items.length
    ? items.map((x, i) => `
      <div class="barrow ${clickable ? 'drill-bar' : ''}"
           ${clickable ? `data-drill-type="${type}" data-drill-index="${i}" role="button" tabindex="0"` : ''}>
        <div class="barlabel">
          <span>${esc(x.name)}</span>
          <b>${x.trips} trips · ${x.cars.toLocaleString()} cars</b>
        </div>
        <div class="barbg">
          <div class="barfill" style="width:${Math.max(2, x.trips / max * 100)}%"></div>
        </div>
      </div>
    `).join('')
    : '<p class="muted">No data</p>';
}

function ensureDetailModal() {
  if ($('detailModal')) return;

  document.body.insertAdjacentHTML('beforeend', `
    <div id="detailModal" class="detail-modal" hidden>
      <div class="detail-modal-backdrop" data-close-modal></div>
      <div class="detail-modal-box" role="dialog" aria-modal="true">
        <div class="detail-modal-heading">
          <div>
            <h3 id="detailTitle">Details</h3>
            <p id="detailSubtitle"></p>
          </div>
          <button type="button" class="detail-close" data-close-modal aria-label="Close">×</button>
        </div>
        <div id="detailContent" class="detail-content"></div>
      </div>
    </div>
  `);

  $('detailModal').addEventListener('click', e => {
    if (e.target.matches('[data-close-modal]')) closeDetailModal();
  });

  document.addEventListener('keydown', e => {
    if (e.key === 'Escape') closeDetailModal();
  });
}

function openDetailModal(title, subtitle, rows, type = 'vehicle') {
  ensureDetailModal();

  $('detailTitle').textContent = title;
  $('detailSubtitle').textContent = subtitle;

  const sorted = [...rows].sort((a, b) =>
    String(a.vehicle).localeCompare(String(b.vehicle))
  );

  const columns = [
    { label: 'Vehicle No.', value: r => r.vehicle },
    { label: 'Trip mode', value: r => r.mode },
    { label: 'Route Name', value: r => r.route },
    { label: 'Cars', value: r => r.cars.toLocaleString() },
    { label: 'Start date', value: r => r.date ? dateISO(r.date) : '—' }
  ];

  if (type === 'mode') {
    const consigners = [...new Set(sorted.map(r => r.consigner || '(Blank)'))].sort();
    $('detailContent').innerHTML = `
      <div class="mode-detail-tools">
        <label class="mode-detail-filter">Filter consigner
          <select id="modeDetailFilter" aria-label="Filter consigner">
            <option value="">All consigners</option>
            ${consigners.map(name => `<option value="${esc(name)}">${esc(name)}</option>`).join('')}
          </select>
        </label>
        <label class="mode-detail-search">Search vehicle or route
          <input id="modeDetailSearch" type="search" placeholder="Enter vehicle number or route..." aria-label="Search vehicle or route">
        </label>
        <button type="button" class="btn" id="modeDetailSearchBtn">Search</button>
        <button type="button" class="btn secondary" id="modeDetailClearBtn">Clear</button>
      </div>
      <div id="modeDetailResults"></div>
      <p id="modeDetailCount" class="muted" style="margin-top:8px;"></p>
    `;

    const renderModeRows = () => {
      const selectedConsigner = $('modeDetailFilter').value;
      const query = norm($('modeDetailSearch').value);
      const filtered = sorted.filter(r => {
        const consignerMatch = !selectedConsigner || (r.consigner || '(Blank)') === selectedConsigner;
        const searchMatch = !query || norm(`${r.vehicle} ${r.route} ${r.consigner}`).includes(query);
        return consignerMatch && searchMatch;
      });
      $('modeDetailResults').innerHTML = table(filtered, columns);
      $('modeDetailCount').textContent = `Showing ${filtered.length.toLocaleString()} of ${sorted.length.toLocaleString()} records.`;
    };

    $('modeDetailSearchBtn').addEventListener('click', renderModeRows);
    $('modeDetailFilter').addEventListener('change', renderModeRows);
    $('modeDetailSearch').addEventListener('keydown', e => {
      if (e.key === 'Enter') renderModeRows();
    });
    $('modeDetailClearBtn').addEventListener('click', () => {
      $('modeDetailFilter').value = '';
      $('modeDetailSearch').value = '';
      renderModeRows();
    });
    renderModeRows();
  } else {
    // Stable colour per vehicle: every row for one vehicle gets the same colour.
    const vehicles = [...new Set(sorted.map(r => String(r.vehicle || '(Blank)')))];
    const hueByVehicle = new Map(vehicles.map((vehicle, index) => [
      vehicle,
      Math.round(index * 360 / Math.max(vehicles.length, 1))
    ]));

    if (!sorted.length) {
      $('detailContent').innerHTML = '<p class="muted">No records for the selected filters.</p>';
    } else {
      $('detailContent').innerHTML = `<div class="tablewrap"><table>
        <thead><tr>${columns.map(c => `<th>${c.label}</th>`).join('')}</tr></thead>
        <tbody>${sorted.map(r => {
          const vehicle = String(r.vehicle || '(Blank)');
          const hue = hueByVehicle.get(vehicle) ?? 210;
          return `<tr style="background-color:hsl(${hue} 78% 94%)">${columns.map(c => `<td>${esc(c.value(r))}</td>`).join('')}</tr>`;
        }).join('')}</tbody>
      </table></div>`;
    }
  }

  $('detailModal').hidden = false;
  document.body.classList.add('modal-open');
}

function closeDetailModal() {
  const modal = $('detailModal');
  if (modal) modal.hidden = true;
  document.body.classList.remove('modal-open');
}

function openConsignerVehicleDetails(consignerGroup) {
  ensureDetailModal();

  const records = [...consignerGroup.records].sort((a, b) =>
    String(a.vehicle).localeCompare(String(b.vehicle)) ||
    String(a.route).localeCompare(String(b.route))
  );
  const vehicleGroups = group(records, 'vehicle');
  const routes = [...new Set(records.map(r => r.route).filter(Boolean))]
    .sort((a, b) => a.localeCompare(b));

  $('detailTitle').textContent = consignerGroup.name;
  $('detailSubtitle').textContent =
    `${consignerGroup.vehicles.toLocaleString()} distinct vehicles used by this consigner`;

  $('detailContent').innerHTML = `
    <div class="consigner-vehicle-filters">
      <label for="consignerVehicleSearch">Search vehicles</label>
      <input id="consignerVehicleSearch" type="search"
        placeholder="Search by vehicle number or route..." autocomplete="off">
      <label for="consignerRouteFilter">Filter by route</label>
      <select id="consignerRouteFilter">
        <option value="">All routes</option>
        ${routes.map(route => `<option value="${esc(route)}">${esc(route)}</option>`).join('')}
      </select>
      <button type="button" class="btn secondary" id="clearConsignerVehicleFilters">Clear</button>
    </div>
    <div id="consignerVehicleResults"></div>
    <p id="consignerVehicleResultCount" class="muted"></p>
  `;

  const renderVehicleResults = () => {
    const query = norm($('consignerVehicleSearch').value);
    const selectedRoute = $('consignerRouteFilter').value;

    const filtered = vehicleGroups.filter(vehicle => {
      const vehicleRoutes = [...new Set(vehicle.records.map(r => r.route).filter(Boolean))];
      const matchesSearch = !query ||
        norm(`${vehicle.name} ${vehicleRoutes.join(' ')}`).includes(query);
      const matchesRoute = !selectedRoute || vehicleRoutes.includes(selectedRoute);
      return matchesSearch && matchesRoute;
    });

    $('consignerVehicleResults').innerHTML = table(filtered, [
      { label: 'Vehicle No.', value: x => x.name },
      { label: 'Trip records', value: x => x.trips.toLocaleString() },
      { label: 'Cars lifted', value: x => x.cars.toLocaleString() },
      { label: 'Routes used', value: x =>
        [...new Set(x.records.map(r => r.route).filter(Boolean))].join(' · ') || '—' }
    ]);

    $('consignerVehicleResultCount').textContent =
      `Showing ${filtered.length.toLocaleString()} of ${vehicleGroups.length.toLocaleString()} vehicles`;
  };

  $('consignerVehicleSearch').addEventListener('input', renderVehicleResults);
  $('consignerRouteFilter').addEventListener('change', renderVehicleResults);
  $('clearConsignerVehicleFilters').addEventListener('click', () => {
    $('consignerVehicleSearch').value = '';
    $('consignerRouteFilter').value = '';
    renderVehicleResults();
  });

  renderVehicleResults();
  $('detailModal').hidden = false;
  document.body.classList.add('modal-open');
}

function renderVehicleChart(consignerGroups) {
  const host = $('vehicleChart');
  if (!host) return;

  // Keep the existing Vehicles session and KPI cards, but change this plot to:
  // X-axis = consigner name; Y-axis = distinct vehicles used by that consigner.
  const chartCard = host.closest('.card');
  const heading = chartCard?.querySelector('h3');
  const description = chartCard?.querySelector('p');
  if (heading) heading.textContent = 'Vehicles used by each consigner';
  if (description) description.textContent =
    'Compare the number of distinct vehicles used by each consigner. Click a consigner to view the vehicles used and filter them by route.';

  if (!consignerGroups.length) {
    host.innerHTML = '<p class="muted">No consigner data for the selected filters.</p>';
    return;
  }

  const items = [...consignerGroups].sort((a, b) =>
    b.vehicles - a.vehicles || a.name.localeCompare(b.name)
  );
  const maxVehicles = Math.max(1, ...items.map(x => x.vehicles));
  const tickStep = Math.max(1, Math.ceil(maxVehicles / 5));
  const axisMax = Math.ceil(maxVehicles / tickStep) * tickStep;
  const chartHeight = 390;
  const chartWidth = Math.max(760, items.length * 112);
  const left = 58, right = 24, top = 24, bottom = 132;
  const plotWidth = chartWidth - left - right;
  const plotHeight = chartHeight - top - bottom;
  const slot = plotWidth / items.length;
  const barWidth = Math.min(54, slot * 0.58);

  const ticks = [];
  for (let value = 0; value <= axisMax; value += tickStep) ticks.push(value);
  if (ticks[ticks.length - 1] !== axisMax) ticks.push(axisMax);

  const grid = ticks.map(value => {
    const y = top + plotHeight - (value / axisMax * plotHeight);
    return `
      <line x1="${left}" y1="${y}" x2="${chartWidth - right}" y2="${y}" class="freq-grid"/>
      <text x="${left - 10}" y="${y + 4}" text-anchor="end" class="freq-axis-text">${value}</text>
    `;
  }).join('');

  const barsSvg = items.map((item, index) => {
    const value = item.vehicles;
    const height = value / axisMax * plotHeight;
    const x = left + slot * index + (slot - barWidth) / 2;
    const y = top + plotHeight - height;
    const labelX = x + barWidth / 2;
    const labelY = top + plotHeight + 18;

    return `
      <g class="frequency-bar consigner-chart-bar" data-consigner-index="${index}"
         tabindex="0" role="button"
         aria-label="${esc(item.name)} used ${value} distinct vehicles">
        <rect x="${x}" y="${y}" width="${barWidth}" height="${Math.max(2, height)}"
          rx="6" class="freq-bar-rect"/>
        <text x="${labelX}" y="${Math.max(top + 12, y - 8)}"
          text-anchor="middle" class="freq-value">${value}</text>
        <text transform="translate(${labelX} ${labelY}) rotate(45)"
          text-anchor="start" class="freq-axis-text">${esc(item.name)}</text>
      </g>
    `;
  }).join('');

  host.innerHTML = `
    <div class="frequency-chart-scroll">
      <svg class="frequency-chart consigner-vehicle-chart"
           style="width:${chartWidth}px;max-width:none;min-width:${chartWidth}px"
           viewBox="0 0 ${chartWidth} ${chartHeight}"
           role="img" aria-label="Number of distinct vehicles used by each consigner">
        ${grid}
        <line x1="${left}" y1="${top + plotHeight}" x2="${chartWidth - right}"
          y2="${top + plotHeight}" class="freq-axis-line"/>
        ${barsSvg}
        <text x="${left + plotWidth / 2}" y="${chartHeight - 8}"
          text-anchor="middle" class="freq-axis-title">Consigner name</text>
        <text transform="translate(15 ${top + plotHeight / 2}) rotate(-90)"
          text-anchor="middle" class="freq-axis-title">Number of distinct vehicles</text>
      </svg>
    </div>
    <p class="chart-hint">Click any consigner name or bar to see the vehicles used, trip counts, cars lifted and routes.</p>
  `;

  host.querySelectorAll('.consigner-chart-bar').forEach(element => {
    const open = () => {
      const selected = items[Number(element.dataset.consignerIndex)];
      if (selected) openConsignerVehicleDetails(selected);
    };

    element.addEventListener('click', open);
    element.addEventListener('keydown', event => {
      if (event.key === 'Enter' || event.key === ' ') {
        event.preventDefault();
        open();
      }
    });
  });
}

function renderVehicleTable(vehicleGroups) {
  const totalPages = Math.max(1, Math.ceil(vehicleGroups.length / VEHICLES_PER_PAGE));
  vehiclePage = Math.min(Math.max(1, vehiclePage), totalPages);

  const start = (vehiclePage - 1) * VEHICLES_PER_PAGE;
  const pageRows = vehicleGroups.slice(start, start + VEHICLES_PER_PAGE);

  $('vehicleTable').innerHTML = table(pageRows, [
    { label: 'Vehicle No.', value: x => x.name },
    { label: 'Trip records', value: x => x.trips.toLocaleString() },
    { label: 'Cars lifted', value: x => x.cars.toLocaleString() }
  ]);

  $('vehiclePagination').innerHTML = `
    <span>Showing ${vehicleGroups.length ? start + 1 : 0}–${Math.min(start + VEHICLES_PER_PAGE, vehicleGroups.length)} of ${vehicleGroups.length} vehicles</span>
    <div class="pagination-actions">
      <button class="btn secondary" id="vehiclePrev" ${vehiclePage === 1 ? 'disabled' : ''}>Previous</button>
      <span>Page ${vehiclePage} of ${totalPages}</span>
      <button class="btn secondary" id="vehicleNext" ${vehiclePage === totalPages ? 'disabled' : ''}>Next</button>
    </div>
  `;

  $('vehiclePrev')?.addEventListener('click', () => {
    vehiclePage--;
    render();
  });

  $('vehicleNext')?.addEventListener('click', () => {
    vehiclePage++;
    render();
  });
}

function fillSelect(id, values, first) {
  const el = $(id);
  const old = el.value;

  el.innerHTML = `<option value="">${first}</option>` +
    [...new Set(values)].sort().map(v => `<option>${esc(v)}</option>`).join('');

  if ([...el.options].some(o => o.value === old)) el.value = old;
}

function applyFilters() {
  const cons = $('fConsigner').value;
  const reg = $('fRegion').value;
  const loc = $('fLocation').value;
  const veh = norm($('fVehicle').value);
  const from = $('fFrom').value;
  const to = $('fTo').value;

  currentRows = allRows.filter(r =>
    (!cons || r.consigner === cons) &&
    (!reg || r.region === reg) &&
    (!loc || r.location === loc) &&
    (!veh || norm(r.vehicle).includes(veh)) &&
    (!from || !r.date || dateISO(r.date) >= from) &&
    (!to || !r.date || dateISO(r.date) <= to)
  );

  vehiclePage = 1;
  render();
}

function render() {
  const r = currentRows;
  const regions = group(r, 'region');
  const locations = group(r, 'location');
  const consigners = group(r, 'consigner');
  const vehicles = group(r, 'vehicle');
  const routes = group(r, 'route');
  const modes = group(r, 'mode');

  // TVP Details: every record whose Route Name starts with TVP (case-insensitive).
  // This group is independent of dashboard filters and includes all trip modes/regions.
  const tvpCars = sum(allTvpRows, 'cars');
  const tvpVehicles = uniqCount(allTvpRows, 'vehicle');
  const tvpTrips = allTvpRows.length;
  $('tvpCars').textContent = tvpCars.toLocaleString();
  $('tvpVehicles').textContent = tvpVehicles.toLocaleString();
  $('tvpTrips').textContent = tvpTrips.toLocaleString();
  $('tvpAvg').textContent = tvpTrips ? (tvpCars / tvpTrips).toFixed(2) : '0';

  // Overall Count: original qualifying-route calculation, unchanged.
  $('kCars').textContent = sum(r, 'cars').toLocaleString();
  $('kVehicles').textContent = uniqCount(r, 'vehicle').toLocaleString();
  $('kTrips').textContent = r.length.toLocaleString();
  $('kAvg').textContent = r.length
    ? (sum(r, 'cars') / r.length).toFixed(2)
    : '0';

  bars('regionBars', regions);
  bars('locationBars', locations);

  // Both and Empty trip mode rows are clickable.
  bars('modeBars', modes, true, 'mode');

  $('regionTable').innerHTML = table(regions, [
    { label: 'Starting region (From Region)', value: x => x.name },
    ...metricCols
  ]);

  $('locationTable').innerHTML = table(locations, [
    { label: 'Starting location (first route segment)', value: x => x.name },
    ...metricCols
  ]);

  $('consignerTable').innerHTML = table(consigners, [
    { label: 'Consigner', value: x => x.name },
    ...metricCols
  ]);

  renderVehicleTable(vehicles);
  renderVehicleChart(consigners);

  $('routeTable').innerHTML = table(routes, [
    { label: 'Route Name', value: x => x.name },
    ...metricCols
  ]);

  $('dataTable').innerHTML = table(
    r.map(x => ({ date: x.date ? dateISO(x.date) : '', ...x })),
    [
      { label: 'Start date', value: x => x.date || '—' },
      { label: 'Vehicle No.', value: x => x.vehicle },
      { label: 'Consigner', value: x => x.consigner },
      { label: 'Route Name', value: x => x.route },
      { label: 'Starting location', value: x => x.location },
      { label: 'From Region', value: x => x.region },
      { label: 'Cars', value: x => x.cars.toLocaleString() },
      { label: 'Trip mode', value: x => x.mode }
    ]
  );

  $('status').textContent =
    `Showing ${r.length.toLocaleString()} of ${allRows.length.toLocaleString()} qualifying records. Route Name ending rule applied before all filters and calculations.`;
}

// Clickable Trip Mode breakdown.
$('modeBars').addEventListener('click', e => {
  const row = e.target.closest('[data-drill-type="mode"]');
  if (!row) return;

  const index = Number(row.dataset.drillIndex);
  const selected = group(currentRows, 'mode')[index];
  if (!selected) return;

  openDetailModal(
    `${selected.name} trips – ${selected.trips} records`,
    `Vehicle and trip details for Trip Mode: ${selected.name}.`,
    selected.records,
    'mode'
  );
});

$('modeBars').addEventListener('keydown', e => {
  if (e.key !== 'Enter' && e.key !== ' ') return;
  const row = e.target.closest('[data-drill-type="mode"]');
  if (!row) return;
  e.preventDefault();
  row.click();
});

$('fileInput').addEventListener('change', async e => {
  const file = e.target.files[0];
  if (!file) return;

  try {
    $('empty').innerHTML = '<h2>Reading report…</h2><p>Please wait.</p>';

    const parsedData = await readFile(file);
    allRows = parsedData.qualifyingRows;
    allTvpRows = parsedData.tvpRows;

    $('filename').textContent =
      `${file.name} · ${allRows.length.toLocaleString()} qualifying rows`;

    fillSelect('fConsigner', allRows.map(r => r.consigner), 'All consigners');
    fillSelect('fRegion', allRows.map(r => r.region), 'All regions');
    fillSelect('fLocation', allRows.map(r => r.location), 'All locations');

    $('empty').hidden = true;
    $('dashboard').hidden = false;

    applyFilters();
  } catch (err) {
    $('empty').innerHTML = `
      <h2>Could not process report</h2>
      <p class="error">${esc(err.message)}</p>
      <label for="fileInput" class="btn">Choose another file</label>
    `;
    $('empty').hidden = false;
  }
});

['fConsigner', 'fRegion', 'fLocation', 'fVehicle', 'fFrom', 'fTo']
  .forEach(id => $(id).addEventListener('input', applyFilters));

$('clear').addEventListener('click', () => {
  ['fConsigner', 'fRegion', 'fLocation', 'fVehicle', 'fFrom', 'fTo']
    .forEach(id => $(id).value = '');
  applyFilters();
});

$('reset').addEventListener('click', () => {
  allRows = [];
  allTvpRows = [];
  currentRows = [];
  $('dashboard').hidden = true;
  $('empty').hidden = false;

  $('empty').innerHTML = `
    <div class="empty-icon">↥</div>
    <h2>Upload your Trip Summary report</h2>
    <p>Choose the Excel report exported from your ERP. Processing happens in this browser; the file is not uploaded to a server.</p>
    <label for="fileInput" class="btn">Choose report</label>
  `;

  $('fileInput').value = '';
});

$('tabs').addEventListener('click', e => {
  const b = e.target.closest('button[data-tab]');
  if (!b) return;

  document.querySelectorAll('.tabs button')
    .forEach(x => x.classList.toggle('active', x === b));

  document.querySelectorAll('.panel')
    .forEach(x => x.hidden = x.id !== b.dataset.tab);
});


// =====================================================
// TVP INTELLIGENCE ASSISTANT
// Safe structured message rendering and chat interactions
// =====================================================
let chatHistory = [];
let chatBusy = false;

const chatWelcomeHTML = `
  <div class="chat-welcome">
    <div class="welcome-icon">✦</div>
    <h2>Welcome to TVP Intelligence</h2>
    <p>Your uploaded report is ready to analyse. Ask about any vehicle, consigner, route, location or trip.</p>
    <div class="chat-suggestions">
      <button type="button" class="suggestion" data-question="Show the overall incoming trip summary">Trip summary</button>
      <button type="button" class="suggestion" data-question="Show the top vehicles by number of trips">Top vehicles</button>
      <button type="button" class="suggestion" data-question="Show the trip mode breakdown">Trip modes</button>
    </div>
  </div>`;

function appendInlineText(parent, value) {
  const text = String(value ?? '');
  const pattern = /(\*\*[^*]+\*\*|`[^`]+`)/g;
  let lastIndex = 0;
  let match;
  while ((match = pattern.exec(text)) !== null) {
    if (match.index > lastIndex) parent.appendChild(document.createTextNode(text.slice(lastIndex, match.index)));
    const token = match[0];
    if (token.startsWith('**')) {
      const strong = document.createElement('strong');
      strong.textContent = token.slice(2, -2);
      parent.appendChild(strong);
    } else {
      const code = document.createElement('code');
      code.textContent = token.slice(1, -1);
      parent.appendChild(code);
    }
    lastIndex = pattern.lastIndex;
  }
  if (lastIndex < text.length) parent.appendChild(document.createTextNode(text.slice(lastIndex)));
}

function isMarkdownTableRow(line) { return /^\s*\|.*\|\s*$/.test(line); }
function isMarkdownSeparator(line) { return /^\s*\|?\s*:?-{3,}:?\s*(\|\s*:?-{3,}:?\s*)+\|?\s*$/.test(line); }
function splitMarkdownTableRow(line) { return line.trim().replace(/^\|/, '').replace(/\|$/, '').split('|').map(value => value.trim()); }

function renderMarkdownTable(lines, parent) {
  const wrap = document.createElement('div');
  wrap.className = 'answer-table-wrap';
  const table = document.createElement('table');
  const thead = document.createElement('thead');
  const tbody = document.createElement('tbody');
  const headers = splitMarkdownTableRow(lines[0]);
  const headerRow = document.createElement('tr');
  headers.forEach(value => {
    const th = document.createElement('th');
    appendInlineText(th, value);
    headerRow.appendChild(th);
  });
  thead.appendChild(headerRow);
  lines.slice(2).forEach(line => {
    if (!isMarkdownTableRow(line)) return;
    const values = splitMarkdownTableRow(line);
    const tr = document.createElement('tr');
    headers.forEach((_, index) => {
      const td = document.createElement('td');
      appendInlineText(td, values[index] || '—');
      tr.appendChild(td);
    });
    tbody.appendChild(tr);
  });
  table.append(thead, tbody);
  wrap.appendChild(table);
  parent.appendChild(wrap);
}

function renderAssistantAnswer(parent, answer) {
  const container = document.createElement('div');
  container.className = 'chat-answer';
  const lines = String(answer ?? '').replace(/\r/g, '').split('\n');
  let index = 0;
  while (index < lines.length) {
    const line = lines[index].trim();
    if (!line) { index++; continue; }
    if (isMarkdownTableRow(line) && index + 1 < lines.length && isMarkdownSeparator(lines[index + 1])) {
      const tableLines = [line, lines[index + 1]];
      index += 2;
      while (index < lines.length && isMarkdownTableRow(lines[index].trim())) tableLines.push(lines[index++].trim());
      renderMarkdownTable(tableLines, container);
      continue;
    }
    const heading = line.match(/^(#{1,3})\s+(.+)$/);
    if (heading) {
      const element = document.createElement(`h${heading[1].length + 1}`);
      appendInlineText(element, heading[2]);
      container.appendChild(element);
      index++;
      continue;
    }
    if (/^[-*•]\s+/.test(line)) {
      const list = document.createElement('ul');
      while (index < lines.length && /^[-*•]\s+/.test(lines[index].trim())) {
        const li = document.createElement('li');
        appendInlineText(li, lines[index++].trim().replace(/^[-*•]\s+/, ''));
        list.appendChild(li);
      }
      container.appendChild(list);
      continue;
    }
    if (/^\d+[.)]\s+/.test(line)) {
      const list = document.createElement('ol');
      while (index < lines.length && /^\d+[.)]\s+/.test(lines[index].trim())) {
        const li = document.createElement('li');
        appendInlineText(li, lines[index++].trim().replace(/^\d+[.)]\s+/, ''));
        list.appendChild(li);
      }
      container.appendChild(list);
      continue;
    }
    const paragraph = document.createElement('p');
    appendInlineText(paragraph, line);
    container.appendChild(paragraph);
    index++;
  }
  parent.appendChild(container);
}

function addChatMessage(role, text) {
  const log = $('chatMessages');
  const item = document.createElement('div');
  item.className = `chat-message ${role}`;
  const label = document.createElement('strong');
  label.textContent = role === 'user' ? 'YOU' : 'TVP INTELLIGENCE';
  const body = document.createElement('div');
  if (role === 'assistant') renderAssistantAnswer(body, text);
  else body.textContent = String(text ?? '');
  item.append(label, body);
  log.appendChild(item);
  log.scrollTop = log.scrollHeight;
  return item;
}

async function checkChatService() {
  try {
    const response = await fetch('/api/status');
    if (!response.ok) throw new Error('Status unavailable');
    const status = await response.json();
    $('chatStatus').textContent = status.ai
      ? `AI connected · ${status.model || 'AI model'}`
      : 'Report assistant ready · Built-in data analysis is active.';
  } catch {
    $('chatStatus').textContent = 'Chat service is not connected. Check that the local server is running.';
  }
}

async function sendChat() {
  if (chatBusy) return;
  const input = $('chatInput');
  const message = input.value.trim();
  if (!message) return;
  if (!allRows.length) {
    addChatMessage('assistant', 'Please upload your Trip Summary Excel report first. I will then answer using its qualifying TVP incoming-trip records.');
    return;
  }

  input.value = '';
  addChatMessage('user', message);
  chatBusy = true;
  const send = $('chatSend');
  send.disabled = true;
  $('chatStatus').textContent = 'Analysing your uploaded trip records…';

  const pending = document.createElement('div');
  pending.className = 'chat-message assistant thinking';
  const pendingLabel = document.createElement('strong');
  pendingLabel.textContent = 'TVP INTELLIGENCE';
  const pendingText = document.createElement('div');
  pendingText.textContent = 'Analysing the report and preparing your answer…';
  pending.append(pendingLabel, pendingText);
  $('chatMessages').appendChild(pending);
  $('chatMessages').scrollTop = $('chatMessages').scrollHeight;

  const messages = [...chatHistory, { role: 'user', content: message }].slice(-12);
  try {
    const response = await fetch('/api/chat', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ message, messages, rows: allRows })
    });
    let payload;
    try { payload = await response.json(); }
    catch { throw new Error(`Server returned an invalid response (HTTP ${response.status}).`); }
    if (!response.ok) {
      const detail = payload?.error?.message || payload?.error || `Request failed (HTTP ${response.status}).`;
      throw new Error(detail);
    }
    const answer = payload.answer || payload.message || 'I could not find an answer in the uploaded report.';
    pending.remove();
    addChatMessage('assistant', answer);
    if (payload.notice) {
      const note = document.createElement('div');
      note.className = 'answer-note';
      note.textContent = payload.notice;
      $('chatMessages').lastElementChild?.querySelector('.chat-answer')?.appendChild(note);
    }
    chatHistory = messages.concat({ role: 'assistant', content: answer }).slice(-12);
    $('chatStatus').textContent = payload.mode === 'ai'
      ? `AI assistant · Analysed ${allRows.length.toLocaleString()} qualifying records.`
      : `Built-in report assistant · Analysed ${allRows.length.toLocaleString()} qualifying records.`;
  } catch (err) {
    pending.remove();
    addChatMessage('assistant', `I couldn't process that question.\n\n${err.message}`);
    $('chatStatus').textContent = 'The chat server could not complete the request. Check that the server is running, then try again.';
  } finally {
    chatBusy = false;
    send.disabled = false;
    input.focus();
  }
}

$('chatSend').addEventListener('click', sendChat);
$('chatInput').addEventListener('keydown', event => {
  if (event.key === 'Enter' && !event.shiftKey) {
    event.preventDefault();
    sendChat();
  }
});
$('chatMessages').addEventListener('click', event => {
  const suggestion = event.target.closest('[data-question]');
  if (!suggestion) return;
  $('chatInput').value = suggestion.dataset.question || '';
  $('chatInput').focus();
});
$('chatClear').addEventListener('click', () => {
  chatHistory = [];
  $('chatMessages').innerHTML = chatWelcomeHTML;
  $('chatStatus').textContent = allRows.length
    ? 'Conversation cleared. Your uploaded Excel data is still available.'
    : 'Upload an Excel report to begin.';
});
checkChatService();
