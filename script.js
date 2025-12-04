// Full script.js — StatLab Pro
// Изменения: кнопка "Экспорт" в шапке теперь делает экспорт всех данных в Excel-совместимый CSV (UTF-8 BOM).
// Убрана ранее добавленная кнопка экспорта рядом с карточкой "Подростки".
// Примечание: внешние ссылки в код не включены по вашему прежнему пожеланию.

// --- Data ---
// Для каждого населённого пункта указано name и population.
// ageGroups и gender заданы в процентах — при инициализации автоматически добавляются поля count = Math.round(population * percent / 100).
const villageData = {
  kantyshevo: { name: "Кантышево", population: 17989, ageGroups: { children:{percent:10.11}, teens:{percent:11.69}, youth:{percent:12.11}, adults:{percent:42.89}, seniors:{percent:18.8}, longlivers:{percent:4.4} }, gender:{ men:{percent:45.44}, women:{percent:54.56} } },
  dolakovo:   { name: "Долаково", population: 7525,  ageGroups: { children:{percent:10.11}, teens:{percent:11.69}, youth:{percent:12.11}, adults:{percent:42.89}, seniors:{percent:18.8}, longlivers:{percent:4.4} }, gender:{ men:{percent:45.44}, women:{percent:54.56} } },
  ekazhevo:   { name: "Экажево", population: 18651, ageGroups: { children:{percent:10.11}, teens:{percent:11.69}, youth:{percent:12.11}, adults:{percent:42.89}, seniors:{percent:18.8}, longlivers:{percent:4.4} }, gender:{ men:{percent:45.44}, women:{percent:54.56} } },

  nazran: { name: "Назрань", population: 122261, ageGroups:{ children:{percent:10.11}, teens:{percent:11.69}, youth:{percent:12.11}, adults:{percent:42.89}, seniors:{percent:18.8}, longlivers:{percent:4.4} }, gender:{ men:{percent:45.44}, women:{percent:54.56} } },
  magas: { name: "Магас", population: 12169, ageGroups:{ children:{percent:10.11}, teens:{percent:11.69}, youth:{percent:12.11}, adults:{percent:42.89}, seniors:{percent:18.8}, longlivers:{percent:4.4} }, gender:{ men:{percent:45.44}, women:{percent:54.56} } },
  malgobek: { name: "Малгобек", population: 41876, ageGroups:{ children:{percent:10.11}, teens:{percent:11.69}, youth:{percent:12.11}, adults:{percent:42.89}, seniors:{percent:18.8}, longlivers:{percent:4.4} }, gender:{ men:{percent:45.44}, women:{percent:54.56} } },
  karabulak: { name: "Карабулак", population: 31279, ageGroups:{ children:{percent:10.11}, teens:{percent:11.69}, youth:{percent:12.11}, adults:{percent:42.89}, seniors:{percent:18.8}, longlivers:{percent:4.4} }, gender:{ men:{percent:45.44}, women:{percent:54.56} } },
  sunzha: { name: "Сунжа", population: 6389, ageGroups:{ children:{percent:10.11}, teens:{percent:11.69}, youth:{percent:12.11}, adults:{percent:42.89}, seniors:{percent:18.8}, longlivers:{percent:4.4} }, gender:{ men:{percent:45.44}, women:{percent:54.56} } },

  troitskaya: { name: "Троицкая", population: 10289, ageGroups:{ children:{percent:10.11}, teens:{percent:11.69}, youth:{percent:12.11}, adults:{percent:42.89}, seniors:{percent:18.8}, longlivers:{percent:4.4} }, gender:{ men:{percent:45.44}, women:{percent:54.56} } },
  plievo: { name: "Плиево", population: 10087, ageGroups:{ children:{percent:10.11}, teens:{percent:11.69}, youth:{percent:12.11}, adults:{percent:42.89}, seniors:{percent:18.8}, longlivers:{percent:4.4} }, gender:{ men:{percent:45.44}, women:{percent:54.56} } },
  ali_yurt: { name: "Али-Юрт", population: 5551, ageGroups:{ children:{percent:10.11}, teens:{percent:11.69}, youth:{percent:12.11}, adults:{percent:42.89}, seniors:{percent:18.8}, longlivers:{percent:4.4} }, gender:{ men:{percent:45.44}, women:{percent:54.56} } },
  nesterovskaya: { name: "Нестеровская", population: 5263, ageGroups:{ children:{percent:10.11}, teens:{percent:11.69}, youth:{percent:12.11}, adults:{percent:42.89}, seniors:{percent:18.8}, longlivers:{percent:4.4} }, gender:{ men:{percent:45.44}, women:{percent:54.56} } },

  barsuki: { name: "Барсуки", population: 5737, ageGroups:{ children:{percent:10.11}, teens:{percent:11.69}, youth:{percent:12.11}, adults:{percent:42.89}, seniors:{percent:18.8}, longlivers:{percent:4.4} }, gender:{ men:{percent:45.44}, women:{percent:54.56} } },
  srednie_achaluki: { name: "Средние Ачалуки", population: 3842, ageGroups:{ children:{percent:10.11}, teens:{percent:11.69}, youth:{percent:12.11}, adults:{percent:42.89}, seniors:{percent:18.8}, longlivers:{percent:4.4} }, gender:{ men:{percent:45.44}, women:{percent:54.56} } }
};

const districtData = {
  gender: { men: { count: 46647, percent: 45.44 }, women: { count: 56010, percent: 54.56 } },
  education: {
    higher: { count: 24022, percent: 23.4 },
    incompleteHigher: { count: 6159, percent: 6.0 },
    professional: { count: 16630, percent: 16.2 },
    school11: { count: 22174, percent: 21.6 },
    school9: { count: 8521, percent: 8.3 },
    school5: { count: 13448, percent: 13.1 },
    noEducation: { count: 2669, percent: 2.6 },
    illiterate: { count: 1027, percent: 1.0 }
  }
};

// --- State ---
let currentVillage = 'kantyshevo';
let charts = {};
let customLocations = JSON.parse(localStorage.getItem('customLocations') || '{}');
let currentCustomLocation = null;
let editingLocationId = null; // used when editing an existing custom location

// --- Helpers / DOM ---
const $ = id => document.getElementById(id);
const safeText = (id, txt) => { const el = $(id); if (el) el.textContent = txt; };
function on(el, evt, fn, opts){ if (!el) return; el.addEventListener(evt, fn, opts); }

function formatNumber(num){
  if (num === null || num === undefined) return '—';
  return String(num).replace(/\B(?=(\d{3})+(?!\d))/g, " ");
}
function showNotification(message, type='info'){
  const container = $('toastContainer');
  if (!container) return;
  const toast = document.createElement('div');
  toast.className = 'toast';
  if (type === 'success') toast.classList.add('success');
  if (type === 'error') toast.classList.add('error');
  toast.textContent = message;
  container.appendChild(toast);
  requestAnimationFrame(()=> toast.classList.add('show'));
  setTimeout(()=> { toast.classList.remove('show'); setTimeout(()=> toast.remove(), 300); }, 3000);
}
function clamp(v,min,max){ return Math.max(min, Math.min(max, v)); }

// --- Data normalization ---
function normalizeLocationData(loc){
  if (!loc || !loc.population) return;
  const pop = loc.population;
  if (loc.ageGroups){
    for (const k of ['children','teens','youth','adults','seniors','longlivers']){
      const g = loc.ageGroups[k] || {};
      if (g.count == null && typeof g.percent === 'number'){
        g.count = Math.round(pop * (g.percent / 100));
        loc.ageGroups[k] = g;
      } else if (g.count == null && g.percent == null){
        const defaults = { children:10.11, teens:11.69, youth:12.11, adults:42.89, seniors:18.8, longlivers:4.4 };
        g.percent = defaults[k];
        g.count = Math.round(pop * (g.percent / 100));
        loc.ageGroups[k] = g;
      }
    }
  } else {
    const defaults = { children:10.11, teens:11.69, youth:12.11, adults:42.89, seniors:18.8, longlivers:4.4 };
    loc.ageGroups = {};
    for (const k in defaults){
      loc.ageGroups[k] = { percent: defaults[k], count: Math.round(pop * (defaults[k] / 100)) };
    }
  }

  if (loc.gender){
    for (const k of ['men','women']){
      const g = loc.gender[k] || {};
      if (g.count == null && typeof g.percent === 'number'){
        g.count = Math.round(pop * (g.percent / 100));
        loc.gender[k] = g;
      } else if (g.count == null && g.percent == null){
        const defaults = { men:45.44, women:54.56 };
        g.percent = defaults[k];
        g.count = Math.round(pop * (g.percent / 100));
        loc.gender[k] = g;
      }
    }
  } else {
    loc.gender = { men: { percent:45.44, count: Math.round(pop*0.4544) }, women: { percent:54.56, count: Math.round(pop*0.5456) } };
  }
}

// Normalize built-in data
for (const k in villageData){
  normalizeLocationData(villageData[k]);
}

// --- Theme ---
function applyTheme(mode){
  mode = (mode === 'dark') ? 'dark' : 'light';
  document.documentElement.setAttribute('data-theme', mode);
  localStorage.setItem('theme', mode);
  document.querySelectorAll('.theme-toggle, #themeToggle').forEach(b => {
    if (b) { b.textContent = mode === 'dark' ? '☀' : '🌙'; b.setAttribute('aria-pressed', String(mode==='dark')); }
  });
}
function initTheme(){
  const saved = localStorage.getItem('theme');
  const prefersDark = window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)').matches;
  applyTheme(saved || (prefersDark ? 'dark' : 'light'));
}
function bindThemeButtons(){
  const nodes = Array.from(document.querySelectorAll('.theme-toggle, #themeToggle'));
  nodes.forEach(btn => {
    if (btn.__bound) return;
    btn.addEventListener('click', () => {
      const cur = document.documentElement.getAttribute('data-theme') === 'dark' ? 'dark' : 'light';
      applyTheme(cur === 'dark' ? 'light' : 'dark');
    });
    btn.__bound = true;
  });
}

// --- Modal helpers ---
function openModal(){ const m=$('infoModal'); if(!m) return; m.classList.remove('hidden'); m.setAttribute('aria-hidden','false'); }
function closeModal(){ const m=$('infoModal'); if(!m) return; m.classList.add('hidden'); m.setAttribute('aria-hidden','true'); }

// --- Landing / visibility ---
function setVisibilityForApp(visible){
  const header = $('siteHeader'), main = $('mainGrid'), footer = $('siteFooter');
  if (!header || !main || !footer) return;
  if (visible){
    header.removeAttribute('aria-hidden'); main.removeAttribute('aria-hidden'); footer.removeAttribute('aria-hidden');
  } else {
    header.setAttribute('aria-hidden','true'); main.setAttribute('aria-hidden','true'); footer.setAttribute('aria-hidden','true');
  }
}
function hideLanding(startTour=false){
  const landing = $('landing');
  if (landing) landing.classList.add('hidden');
  setVisibilityForApp(true);
  if (startTour && typeof window.startTour === 'function') setTimeout(()=> window.startTour(), 500);
}

// --- Export (header) ---
// Экспорт всех данных в Excel-совместимый CSV (UTF-8 BOM) — заменяет предыдущий JSON-экспорт.
function exportData(){
  try {
    const rows = [];
    const header = [
      'id','type','Название','Население',
      'children_pct','children_cnt',
      'teens_pct','teens_cnt',
      'youth_pct','youth_cnt',
      'adults_pct','adults_cnt',
      'seniors_pct','seniors_cnt',
      'longlivers_pct','longlivers_cnt',
      'men_pct','men_cnt','women_pct','women_cnt'
    ];
    rows.push(header);

    // built-in villages
    for (const key of Object.keys(villageData)){
      const v = villageData[key];
      normalizeLocationData(v);
      const row = [
        key,
        v.type || '',
        v.name,
        v.population,
        v.ageGroups?.children?.percent ?? '',
        v.ageGroups?.children?.count ?? '',
        v.ageGroups?.teens?.percent ?? '',
        v.ageGroups?.teens?.count ?? '',
        v.ageGroups?.youth?.percent ?? '',
        v.ageGroups?.youth?.count ?? '',
        v.ageGroups?.adults?.percent ?? '',
        v.ageGroups?.adults?.count ?? '',
        v.ageGroups?.seniors?.percent ?? '',
        v.ageGroups?.seniors?.count ?? '',
        v.ageGroups?.longlivers?.percent ?? '',
        v.ageGroups?.longlivers?.count ?? '',
        v.gender?.men?.percent ?? '',
        v.gender?.men?.count ?? '',
        v.gender?.women?.percent ?? '',
        v.gender?.women?.count ?? ''
      ];
      rows.push(row);
    }

    // custom locations
    for (const id in customLocations){
      const v = customLocations[id];
      normalizeLocationData(v);
      const row = [
        id,
        v.type || '',
        v.name,
        v.population,
        v.ageGroups?.children?.percent ?? '',
        v.ageGroups?.children?.count ?? '',
        v.ageGroups?.teens?.percent ?? '',
        v.ageGroups?.teens?.count ?? '',
        v.ageGroups?.youth?.percent ?? '',
        v.ageGroups?.youth?.count ?? '',
        v.ageGroups?.adults?.percent ?? '',
        v.ageGroups?.adults?.count ?? '',
        v.ageGroups?.seniors?.percent ?? '',
        v.ageGroups?.seniors?.count ?? '',
        v.ageGroups?.longlivers?.percent ?? '',
        v.ageGroups?.longlivers?.count ?? '',
        v.gender?.men?.percent ?? '',
        v.gender?.men?.count ?? '',
        v.gender?.women?.percent ?? '',
        v.gender?.women?.count ?? ''
      ];
      rows.push(row);
    }

    // Build CSV, escape values where needed
    const csv = rows.map(r => r.map(cell => {
      if (cell === null || cell === undefined) return '';
      const s = String(cell);
      if (/[",\n\r]/.test(s)) return `"${s.replace(/"/g,'""')}"`;
      return s;
    }).join(',')).join('\r\n');

    // Add BOM so Excel recognizes UTF-8 with Cyrillic correctly
    const BOM = '\uFEFF';
    const blob = new Blob([BOM + csv], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `statlab-export-${new Date().toISOString().slice(0,10)}.csv`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
    showNotification('Экспорт сохранён (CSV, откроется в Excel)', 'success');
  } catch (err) {
    console.error(err);
    showNotification('Ошибка при экспорте', 'error');
  }
}

// --- Charts ---
function createCharts(){
  try { createAgeChart(); createGenderChart(); createEducationChart(); createComparisonChart(); } catch(e){ console.error(e); }
}
function createAgeChart(){
  const canvas = $('ageChart'); if (!canvas) return;
  const ctx = canvas.getContext('2d');
  const data = (currentCustomLocation ? customLocations[currentCustomLocation] : villageData[currentVillage]);
  if (!data) return;
  normalizeLocationData(data);
  if (charts.age) charts.age.destroy();
  charts.age = new Chart(ctx, {
    type: 'bar',
    data: {
      labels: ['Дети','Подростки','Молодёжь','Взрослые','Пожилые','Долгожители'],
      datasets: [{ label: 'Кол-во', data: [data.ageGroups.children.count, data.ageGroups.teens.count, data.ageGroups.youth.count, data.ageGroups.adults.count, data.ageGroups.seniors.count, data.ageGroups.longlivers.count], backgroundColor: '#0a84ff', borderRadius:6 }]
    },
    options: { responsive:true, maintainAspectRatio:false, plugins:{legend:{display:false}}}
  });
}
function createGenderChart(){
  const canvas = $('genderChart'); if (!canvas) return;
  const ctx = canvas.getContext('2d');
  const source = (currentCustomLocation ? customLocations[currentCustomLocation] : null);
  if (charts.gender) charts.gender.destroy();
  const data = source ? [source.gender.men.percent, source.gender.women.percent] : [districtData.gender.men.percent, districtData.gender.women.percent];
  charts.gender = new Chart(ctx, {
    type: 'doughnut',
    data: { labels:['Мужчины','Женщины'], datasets:[{ data:data, backgroundColor:['#0a84ff','#ff3860'] }]},
    options:{responsive:true,maintainAspectRatio:false}
  });
}
function createEducationChart(){
  const canvas = $('educationChart'); if (!canvas) return;
  const ctx = canvas.getContext('2d');
  if (charts.education) charts.education.destroy();
  const edu = districtData.education;
  charts.education = new Chart(ctx, {
    type:'pie',
    data:{ labels:['Высшее','Неполное','Проф.','11 кл.','9 кл.','5 кл.','Без образования','Неграмотные'],
      datasets:[{ data:[edu.higher.percent, edu.incompleteHigher.percent, edu.professional.percent, edu.school11.percent, edu.school9.percent, edu.school5.percent, edu.noEducation.percent, edu.illiterate.percent] }]
    },
    options:{responsive:true,maintainAspectRatio:false}
  });
}
function createComparisonChart(){
  const canvas = $('comparisonChart'); if (!canvas) return;
  const ctx = canvas.getContext('2d');
  if (charts.comparison) charts.comparison.destroy();
  const villages = Object.values(villageData);
  charts.comparison = new Chart(ctx, {
    type:'bar',
    data:{
      labels: villages.map(v=>v.name),
      datasets:[
        { label:'Дети %', data: villages.map(v=> (v.ageGroups && v.ageGroups.children && typeof v.ageGroups.children.percent === 'number') ? v.ageGroups.children.percent : 0), backgroundColor:'#0a84ff' },
        { label:'Взрослые %', data: villages.map(v=> (v.ageGroups && v.ageGroups.adults && typeof v.ageGroups.adults.percent === 'number') ? v.ageGroups.adults.percent : 0), backgroundColor:'#ffb86b' },
        { label:'Пожилые %', data: villages.map(v=> (v.ageGroups && v.ageGroups.seniors && typeof v.ageGroups.seniors.percent === 'number') ? v.ageGroups.seniors.percent : 0), backgroundColor:'#ff6b6b' }
      ]
    },
    options:{responsive:true,maintainAspectRatio:false, scales:{y:{beginAtZero:true}}}
  });
}
function updateCharts(){ createAgeChart(); createComparisonChart(); }

// --- Village / UI rendering ---
function renderVillageList(){
  const container = $('villageList'); if (!container) return;
  container.innerHTML = '';
  Object.keys(villageData).forEach(key => {
    const v = villageData[key];
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'village-item';
    btn.dataset.id = key;
    btn.dataset.name = v.name;
    btn.innerHTML = `<div class="meta"><div class="name">${v.name}</div><div class="sub">${formatNumber(v.population)} чел.</div></div>`;
    if (key === currentVillage && !currentCustomLocation) btn.classList.add('active');
    container.appendChild(btn);
  });
}
function selectVillage(id){
  currentCustomLocation = null;
  currentVillage = id;
  document.querySelectorAll('.village-item').forEach(n => n.classList.toggle('active', n.dataset.id === id && !currentCustomLocation));
  loadVillageData(id);
  updateCharts();
  showNotification(`Загружены данные для ${villageData[id].name}`, 'success');
}
function loadVillageData(id){
  const data = villageData[id];
  if (!data) return;
  normalizeLocationData(data);
  safeText('totalPopulation', formatNumber(data.population));
  safeText('childrenCount', formatNumber(data.ageGroups.children.count));
  safeText('teensCount', formatNumber(data.ageGroups.teens.count));
  safeText('adultsCount', formatNumber(data.ageGroups.adults.count));
  safeText('seniorsCount', formatNumber(data.ageGroups.seniors.count));
  safeText('quickChildren', formatNumber(data.ageGroups.children.count));
  safeText('quickAdults', formatNumber(data.ageGroups.adults.count));
  safeText('quickSeniors', formatNumber(data.ageGroups.seniors.count));
  renderGenderPreview(data.gender);
}

// --- Gender preview ---
function renderGenderPreview(gender){
  const p = $('genderPreview'); if (!p) return;
  p.innerHTML = `
    <div style="display:flex;gap:12px;align-items:center;justify-content:space-between;padding:8px 0">
      <div><div style="font-weight:700">${formatNumber(gender.men.count)}</div><div class="muted">Мужчины — ${gender.men.percent}%</div></div>
      <div><div style="font-weight:700">${formatNumber(gender.women.count)}</div><div class="muted">Женщины — ${gender.women.percent}%</div></div>
    </div>`;
}

// --- Custom locations (render / add / edit / delete) ---
function renderCustomLocations(){
  const list = $('customLocationsList'); if (!list) return;
  const prevScroll = list.scrollTop;
  const arr = Object.values(customLocations).sort((a,b) => new Date(b.timestamp) - new Date(a.timestamp));
  const count = $('customLocationsCount'); if (count) count.textContent = arr.length;
  if (arr.length === 0){
    list.innerHTML = '<div class="empty muted">Пока нет — добавьте первую локацию</div>';
    return;
  }
  list.innerHTML = arr.map(loc => `
    <div class="custom-location ${currentCustomLocation===loc.id? 'active':''}" data-id="${loc.id}">
      <div class="meta">
        <div class="name">${loc.name}</div>
        <div class="sub">${formatNumber(loc.population)} чел. • ${getLocationTypeName(loc.type)}</div>
      </div>
      <div class="actions">
        <button class="btn btn-edit" data-id="${loc.id}" title="Редактировать" type="button">✎</button>
        <button class="btn btn-delete" data-id="${loc.id}" title="Удалить" type="button">🗑</button>
      </div>
    </div>
  `).join('');
  list.scrollTop = prevScroll;
}

function handleAddLocation(){
  const getVal = id => $(id) ? $(id).value : '';
  const type = getVal('locationType') || 'village';
  const name = (getVal('locationName') || '').trim();
  const population = parseInt(getVal('locationPopulation'),10) || 0;
  const childrenPercent = parseFloat(getVal('childrenPercent')) || 0;
  const teensPercent = parseFloat(getVal('teensPercent')) || 0;
  const youthPercent = parseFloat(getVal('youthPercent')) || 0;
  const adultsPercent = parseFloat(getVal('adultsPercent')) || 0;
  const seniorsPercent = parseFloat(getVal('seniorsPercent')) || 0;
  const longliversPercent = parseFloat(getVal('longliversPercent')) || 0;
  const menPercent = parseFloat(getVal('menPercent')) || 0;
  const womenPercent = parseFloat(getVal('womenPercent')) || 0;

  if (!name){ showNotification('Введите название локации','error'); return; }
  if (!population || population <= 0){ showNotification('Введите корректное население','error'); return; }

  const totalAge = childrenPercent + teensPercent + youthPercent + adultsPercent + seniorsPercent + longliversPercent;
  if (Math.abs(totalAge - 100) > 0.6){ showNotification(`Сумма возрастных групп ≈100% (сейчас ${totalAge.toFixed(1)}%)`,'error'); return; }
  const totalGender = menPercent + womenPercent;
  if (Math.abs(totalGender - 100) > 0.6){ showNotification(`Сумма гендерных групп ≈100% (сейчас ${totalGender.toFixed(1)}%)`,'error'); return; }

  const id = editingLocationId || ('custom_' + Date.now());
  const loc = {
    id, type, name, population, timestamp: new Date().toISOString(),
    ageGroups: {
      children: { percent: childrenPercent, count: Math.round(population*childrenPercent/100) },
      teens:    { percent: teensPercent,    count: Math.round(population*teensPercent/100) },
      youth:    { percent: youthPercent,    count: Math.round(population*youthPercent/100) },
      adults:   { percent: adultsPercent,   count: Math.round(population*adultsPercent/100) },
      seniors:  { percent: seniorsPercent,  count: Math.round(population*seniorsPercent/100) },
      longlivers:{ percent: longliversPercent, count: Math.round(population*longliversPercent/100) }
    },
    gender: {
      men: { percent: menPercent, count: Math.round(population*menPercent/100) },
      women: { percent: womenPercent, count: Math.round(population*womenPercent/100) }
    }
  };

  customLocations[id] = loc;
  localStorage.setItem('customLocations', JSON.stringify(customLocations));

  renderCustomLocations();
  const panel = $('addLocationPanel'); if (panel) panel.classList.add('hidden');
  clearForm(true);
  showNotification(`Локация "${loc.name}" сохранена`, 'success');
  editingLocationId = null;
  setTimeout(()=> selectCustomLocation(id), 80);
}

function clearForm(noFocus){
  const form = $('addLocationForm'); if (form) form.reset();
  const defaults = { childrenPercent:'10.11', teensPercent:'11.69', youthPercent:'12.11', adultsPercent:'42.89', seniorsPercent:'18.8', longliversPercent:'4.4', menPercent:'45.44', womenPercent:'54.56' };
  Object.keys(defaults).forEach(k => { if ($(k)) $(k).value = defaults[k]; });
  if (!noFocus){
    const nameEl = $('locationName'); if (nameEl) nameEl.focus({preventScroll:true});
  }
}

function selectCustomLocation(id){
  const loc = customLocations[id];
  if (!loc) return;
  currentCustomLocation = id;
  document.querySelectorAll('.village-item').forEach(n => n.classList.remove('active'));
  renderCustomLocations();
  loadCustomLocationData(loc);
  showNotification(`Загружены данные для ${loc.name}`, 'success');
}
function loadCustomLocationData(loc){
  normalizeLocationData(loc);
  safeText('totalPopulation', formatNumber(loc.population));
  safeText('childrenCount', formatNumber(loc.ageGroups.children.count));
  safeText('teensCount', formatNumber(loc.ageGroups.teens.count));
  safeText('adultsCount', formatNumber(loc.ageGroups.adults.count));
  safeText('seniorsCount', formatNumber(loc.ageGroups.seniors.count));
  safeText('quickChildren', formatNumber(loc.ageGroups.children.count));
  safeText('quickAdults', formatNumber(loc.ageGroups.adults.count));
  safeText('quickSeniors', formatNumber(loc.ageGroups.seniors.count));
  updateChartsWithCustomData(loc);
  renderGenderPreview(loc.gender);
}
function updateChartsWithCustomData(loc){
  if (!loc) return;
  normalizeLocationData(loc);
  if (charts.age){ charts.age.data.datasets[0].data = [ loc.ageGroups.children.count, loc.ageGroups.teens.count, loc.ageGroups.youth.count, loc.ageGroups.adults.count, loc.ageGroups.seniors.count, loc.ageGroups.longlivers.count ]; charts.age.update(); }
  if (charts.gender){ charts.gender.data.datasets[0].data = [ loc.gender.men.percent, loc.gender.women.percent ]; charts.gender.update(); }
}
function deleteLocation(id){
  const loc = customLocations[id];
  if (!loc) return;
  if (!confirm(`Удалить "${loc.name}"?`)) return;
  delete customLocations[id];
  localStorage.setItem('customLocations', JSON.stringify(customLocations));
  if (currentCustomLocation === id){
    currentCustomLocation = null;
    selectVillage('kantyshevo');
  } else {
    renderCustomLocations();
  }
  showNotification(`Локация "${loc.name}" удалена`, 'success');
}
function openEditLocation(id){
  const loc = customLocations[id];
  if (!loc) return;
  const panel = $('addLocationPanel'); if (panel) panel.classList.remove('hidden');
  $('locationType') && ($('locationType').value = loc.type);
  $('locationName') && ($('locationName').value = loc.name);
  $('locationPopulation') && ($('locationPopulation').value = loc.population);
  $('childrenPercent') && ($('childrenPercent').value = loc.ageGroups.children.percent);
  $('teensPercent') && ($('teensPercent').value = loc.ageGroups.teens.percent);
  $('youthPercent') && ($('youthPercent').value = loc.ageGroups.youth.percent);
  $('adultsPercent') && ($('adultsPercent').value = loc.ageGroups.adults.percent);
  $('seniorsPercent') && ($('seniorsPercent').value = loc.ageGroups.seniors.percent);
  $('longliversPercent') && ($('longliversPercent').value = loc.ageGroups.longlivers.percent);
  $('menPercent') && ($('menPercent').value = loc.gender.men.percent);
  $('womenPercent') && ($('womenPercent').value = loc.gender.women.percent);

  editingLocationId = id;
  setTimeout(()=> { const n = $('locationName'); if (n) n.focus({preventScroll:true}); }, 120);
  showNotification(`Редактирование "${loc.name}" — внесите изменения и нажмите Сохранить`, 'info');
}

function getLocationTypeName(t){
  switch(t){
    case 'village': return 'Село';
    case 'town': return 'Посёлок';
    case 'city': return 'Город';
    case 'district': return 'Район';
    default: return t;
  }
}

// --- Guided tour (shortened) ---
let tourIndex = -1;
let tourOverlay = null;
let tourHighlight = null;
let tourTooltip = null;
let tourClose = null;

const tourStepsList = [
  { target: '[data-tour="header-theme"]', title: 'Тема интерфейса', text: 'Переключайте светлую/тёмную тему.' },
  { target: '[data-tour="sidebar-search"]', title: 'Поиск населённых пунктов', text: 'Быстро находите нужное село или посёлок.' },
  { target: '[data-tour="sidebar-add"]', title: 'Добавление локации', text: 'Добавляйте свои локации и сохраняйте их.' },
  { target: '[data-tour="chart-age"]', title: 'Возрастная структура', text: 'Здесь видна возрастная разбивка по группам.' }
];

function ensureTourElements(){
  if (tourOverlay) return;
  tourOverlay = $('tourOverlay');
  if (!tourOverlay) return;
  tourOverlay.classList.add('hidden');
  tourOverlay.style.pointerEvents = 'none';
  tourHighlight = document.createElement('div'); tourHighlight.className = 'tour-highlight';
  tourTooltip = document.createElement('div'); tourTooltip.className = 'tour-tooltip';
  tourTooltip.style.pointerEvents = 'auto';
  tourClose = document.createElement('button'); tourClose.className = 'tour-close'; tourClose.textContent = '✕';
  tourClose.type = 'button';
  tourClose.style.position = 'fixed';
  tourClose.style.top = '12px';
  tourClose.style.right = '12px';
  tourClose.style.zIndex = '6010';
  tourClose.style.padding = '6px 8px';
  tourClose.style.borderRadius = '8px';
  tourClose.style.cursor = 'pointer';
  tourClose.style.background = 'var(--card)';
  tourClose.style.border = '1px solid var(--surface-border)';
  tourClose.addEventListener('click', () => { endTour(); showNotification('Тур закрыт','info'); });
  tourOverlay.appendChild(tourHighlight);
  tourOverlay.appendChild(tourTooltip);
  tourOverlay.appendChild(tourClose);
}

function startTour(){
  ensureTourElements();
  if (!tourOverlay) return;
  tourSteps = tourStepsList;
  tourOverlay.classList.remove('hidden');
  tourIndex = -1;
  nextTour();
}
function endTour(){
  if (!tourOverlay) return;
  tourOverlay.classList.add('hidden');
  if (tourTooltip) tourTooltip.innerHTML = '';
  if (tourHighlight) tourHighlight.style.display = 'none';
  tourIndex = -1;
}
function nextTour(){ showTourStep(tourIndex + 1); }
function prevTour(){ showTourStep(tourIndex - 1); }

function showTourStep(index){
  ensureTourElements();
  if (!tourOverlay) return;
  if (index < 0) index = 0;
  if (index >= tourSteps.length){ endTour(); showNotification('Тур завершён','success'); return; }
  tourIndex = index;
  const step = tourSteps[tourIndex];

  if (step.target === '[data-tour="sidebar-add"]' || step.target === '[data-tour="save-location"]'){
    const panel = $('addLocationPanel');
    if (panel && panel.classList.contains('hidden')){
      panel.classList.remove('hidden');
      setTimeout(()=> { const f = panel.querySelector('input,select,button'); if (f) f.focus({preventScroll:true}); }, 120);
    }
  }

  const el = document.querySelector(step.target);
  if (!el) { nextTour(); return; }
  const rect = getVisibleRect(el);
  if (!rect) { nextTour(); return; }
  placeTour(rect, step);
}

function getVisibleRect(el){
  if (!el) return null;
  const r = el.getBoundingClientRect();
  if (r.width > 0 && r.height > 0) return r;
  const selectors = ['canvas','button','input','svg','div','section','label'];
  for (const s of selectors){
    const c = el.querySelector(s);
    if (c){
      const cr = c.getBoundingClientRect();
      if (cr.width > 0 && cr.height > 0) return cr;
    }
  }
  let p = el.parentElement;
  while(p){
    const pr = p.getBoundingClientRect();
    if (pr.width > 0 && pr.height > 0) return pr;
    p = p.parentElement;
  }
  return r;
}

function placeTour(rect, step){
  if (!tourHighlight || !tourTooltip || !tourOverlay) return;
  const padding = 12;
  Object.assign(tourHighlight.style, {
    left: `${rect.left - padding + window.scrollX}px`,
    top: `${rect.top - padding + window.scrollY}px`,
    width: `${rect.width + padding*2}px`,
    height: `${rect.height + padding*2}px`,
    display: 'block'
  });

  const title = step.title || '';
  const text = step.text || '';
  tourTooltip.innerHTML = `<div class="ttl">${title}</div><div class="txt">${text}</div>
    <div class="tour-controls" style="display:flex;gap:8px;justify-content:flex-end;margin-top:8px">
      <button class="btn ghost" id="tourPrev" ${tourIndex===0? 'disabled':''}>Назад</button>
      <button class="btn ghost" id="tourSkip">Пропустить</button>
      <button class="btn primary" id="tourNext">${tourIndex === tourSteps.length-1 ? 'Готово' : 'Далее'}</button>
    </div>`;

  const tooltipWidth = Math.min(360, window.innerWidth - 24);
  let top = rect.bottom + 14 + window.scrollY;
  let left = rect.left + window.scrollX;
  const belowSpace = window.innerHeight - rect.bottom;
  const aboveSpace = rect.top;
  if (belowSpace < 160 && aboveSpace > belowSpace) top = rect.top - 160 - 14 + window.scrollY;
  if (left + tooltipWidth > window.scrollX + window.innerWidth) left = window.scrollX + window.innerWidth - tooltipWidth - 12;
  if (left < 12) left = 12;
  if (window.innerWidth <= 520) {
    Object.assign(tourTooltip.style, {
      left: `${12 + window.scrollX}px`,
      top: `${window.scrollY + window.innerHeight - 20 - 160}px`,
      width: `${window.innerWidth - 24}px`,
      display: 'block',
      position: 'absolute'
    });
  } else {
    Object.assign(tourTooltip.style, {
      left: `${left}px`,
      top: `${top}px`,
      width: `${tooltipWidth}px`,
      display: 'block',
      position: 'absolute'
    });
  }

  tourOverlay.style.pointerEvents = 'none';
  tourTooltip.style.pointerEvents = 'auto';
  tourClose.style.pointerEvents = 'auto';

  document.getElementById('tourNext')?.addEventListener('click', nextTour, { once: true });
  document.getElementById('tourPrev')?.addEventListener('click', prevTour, { once: true });
  document.getElementById('tourSkip')?.addEventListener('click', () => { endTour(); showNotification('Тур пропущен','info'); }, { once: true });

  try {
    const scrollParent = (function findSP(node){
      if (!node) return null;
      let p = node.parentElement;
      while(p){
        const s = getComputedStyle(p).overflowY;
        if (/(auto|scroll|overlay)/.test(s)) return p;
        p = p.parentElement;
      }
      return null;
    })(document.querySelector(step.target));

    if (scrollParent && scrollParent !== document.scrollingElement && scrollParent !== document.body){
      const elRect = rect;
      const pr = scrollParent.getBoundingClientRect();
      const offset = elRect.top - pr.top - (pr.height/2) + (elRect.height/2);
      scrollParent.scrollTo({ top: scrollParent.scrollTop + offset, behavior:'smooth' });
    } else {
      document.querySelector(step.target)?.scrollIntoView({ behavior:'smooth', block:'center' });
    }
  } catch(e){ /* ignore */ }
}

// --- Bind UI and init ---
function bindUI(){
  bindThemeButtons();

  on($('startBtn'),'click', ()=> hideLanding(true));
  on($('demoBtn'),'click', ()=> { hideLanding(false); showNotification('Демо показано','info'); });
  on($('landingClose'),'click', ()=> hideLanding(false));

  on($('infoBtn'),'click', openModal);
  on($('modalCloseBtn'),'click', closeModal);
  on($('modalOkBtn'),'click', closeModal);
  const m = $('infoModal'); if (m) on(m,'click', e => { if (e.target === m) closeModal(); });

  // header export now triggers CSV export
  on($('exportBtn'),'click', exportData);

  const search = $('villageSearch');
  if (search) on(search,'input', (e) => {
    const q = e.target.value.trim().toLowerCase();
    document.querySelectorAll('.village-item').forEach(n => {
      const name = (n.dataset.name || '').toLowerCase();
      n.style.display = name.includes(q) ? '' : 'none';
    });
  });

  const vlist = $('villageList');
  if (vlist) on(vlist,'click', (e) => {
    const btn = e.target.closest('.village-item');
    if (!btn) return;
    selectVillage(btn.dataset.id);
  });

  document.querySelectorAll('.dropdown-toggle').forEach(btn => {
    if (btn.__bound) return;
    on(btn,'click', () => {
      const id = btn.dataset.target;
      const panel = $(id);
      if (!panel) return;
      const opening = panel.classList.contains('hidden');
      document.querySelectorAll('.panel').forEach(p => { if (p !== panel) p.classList.add('hidden'); });
      if (opening){
        panel.classList.remove('hidden');
        setTimeout(()=> { const f = panel.querySelector('input,select,button'); if (f) f.focus({preventScroll:true}); }, 120);
      } else panel.classList.add('hidden');
    });
    btn.__bound = true;
  });

  const addForm = $('addLocationForm');
  if (addForm) on(addForm,'submit', (e) => { e.preventDefault(); handleAddLocation(); });

  on($('clearFormBtn'),'click', (e) => { e?.preventDefault(); clearForm(false); });

  const customList = $('customLocationsList');
  if (customList) on(customList,'click', (e) => {
    const el = e.target.closest('.custom-location');
    if (!el) return;
    const id = el.dataset.id;
    if (e.target.classList.contains('btn-edit')) { openEditLocation(id); return; }
    if (e.target.classList.contains('btn-delete')) { deleteLocation(id); return; }
    selectCustomLocation(id);
  });

  on($('refreshBtn'),'click', ()=> showNotification('Данные обновлены','success'));
}

// --- Boot ---
document.addEventListener('DOMContentLoaded', () => {
  initTheme();
  bindUI();
  renderVillageList();
  loadVillageData(currentVillage);
  createCharts();
  renderCustomLocations();

  const m = $('infoModal'); if (m) m.classList.add('hidden');
  const t = $('tourOverlay'); if (t) t.classList.add('hidden');
  ensureTourElements?.();
});

// expose for debug
window.startTour = startTour;
window.endTour = endTour;
window.openModal = openModal;
window.closeModal = closeModal;

// Морфинг-модалки и blur для меню — оставлены, при открытии меню используется #modalBlur / menuBlur и т.д.
// (логика открытия/закрытия оффканваса уже работает и включает blur, см. ниже по коду)

// Дополнительные слушатели для меню и морфинг-модалок (используют существующие элементы #modalBlur, #menuBlur и т.п.)
// Эти блоки остались без изменений по поведению blur, только экспорт перемещён в шапку.
document.addEventListener('DOMContentLoaded', function () {
  const infoBtn = document.getElementById('infoAboutBtn');
  const modal = document.getElementById('infoAboutModal');
  const blurOverlay = document.getElementById('blurOverlay');
  const closeBtn = document.getElementById('infoAboutCloseBtn');
  const okBtn = document.getElementById('infoAboutOkBtn');
  let morphingClone = null;

  function openMorphModal() {
    if (!infoBtn) return;
    const rect = infoBtn.getBoundingClientRect();
    morphingClone = infoBtn.cloneNode(true);
    morphingClone.classList.add('morphing-clone');
    const scrollY = window.scrollY || document.documentElement.scrollTop;
    const scrollX = window.scrollX || document.documentElement.scrollLeft;
    Object.assign(morphingClone.style, {
      left: (rect.left + scrollX) + "px",
      top: (rect.top + scrollY) + "px",
      width: rect.width + "px",
      height: rect.height + "px"
    });
    document.body.appendChild(morphingClone);
    blurOverlay.classList.add('active');

    setTimeout(() => {
      const vW = Math.max(document.documentElement.clientWidth, window.innerWidth || 0);
      const vH = Math.max(document.documentElement.clientHeight, window.innerHeight || 0);
      const targetWidth = Math.min(370, vW * 0.94), targetHeight = 380;
      morphingClone.style.left = ((vW / 2) - (targetWidth / 2)) + "px";
      morphingClone.style.top = ((vH / 2) - (targetHeight / 2)) + "px";
      morphingClone.style.width = targetWidth + "px";
      morphingClone.style.height = targetHeight + "px";
      morphingClone.style.borderRadius = "18px";
      morphingClone.style.boxShadow = "0 20px 80px rgba(36,56,110,0.16)";
    }, 18);

    setTimeout(() => {
      modal.classList.add('show', 'active');
      modal.setAttribute('aria-hidden', "false");
      setTimeout(() => { morphingClone?.remove(); morphingClone = null; }, 160);
    }, 480);
    document.addEventListener('keydown', escClose);
  }

  function closeMorphModal() {
    modal.classList.remove('active');
    setTimeout(() => {
      modal.classList.remove('show');
      modal.setAttribute('aria-hidden', "true");
      blurOverlay.classList.remove('active');
    }, 180);
    document.removeEventListener('keydown', escClose);
  }
  function escClose(e) { if (e.key === 'Escape') closeMorphModal(); }

  infoBtn?.addEventListener('click', openMorphModal);
  closeBtn?.addEventListener('click', closeMorphModal);
  okBtn?.addEventListener('click', closeMorphModal);
  blurOverlay?.addEventListener('click', closeMorphModal);
});

document.addEventListener('DOMContentLoaded', function() {
  function renderDesktopHeaderBtns() {
    const desk = document.getElementById('headerCompact');
    if (!desk) return;
    desk.innerHTML = `
      <button class="btn" id="exportBtn">Экспорт</button>
      <button class="btn" id="infoBtn">О проекте</button>
      <button class="btn" id="infoAboutBtn">Справка</button>
    `;
  }
  renderDesktopHeaderBtns();

  const openBtn = document.getElementById('openMenuBtn');
  const sideMenu = document.getElementById('sideMenu');
  const closeBtn = document.getElementById('closeSideMenu');
  const modalBlur = document.getElementById('modalBlur');
  const offcanvasBlur = document.getElementById('offcanvasBlur') || document.getElementById('menuBlur');

  function openMenu() {
    if (sideMenu) sideMenu.classList.add('open');
    if (offcanvasBlur) offcanvasBlur.classList.add('show');
    if (modalBlur) modalBlur.classList.add('show');
    document.body.style.overflow = 'hidden';
  }
  function closeMenu() {
    if (sideMenu) sideMenu.classList.remove('open');
    if (offcanvasBlur) offcanvasBlur.classList.remove('show');
    if (modalBlur) modalBlur.classList.remove('show');
    document.body.style.overflow = '';
  }
  openBtn?.addEventListener('click', openMenu);
  closeBtn?.addEventListener('click', closeMenu);
  offcanvasBlur?.addEventListener('click', closeMenu);
  document.addEventListener('keydown', e=>{ if ((sideMenu && sideMenu.classList.contains('open')) && e.key === "Escape") closeMenu(); });

  document.getElementById('exportBtnMenu')?.addEventListener('click', ()=>{ closeMenu(); document.getElementById('exportBtn')?.click(); });
  document.getElementById('infoBtnMenu')?.addEventListener('click', ()=>{ closeMenu(); document.getElementById('infoBtn')?.click(); });
  document.getElementById('infoAboutBtnMenu')?.addEventListener('click', ()=>{ closeMenu(); document.getElementById('infoAboutBtn')?.click(); });
});

document.addEventListener('DOMContentLoaded', function() {
  const menuBtn = document.getElementById('menuBtn');
  const mobileMenu = document.getElementById('mobileMenu');
  const closeBtn = document.getElementById('closeMobileMenu');
  const menuBlur = document.getElementById('menuBlur');
  const menuBlurPrimary = document.getElementById('modalBlur');

  function openMenu() {
    mobileMenu.classList.add('open');
    if (menuBlur) menuBlur.classList.add('show');
    if (menuBlurPrimary) menuBlurPrimary.classList.add('show');
    document.body.style.overflow = 'hidden';
  }
  function closeMenu() {
    mobileMenu.classList.remove('open');
    if (menuBlur) menuBlur.classList.remove('show');
    if (menuBlurPrimary) menuBlurPrimary.classList.remove('show');
    document.body.style.overflow = '';
  }
  menuBtn?.addEventListener('click', openMenu);
  closeBtn?.addEventListener('click', closeMenu);
  menuBlur?.addEventListener('click', closeMenu);
  document.addEventListener('keydown', e => {
    if (mobileMenu.classList.contains('open') && e.key === "Escape") closeMenu();
  });

  document.getElementById('exportBtnMenu')?.addEventListener('click', () => { closeMenu(); document.getElementById('exportBtn')?.click(); });
  document.getElementById('infoBtnMenu')?.addEventListener('click', () => { closeMenu(); document.getElementById('infoBtn')?.click(); });
  document.getElementById('infoAboutBtnMenu')?.addEventListener('click', () => { closeMenu(); document.getElementById('infoAboutBtn')?.click(); });
});

document.addEventListener('DOMContentLoaded', function () {
  function morphModal(config) {
    const btn = document.getElementById(config.btnId);
    const modal = document.getElementById(config.modalId);
    const blur = document.getElementById('modalBlur');
    const closeBtn = document.getElementById(config.closeBtnId);
    const okBtn   = document.getElementById(config.okBtnId);
    let morphingClone = null;

    function open() {
      if (!btn) return;
      const rect = btn.getBoundingClientRect();
      morphingClone = btn.cloneNode(true);
      morphingClone.classList.add('morphing-clone');
      const scrollY = window.scrollY || document.documentElement.scrollTop;
      const scrollX = window.scrollX || document.documentElement.scrollLeft;
      Object.assign(morphingClone.style, {
        left: (rect.left + scrollX) + "px",
        top: (rect.top + scrollY) + "px",
        width: rect.width + "px",
        height: rect.height + "px"
      });
      document.body.appendChild(morphingClone);
      blur.classList.add('show');

      setTimeout(() => {
        const vW = Math.max(document.documentElement.clientWidth, window.innerWidth || 0);
        const vH = Math.max(document.documentElement.clientHeight, window.innerHeight || 0);
        const targetWidth = Math.min(370, vW * 0.94), targetHeight = 380;
        morphingClone.style.left = ((vW / 2) - (targetWidth / 2)) + "px";
        morphingClone.style.top = ((vH / 2) - (targetHeight / 2)) + "px";
        morphingClone.style.width = targetWidth + "px";
        morphingClone.style.height = targetHeight + "px";
        morphingClone.style.borderRadius = "18px";
        morphingClone.style.boxShadow = "0 20px 80px rgba(36,56,110,0.16)";
      }, 18);

      setTimeout(() => {
        modal.classList.add('show', 'active');
        modal.setAttribute('aria-hidden', "false");
        setTimeout(() => { morphingClone?.remove(); morphingClone = null; }, 160);
      }, 480);
      document.addEventListener('keydown', escClose);
    }
    function close() {
      modal.classList.remove('active');
      setTimeout(() => {
        modal.classList.remove('show');
        modal.setAttribute('aria-hidden', "true");
        blur.classList.remove('show');
      }, 180);
      document.removeEventListener('keydown', escClose);
    }
    function escClose(e) { if (e.key === 'Escape') close(); }

    btn?.addEventListener('click', open);
    closeBtn?.addEventListener('click', close);
    okBtn?.addEventListener('click', close);
    blur?.addEventListener('click', close);

    if (config.menuBtnId) {
      document.getElementById(config.menuBtnId)?.addEventListener('click', open);
    }
  }

  morphModal({
    btnId: 'infoAboutBtn',
    modalId: 'infoAboutModal',
    closeBtnId: 'infoAboutCloseBtn',
    okBtnId: 'infoAboutOkBtn',
    menuBtnId: 'infoAboutBtnMenu',
  });
  morphModal({
    btnId: 'infoBtn',
    modalId: 'infoProjectModal',
    closeBtnId: 'infoProjectCloseBtn',
    okBtnId: 'infoProjectOkBtn',
    menuBtnId: 'infoBtnMenu',
  });
});