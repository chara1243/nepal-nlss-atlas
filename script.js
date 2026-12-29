const $ = id => document.getElementById(id);
const COLORS = ['#0f8b8d', '#e4572e', '#3d5a80', '#c38d09', '#7b2d8e', '#2e7d32', '#b23a48'];

// Show a placeholder where a map image has not been uploaded yet
document.querySelectorAll('figure img').forEach(img => {
  const empty = () => img.parentElement.classList.add('empty');
  if (img.complete && !img.naturalWidth) empty();
  img.addEventListener('error', empty);
});

// Small CSV reader that also handles commas inside quotes
function parseCSV(text) {
  const lines = text.trim().split(/\r?\n/).map(line =>
    line.split(/,(?=(?:[^"]*"[^"]*")*[^"]*$)/).map(v => v.replace(/^"|"$/g, '')));
  const head = lines.shift();
  return lines.map(cells => Object.fromEntries(head.map((h, i) => [h, cells[i]])));
}

async function load(name) {
  const res = await fetch('data/' + name + '.csv');
  if (!res.ok) throw new Error('data/' + name + '.csv not found');
  return parseCSV(await res.text());
}

function bars(id, items, unit) {
  const max = Math.max(...items.map(d => d.value || 0));
  $(id).innerHTML = items.map((d, i) => {
    const has = !Number.isNaN(d.value);
    const text = has ? d.value.toFixed(1) + (unit === '%' ? '%' : '') : 'No data';
    return `<div class="row" title="${d.label}: ${text}"><span>${d.label}</span>
      <div class="track"><div class="bar" style="width:${has ? 100 * d.value / max : 0}%;background:${COLORS[i % 7]}"></div></div>
      <span>${text}</span></div>`;
  }).join('');
}

const num = v => (v === '' || v === undefined ? NaN : Number(v));
const options = (id, values) => { $(id).innerHTML = values.map(v => `<option value="${v[0]}">${v[1]}</option>`).join(''); };
const ranked = rows => rows.map(r => ({ label: r.district && r.name ? r.name : r.district, value: num(r.poverty_rate) }))
  .sort((a, b) => b.value - a.value);

async function start() {
  const [prov, info, dist, mun, corr] = await Promise.all(
    ['province', 'indicators', 'district', 'municipality', 'correlation'].map(load));

  options('indicator', info.map(m => [m.key, m.title]));
  const drawProvince = () => {
    const m = info.find(x => x.key === $('indicator').value);
    const national = prov.find(r => r.province === 'Nepal')[m.key];
    $('note').textContent = `Nepal: ${national}${m.unit === '%' ? '%' : ' ' + m.unit}. Source: NLSS IV, Table ${m.table}.`;
    bars('provinceChart', prov.filter(r => r.province !== 'Nepal')
      .map(r => ({ label: r.province, value: num(r[m.key]) })), m.unit);
  };

  options('province', [['all', 'All provinces'], ...[...new Set(dist.map(d => d.province))].map(p => [p, p])]);
  const drawDistrict = () => {
    const p = $('province').value;
    bars('districtChart', ranked(dist.filter(d => p === 'all' || d.province === p)), '%');
  };

  options('district', dist.map(d => d.district).sort().map(d => [d, d]));
  const drawLocal = () => bars('localChart', ranked(mun.filter(m => m.district === $('district').value)), '%');

  $('indicator').onchange = drawProvince;
  $('province').onchange = drawDistrict;
  $('district').onchange = drawLocal;
  drawProvince(); drawDistrict(); drawLocal();

  $('corr').innerHTML = '<tr><th>Indicator</th><th>n</th><th>rho</th><th>p</th><th>Holm p</th></tr>' +
    corr.map(c => `<tr><td>${c.indicator}</td><td>${c.n}</td><td>${c.rho}</td><td>${c.p_value}</td><td>${c.p_holm}</td></tr>`).join('');
}

start().catch(err => {
  $('error').hidden = false;
  $('error').textContent = 'The data did not load (' + err.message + '). Check that the data folder is uploaded, then refresh.';
});
