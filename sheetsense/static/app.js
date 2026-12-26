const $ = s => document.querySelector(s);
const fmt = n => Number(n).toLocaleString('en-US', {maximumFractionDigits: 0});
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const QUALITY_LABELS = {
  rows_above_header: 'title rows skipped above the header',
  blank_rows_skipped: 'blank rows removed',
  duplicate_rows_removed: 'exact duplicate rows removed',
  total_rows_skipped: 'TOTAL rows excluded from the maths',
  revenue_calculated: 'missing totals calculated as qty × price',
  missing_quantity_defaulted: 'missing quantities defaulted to 1',
  missing_category_filled: 'missing categories filled as Uncategorised',
  unreadable_dates: 'unreadable dates kept out of the monthly trend',
  rows_without_product_skipped: 'rows without a product skipped',
  rows_without_revenue_skipped: 'rows without any amount skipped',
};

function bars(el, items, labelKey) {
  const max = Math.max(...items.map(i => i.revenue), 1);
  el.innerHTML = items.map(i => `
    <div class="bar-row"><span>${esc(i[labelKey])}</span>
      <div class="bar"><i style="width:${Math.max(3, 100 * i.revenue / max)}%"></i></div>
      <output>${fmt(i.revenue)}</output></div>`).join('') || '<p>No data.</p>';
}

async function analyse(form) {
  $('#status').textContent = '';
  const res = await fetch('/api/analyse', {method: 'POST', body: form});
  const data = await res.json();
  if (!res.ok) { $('#status').textContent = data.error || 'Something went wrong.'; return; }
  const s = data.summary;
  $('#stats').innerHTML = [
    ['Total revenue', fmt(s.total_revenue), `${s.date_from} → ${s.date_to}`],
    ['Orders', fmt(s.orders), `${fmt(s.units_sold)} units sold`],
    ['Avg order value', fmt(s.avg_order_value), `${s.products} products · ${s.categories} categories`],
    ['Best month', s.best_month ? s.best_month.month : '—', s.best_month ? fmt(s.best_month.revenue) + ' revenue' : ''],
  ].map(([k, v, sub]) => `<div class="stat"><small>${k}</small><b>${v}</b><span>${sub}</span></div>`).join('');
  bars($('#cat-chart'), s.by_category, 'name');
  bars($('#month-chart'), s.by_month, 'month');
  $('#top-table tbody').innerHTML = s.top_products.map(p =>
    `<tr><td>${esc(p.name)}</td><td><strong>${fmt(p.revenue)}</strong></td><td>${fmt(p.units)}</td><td>${p.share}%</td></tr>`).join('');
  const q = Object.entries(data.quality).filter(([, v]) => v > 0);
  $('#quality').innerHTML = q.length
    ? q.map(([k, v]) => `<li><strong>${v}</strong> ${QUALITY_LABELS[k] || k}</li>`).join('')
    : '<li>Sheet was already clean — nothing to fix.</li>';
  $('#preview tbody').innerHTML = data.preview.map(r =>
    `<tr><td>${esc(r.date)}</td><td>${esc(r.product)}</td><td>${esc(r.category)}</td><td>${fmt(r.quantity)}</td><td>${fmt(r.unit_price)}</td><td><strong>${fmt(r.revenue)}</strong></td><td>${esc(r.region)}</td></tr>`).join('');
  $('#dl-xlsx').href = `/api/download/${data.token}/xlsx`;
  $('#dl-csv').href = `/api/download/${data.token}/csv`;
  $('#results').hidden = false;
  $('#results').scrollIntoView({behavior: 'smooth'});
}

$('#sample').addEventListener('click', () => {
  const f = new FormData(); f.append('sample', '1'); analyse(f);
});
$('#file').addEventListener('change', e => {
  if (!e.target.files[0]) return;
  const f = new FormData(); f.append('file', e.target.files[0]); analyse(f);
});
const drop = $('#drop');
['dragover', 'dragenter'].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.add('over'); }));
['dragleave', 'drop'].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.remove('over'); }));
drop.addEventListener('drop', e => {
  const file = e.dataTransfer.files[0]; if (!file) return;
  const f = new FormData(); f.append('file', file); analyse(f);
});
