(() => {
  const $ = (id) => document.getElementById(id);
  const state = { rows: [], headers: [], mapping: { site: '', grade: '', gender: '', group: '' }, siteChart: null, groupChart: null };
  const privatePattern = /(nombre|apellido|documento|c[eé]dula|cedula|identificaci[oó]n|tel[eé]fono|celular|m[oó]vil|correo|email|direcci[oó]n|nacimiento|fecha de nacimiento|acudiente|responsable|contacto|estudiante\s*id|c[oó]digo\s*(del\s*)?estudiante|matr[ií]cula|usuario|contrase[nñ]a)/i;
  const colorSet = ['#2563eb','#16a34a','#ec4899','#8b5cf6','#f59e0b','#06b6d4','#64748b','#e879f9'];

  $('menuToggle').addEventListener('click', () => {
    const nav = $('mainNav'); const open = nav.classList.toggle('is-open');
    $('menuToggle').setAttribute('aria-expanded', String(open));
  });
  document.querySelectorAll('#mainNav a').forEach(a => a.addEventListener('click', () => $('mainNav').classList.remove('is-open')));
  $('fileInput').addEventListener('change', handleFile);
  ['mapSite','mapGrade','mapGender','mapGroup','siteFilter'].forEach(id => $(id).addEventListener('change', updateDashboard));

  async function handleFile(event) {
    const file = event.target.files?.[0]; if (!file) return;
    try {
      const bytes = await file.arrayBuffer();
      const sample = new TextDecoder('utf-8').decode(new Uint8Array(bytes.slice(0, 120))).trim().toLowerCase();
      if (sample.startsWith('<!doctype html') || sample.startsWith('<html') || sample.includes('<frameset')) {
        throw new Error('El archivo seleccionado es una página HTML de Excel que apunta a una hoja externa faltante; no contiene la tabla de datos. Vuelve a exportar el libro desde Excel como .xlsx o guarda la hoja como .csv.');
      }
      if (!window.XLSX) throw new Error('No se pudo cargar el lector de Excel. Comprueba tu conexión a internet o utiliza un archivo CSV.');
      const workbook = XLSX.read(bytes, { type: 'array', cellDates: true });
      const sheet = workbook.Sheets[workbook.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(sheet, { defval: '', raw: false });
      if (!rows.length) throw new Error('La primera hoja no contiene filas de datos. Comprueba que la hoja tenga encabezados en la primera fila.');
      // Excluir del conjunto de trabajo las columnas que pueden identificar a estudiantes o familias.
      state.headers = Object.keys(rows[0]).filter(header => !privatePattern.test(header));
      if (!state.headers.length) throw new Error('No se encontraron columnas estadísticas seguras. Elimina los datos identificables y vuelve a cargar el archivo.');
      state.rows = rows.map(row => Object.fromEntries(state.headers.map(header => [header, row[header] ?? ''])))
        .filter(row => Object.values(row).some(v => String(v).trim() !== ''));
      $('fileName').textContent = file.name;
      $('mappingPanel').hidden = false;
      populateMappings();
      $('dataNotice').className = 'notice notice--info';
      $('dataNotice').innerHTML = '<span class="notice__icon">✓</span><div><strong>Archivo leído correctamente.</strong><p>Los datos se procesan en este navegador. Revisa las variables asignadas antes de interpretar los gráficos.</p></div>';
      updateDashboard();
      $('mappingPanel').scrollIntoView({ behavior: 'smooth', block: 'nearest' });
    } catch (error) {
      $('dataNotice').className = 'notice notice--warning';
      $('dataNotice').innerHTML = `<span class="notice__icon">!</span><div><strong>No fue posible leer el archivo.</strong><p>${escapeHtml(error.message)}</p></div>`;
    }
  }

  function populateMappings() {
    const definitions = [
      ['mapSite','site',/(sede|instituci[oó]n|establecimiento)/i],
      ['mapGrade','grade',/(grado|curso|nivel|grupo)/i],
      ['mapGender','gender',/(sexo|g[eé]nero)/i],
      ['mapGroup','group',/(poblaci[oó]n|grupo poblacional|etnia|discapacidad|condici[oó]n|migrante|v[ií]ctima)/i]
    ];
    for (const [id,key,pattern] of definitions) {
      const select = $(id); select.innerHTML = '<option value="">No asignada</option>';
      state.headers.filter(h => !privatePattern.test(h)).forEach(header => {
        const option = document.createElement('option'); option.value = header; option.textContent = header; select.appendChild(option);
      });
      const candidate = state.headers.find(h => pattern.test(h) && !privatePattern.test(h));
      state.mapping[key] = candidate || '';
      select.value = state.mapping[key];
    }
    const siteFilter = $('siteFilter'); siteFilter.innerHTML = '<option value="">Todas las sedes</option>';
  }

  function updateDashboard() {
    if (!state.rows.length) return;
    state.mapping.site = $('mapSite').value; state.mapping.grade = $('mapGrade').value;
    state.mapping.gender = $('mapGender').value; state.mapping.group = $('mapGroup').value;
    const siteValues = uniqueValues(state.rows, state.mapping.site);
    const siteFilter = $('siteFilter'); const previous = siteFilter.value;
    siteFilter.innerHTML = '<option value="">Todas las sedes</option>';
    siteValues.forEach(value => { const opt = document.createElement('option'); opt.value = value; opt.textContent = value; siteFilter.appendChild(opt); });
    if (siteValues.includes(previous)) siteFilter.value = previous;
    const selectedSite = siteFilter.value;
    const rows = selectedSite && state.mapping.site ? state.rows.filter(row => String(row[state.mapping.site]) === selectedSite) : state.rows;
    $('kpiRecords').textContent = rows.length.toLocaleString('es-CO');
    $('kpiRecordsNote').textContent = 'Registros en el filtro actual';
    $('kpiSites').textContent = state.mapping.site ? siteValues.length.toLocaleString('es-CO') : '—';
    $('kpiSitesNote').textContent = state.mapping.site ? 'Sedes distintas identificadas' : 'Asigna la columna Sede';
    $('kpiGrades').textContent = state.mapping.grade ? uniqueValues(rows, state.mapping.grade).length.toLocaleString('es-CO') : '—';
    $('kpiVariables').textContent = state.headers.filter(h => !privatePattern.test(h)).length.toLocaleString('es-CO');
    $('filteredCount').textContent = `${rows.length.toLocaleString('es-CO')} registros visibles`;
    drawSiteChart(rows); drawGroupChart(rows); drawPreview(rows);
  }

  function drawSiteChart(rows) {
    const key = state.mapping.site; const empty = $('siteEmpty');
    if (!key) { empty.textContent = 'Asigna la columna Sede para activar este gráfico.'; $('siteChart').closest('.chart-card').classList.remove('is-active'); if (state.siteChart) state.siteChart.destroy(); return; }
    const counts = countBy(rows, key); if (state.siteChart) state.siteChart.destroy();
    state.siteChart = new Chart($('siteChart'), { type: 'bar', data: { labels: counts.labels, datasets: [{ data: counts.values, backgroundColor: colorSet, borderRadius: 9, maxBarThickness: 46 }] }, options: chartOptions(false) });
    $('siteChart').closest('.chart-card').classList.add('is-active');
  }
  function drawGroupChart(rows) {
    const key = state.mapping.group || state.mapping.gender; const empty = $('groupEmpty');
    if (!key) { empty.textContent = 'Asigna una columna de grupo poblacional o sexo/género.'; $('groupChart').closest('.chart-card').classList.remove('is-active'); if (state.groupChart) state.groupChart.destroy(); return; }
    const counts = countBy(rows, key); if (state.groupChart) state.groupChart.destroy();
    state.groupChart = new Chart($('groupChart'), { type: 'doughnut', data: { labels: counts.labels, datasets: [{ data: counts.values, backgroundColor: colorSet, borderWidth: 3, borderColor: '#fff', hoverOffset: 5 }] }, options: { ...chartOptions(true), cutout: '62%' } });
    $('groupChart').closest('.chart-card').classList.add('is-active');
    $('groupChart').closest('.chart-card').querySelector('h3').textContent = `Distribución: ${key}`;
  }
  function chartOptions(isDoughnut) { return { responsive: true, maintainAspectRatio: false, plugins: { legend: { display: isDoughnut, position: 'bottom', labels: { color: '#64748b', usePointStyle: true, boxWidth: 7, font: { family: 'DM Sans', size: 10 } } }, tooltip: { backgroundColor: '#152c4a', padding: 11, displayColors: true } }, scales: isDoughnut ? {} : { x: { grid: { display: false }, ticks: { color: '#64748b', font: { size: 10 } } }, y: { beginAtZero: true, grid: { color: '#edf2ee' }, ticks: { precision: 0, color: '#64748b', font: { size: 10 } } } } }; }
  function drawPreview(rows) {
    const tbody = $('dataPreview'); tbody.innerHTML = '';
    const safeHeaders = state.headers.filter(h => !privatePattern.test(h)).slice(0, 8);
    if (!safeHeaders.length) { tbody.innerHTML = '<tr><td colspan="2" class="table-placeholder">No se encontraron variables no identificables para mostrar.</td></tr>'; return; }
    safeHeaders.forEach(header => {
      const tr = document.createElement('tr'); const td1 = document.createElement('td'); const td2 = document.createElement('td');
      td1.textContent = header; const uniqueCount = uniqueValues(rows, header).length;
      td2.textContent = `${uniqueCount.toLocaleString('es-CO')} categorías o valores distintos`; tr.append(td1,td2); tbody.appendChild(tr);
    });
  }
  function uniqueValues(rows, key) { if (!key) return []; return [...new Set(rows.map(r => String(r[key] ?? '').trim()).filter(Boolean))].sort((a,b)=>a.localeCompare(b,'es')); }
  function countBy(rows, key) { const map = new Map(); rows.forEach(r => { const value = String(r[key] ?? '').trim() || 'Sin dato'; map.set(value,(map.get(value)||0)+1); }); const entries=[...map.entries()].sort((a,b)=>b[1]-a[1]).slice(0,12); return {labels:entries.map(e=>e[0]),values:entries.map(e=>e[1])}; }
  function escapeHtml(s) { return String(s).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c])); }
})();
