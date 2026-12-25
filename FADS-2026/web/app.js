(() => {
  'use strict';
  const tabs = {
    gl: ['G&L Sales', 'G&L Expanded — sale transactions', 'Add G&L workbook(s)', '.xlsx,.xlsm,.csv'],
    holdings: ['ByStatus Holdings', 'ByStatus Expanded — Sellable holdings lots', 'Add ByStatus workbook(s)', '.xlsx,.xlsm,.csv'],
    pdf: ['PDF Statements', 'PDF statements — balances and position controls', 'Add PDF statement(s)', '.pdf,.csv,.xlsx,.xlsm'],
    prior: ['Prior workbook', 'Optional prior FA workbook — comparison only', 'Add prior workbook(s)', '.xlsx,.xlsm,.csv'],
    other: ['Other / lots', 'Standard lots CSV / other broker workbooks', 'Add lots workbook(s)', '.xlsx,.xlsm,.csv']
  };
  const markets = {stock: 'US_Stock_History.xlsx', rbi: 'RBI_USD.xlsx', sbi: 'SBI_TT_BUY_USD.xlsx'};
  const $ = (id) => document.getElementById(id);
  const state = {report_type: 'original', mode: 'original', single: false, original: true, holder: '', source_dir: '', output: '', files: {}, market: {}, tickers: [], stock_sheets: [], ticker_sheets: {}};
  let activeTab = 'gl'; let originalHolder = ''; let bundled = {}; let outputCustom = false; let busy = false; let selected = new Set(); let pendingMarket = '';

  function displayPath(path) {
    if (!path) return '';
    const project = path.indexOf('/FADS-2026/');
    if (project >= 0) return path.slice(project + '/FADS-2026/'.length);
    if (path.includes('fads-gui-uploads-')) return `Uploaded: ${path.split('/').pop()}`;
    return path;
  }
  function filename(path) { return path ? path.split(/[\\/]/).pop() : ''; }
  function slug(value) { return value.trim().toLowerCase().replace(/[^\p{L}\p{N}\p{M}]+/gu, '-').replace(/^-+|-+$/g, '').replace(/-+/g, '-'); }
  function currentMode() { return state.report_type || state.mode || (state.single ? 'single' : (state.original ? 'original' : 'client')); }
  function suggestedOutput() { const mode = currentMode(); return mode === 'single' ? 'FADS_2026_Single_Sheet_Report.xlsx' : (mode === 'original' ? 'FADS_2026_Form_1_Stock_Report_original.xlsx' : (slug(state.holder) ? `FADS_2026_Form_1_Stock_Report_${slug(state.holder)}.xlsx` : '')); }
  function status(text, type = '') { $('status').textContent = text; $('status').className = type; }
  function error(text) { status(text, 'error'); }
  function setOutput() { if (!outputCustom) { state.output = suggestedOutput(); $('output').value = state.output; $('output').title = state.output; } }
  function element(tag, text) { const item = document.createElement(tag); if (text !== undefined) item.textContent = text; return item; }
  async function api(url, options = {}) {
    const response = await fetch(url, options);
    let data;
    try { data = await response.json(); } catch (_) { throw new Error(`Server returned ${response.status}.`); }
    if (!response.ok) throw new Error(data.error || `Server returned ${response.status}.`);
    return data;
  }
  function json(data) { return {method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify(data)}; }
  function controls() {
    const mode = currentMode(); const client = mode === 'client'; const original = mode === 'original';
    const locked = !client || busy;
    $('holder').readOnly = original || busy;
    $('source').disabled = original || busy; $('reload-source').disabled = original || busy;
    $('refresh-mapping').disabled = locked; $('reset-market').disabled = original || busy;
    document.querySelectorAll('.market-upload').forEach(button => { button.disabled = original || busy; });
    $('add-files').disabled = locked;
    $('remove-files').disabled = locked || !selected.size;
    $('select-all').disabled = locked || !(state.files[activeTab] || []).length;
    document.querySelectorAll('#mapping-body input, #mapping-body select').forEach(control => { control.disabled = locked; });
    document.querySelectorAll('#files-body input').forEach(control => { control.disabled = locked; });
    $('generate').disabled = busy;
    $('output').disabled = busy; $('reset-output').disabled = busy;
    document.querySelectorAll('input[name="mode"]').forEach(input => { input.disabled = busy; });
  }
  function renderTabs() {
    const container = $('tabs'); container.replaceChildren();
    Object.entries(tabs).forEach(([key, data]) => {
      const button = element('button', `${data[0]} (${(state.files[key] || []).length})`);
      button.type = 'button'; button.className = `tab${key === activeTab ? ' active' : ''}`; button.setAttribute('role', 'tab'); button.setAttribute('aria-selected', key === activeTab ? 'true' : 'false'); button.id = `tab-${key}`; button.setAttribute('aria-controls', 'file-panel');
      button.addEventListener('click', () => { activeTab = key; selected.clear(); renderTabs(); renderFiles(); });
      container.append(button);
    });
    $('file-panel').setAttribute('aria-labelledby', `tab-${activeTab}`);
    $('tab-description').textContent = tabs[activeTab][1]; $('add-files').textContent = tabs[activeTab][2];
  }
  function renderFiles() {
    const body = $('files-body'); body.replaceChildren();
    const files = state.files[activeTab] || [];
    if (!files.length) { const row = element('tr'); const cell = element('td', 'No files selected.'); cell.colSpan = 3; cell.className = 'empty'; row.append(cell); body.append(row); }
    files.forEach(file => {
      const row = element('tr'); const check = element('td'); check.className = 'check';
      const input = element('input'); input.type = 'checkbox'; input.checked = selected.has(file.path); input.setAttribute('aria-label', `Select ${file.name}`); input.addEventListener('change', () => { if (input.checked) selected.add(file.path); else selected.delete(file.path); updateSelection(); }); check.append(input);
      const name = element('td', file.name); name.className = 'file-name'; name.title = file.path;
      const folder = element('td', file.path.includes('fads-gui-uploads-') ? 'Uploaded' : file.relative); folder.className = 'file-folder'; folder.title = file.relative;
      row.append(check, name, folder); body.append(row);
    });
    updateSelection(); controls();
  }
  function updateSelection() {
    const files = state.files[activeTab] || [];
    $('selected-count').textContent = selected.size ? `${selected.size} selected` : '';
    $('select-all').checked = !!files.length && selected.size === files.length;
    $('select-all').indeterminate = selected.size > 0 && selected.size < files.length;
    controls();
  }
  function renderMapping() {
    const body = $('mapping-body'); body.replaceChildren();
    if (!state.tickers.length) { const row = element('tr'); const cell = element('td', 'No ticker detected yet. Add broker files and refresh.'); cell.colSpan = 2; cell.className = 'empty'; row.append(cell); body.append(row); return; }
    state.tickers.forEach(symbol => {
      const row = element('tr'); const tickerCell = element('td'); const sheetCell = element('td');
      const ticker = element('input'); ticker.type = 'text'; ticker.value = symbol; ticker.setAttribute('aria-label', `Ticker ${symbol}`); ticker.dataset.original = symbol;
      const select = element('select'); select.setAttribute('aria-label', `Price history sheet for ${symbol}`); select.dataset.original = symbol;
      const auto = element('option', 'Auto (flat / bundled)'); auto.value = ''; select.append(auto);
      state.stock_sheets.forEach(sheet => { const option = element('option', sheet.flat ? `${sheet.name} — flat ticker rows` : sheet.name); option.value = sheet.name; select.append(option); });
      select.value = state.ticker_sheets[symbol] || '';
      select.addEventListener('change', () => { state.ticker_sheets[ticker.value.trim().toUpperCase() || symbol] = select.value; });
      ticker.addEventListener('change', () => { const old = ticker.dataset.original; const value = ticker.value.trim().toUpperCase(); if (value && value !== old) { delete state.ticker_sheets[old]; state.ticker_sheets[value] = select.value; ticker.dataset.original = value; select.dataset.original = value; } });
      tickerCell.append(ticker); sheetCell.append(select); row.append(tickerCell, sheetCell); body.append(row);
    });
    controls();
  }
  function mapping() { const output = {}; document.querySelectorAll('#mapping-body tr').forEach(row => { const input = row.querySelector('input'); const select = row.querySelector('select'); if (input && select) output[input.value.trim().toUpperCase() || input.dataset.original] = select.value; }); return output; }
  function renderMarkets() { Object.keys(markets).forEach(key => { $(`market-${key}`).value = displayPath(state.market[key] || ''); $(`market-${key}`).title = state.market[key] || ''; }); }
  function render() { $('holder').value = state.holder; $('source').value = displayPath(state.source_dir); $('source').title = state.source_dir; $('output').value = state.output; $('output').title = state.output; renderMarkets(); renderTabs(); renderFiles(); renderMapping(); controls(); }
  async function refresh() {
    try { const details = await api('/api/refresh', json({files: state.files, market: state.market, ticker_sheets: mapping()})); Object.assign(state, details); renderMapping(); status(`Found ${state.tickers.length} ticker(s) and ${state.stock_sheets.length} stock worksheet(s).`); }
    catch (exc) { error(exc.message); }
  }
  async function reloadSource(path) {
    try { const details = await api(`/api/scan?path=${encodeURIComponent(path || 'source')}`); Object.assign(state, details); render(); status('Source folder loaded — existing broker, prior and statement files were discovered.'); }
    catch (exc) { error(exc.message); }
  }
  async function setMode(mode) {
    if (typeof mode === 'boolean') mode = mode ? 'original' : 'client';
    state.report_type = mode; state.mode = mode; state.single = mode === 'single'; state.original = mode === 'original';
    outputCustom = false; selected.clear();
    document.querySelectorAll('input[name="mode"]').forEach(input => { input.checked = input.value === mode; });
    if (mode === 'original' || mode === 'single') { state.holder = originalHolder; await reloadSource('source'); }
    else if (state.holder === originalHolder) { state.holder = ''; }
    $('source-hint').textContent = mode === 'original' ? 'Original mode uses supplied source files. Select Another client to edit files or holder.' : (mode === 'single' ? 'Single-sheet mode creates one Form 1 Stocks sheet with transaction-wise details and AO:AQ verify formulas. File selections and mappings are ignored.' : 'Enter a holder, then add/remove files or select a source folder. No folder or filename changes are required.');
    setOutput(); render();
  }
  function filePicker() { const picker = $('file-picker'); picker.accept = tabs[activeTab][3]; picker.value = ''; picker.click(); }
  async function uploadFiles(files) {
    if (!files.length) return;
    const data = new FormData(); Array.from(files).forEach(file => data.append('file', file));
    try { const result = await api(`/api/upload?category=${encodeURIComponent(activeTab)}`, {method: 'POST', body: data}); result.files.forEach(file => { if (!(state.files[activeTab] || []).some(item => item.path === file.path)) (state.files[activeTab] ||= []).push(file); }); renderTabs(); renderFiles(); if (['gl', 'holdings', 'other'].includes(activeTab)) await refresh(); status('Files selected. They are read in place; no copying or renaming is required.'); }
    catch (exc) { error(exc.message); }
  }
  async function uploadMarket(file) {
    if (!file) return;
    const key = pendingMarket; const data = new FormData(); data.append('file', file);
    try { const result = await api(`/api/upload?category=${encodeURIComponent(key)}`, {method: 'POST', body: data}); state.market[key] = result.path; if (key === 'stock') await refresh(); renderMarkets(); status(`${key.toUpperCase()} workbook selected. Bundled data remains available as a fallback where applicable.`); }
    catch (exc) { error(exc.message); }
  }
  async function generate() {
    if (busy) return;
    if (currentMode() === 'client' && !state.holder.trim()) { error('Enter the full holder name for another client.'); $('holder').focus(); return; }
    if (!state.output.trim()) { error('Enter an output Excel filename.'); $('output').focus(); return; }
    if (!/\.xlsx$/i.test(state.output.trim())) { error('Output must end in .xlsx.'); $('output').focus(); return; }
    busy = true; controls(); status('Generating workbook from selected sources…'); $('result').hidden = true;
    try {
      const exists = await api(`/api/exists?path=${encodeURIComponent(state.output)}`);
      if (exists.original) throw new Error('The original workbook is preserved. Choose a different output filename.');
      if (exists.exists && !window.confirm(`Replace the existing workbook ${filename(state.output)}?`)) { status('Generation cancelled — the existing workbook was not changed.'); return; }
      const mode = currentMode();
      const result = await api('/api/generate', json({...state, report_type: mode, mode, single: mode === 'single', original: mode === 'original', ticker_sheets: mapping()}));
      $('result').hidden = false; $('result-text').textContent = `${result.holder} • ${result.lots} lots (${result.in_scope} in scope) • ${result.warnings.length} input warning(s) • RBI ${result.fx_date} ₹${result.fx_rate.toLocaleString('en-IN', {minimumFractionDigits: 4, maximumFractionDigits: 4})}`;
      $('download').href = result.download; $('download').hidden = false;
      $('warnings').hidden = !result.warnings.length; $('warning-list').replaceChildren(); result.warnings.forEach(warning => $('warning-list').append(element('li', warning)));
      status(`Created ${result.filename} — ${result.lots} lots; ${result.in_scope} in scope; ${result.warnings.length} input warning(s).`, 'success');
    } catch (exc) { error(exc.message); }
    finally { busy = false; controls(); }
  }

  document.querySelectorAll('input[name="mode"]').forEach(input => input.addEventListener('change', () => setMode(input.value)));
  $('holder').addEventListener('input', () => { state.holder = $('holder').value; setOutput(); });
  $('source').addEventListener('keydown', event => { if (event.key === 'Enter') reloadSource($('source').value); });
  $('reload-source').addEventListener('click', () => reloadSource($('source').value));
  $('output').addEventListener('input', () => { outputCustom = true; state.output = $('output').value; $('output').title = state.output; });
  $('reset-output').addEventListener('click', () => { outputCustom = false; setOutput(); });
  $('refresh-mapping').addEventListener('click', refresh);
  $('add-files').addEventListener('click', filePicker);
  $('file-picker').addEventListener('change', event => uploadFiles(event.target.files));
  $('select-all').addEventListener('change', event => { selected = event.target.checked ? new Set((state.files[activeTab] || []).map(file => file.path)) : new Set(); renderFiles(); });
  $('remove-files').addEventListener('click', async () => { state.files[activeTab] = (state.files[activeTab] || []).filter(file => !selected.has(file.path)); selected.clear(); renderTabs(); renderFiles(); if (['gl', 'holdings', 'other'].includes(activeTab)) await refresh(); status('Selected files removed from this run; source files were not changed.'); });
  document.querySelectorAll('.market-upload').forEach(button => button.addEventListener('click', () => { pendingMarket = button.dataset.market; $('market-picker').value = ''; $('market-picker').click(); }));
  $('market-picker').addEventListener('change', event => uploadMarket(event.target.files[0]));
  $('reset-market').addEventListener('click', async () => { state.market = {...bundled}; renderMarkets(); await refresh(); status('Bundled stock, RBI and SBI workbooks restored.'); });
  $('generate').addEventListener('click', generate);

  api('/api/state').then(details => { Object.assign(state, details); originalHolder = details.original_holder || state.holder; bundled = {...state.market}; state.output = filename(state.output); document.querySelectorAll('input[name="mode"]').forEach(input => { input.checked = input.value === currentMode(); }); $('source-hint').textContent = currentMode() === 'single' ? 'Single-sheet mode creates one Form 1 Stocks sheet with transaction-wise details and AO:AQ verify formulas. File selections and mappings are ignored.' : $('source-hint').textContent; render(); status(details.status || 'Ready — existing source files are loaded.'); }).catch(exc => error(exc.message));
})();
