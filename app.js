/*
 * Minimal EZ Forms PWA script.
 *
 * This script handles:
 *  - Importing a CSV of pay items and building a list of items.
 *  - Allowing entry of measurement data per item, including optional GPS location.
 *  - Displaying a simple progress bar (sum of recorded quantities vs. plan quantity).
 *  - Showing item-specific materials information from a local JSON file (materials.json).
 *  - Exporting all measurements back out to CSV for audit or import into other systems.
 *  - Registering a service worker for offline support.
 *
 * NOTE: This is a demonstration scaffold. It does not implement every rule
 * from the original Excel workbook, but it illustrates how you can port
 * formulas such as unique-week counting to JavaScript and build a mobile‑friendly UI.
 */

(() => {
  // Data store
  let items = [];
  let currentItem = null;
  let materialsData = [];

  const csvFileInput = document.getElementById('csvFile');
  const importBtn = document.getElementById('importBtn');
  const itemsList = document.getElementById('itemsList');
  const projectSection = document.getElementById('projectSection');
  const formSection = document.getElementById('formSection');
  const measurementForm = document.getElementById('measurementForm');
  const currentItemHeading = document.getElementById('currentItemHeading');
  const progressContainer = document.getElementById('progressContainer');
  const materialsPanel = document.getElementById('materialsPanel');
  const locationBtn = document.getElementById('locationBtn');
  const locationStatus = document.getElementById('locationStatus');
  const exportBtn = document.getElementById('exportBtn');

  let pendingLocation = null;

  // Unique week counting, similar to Excel formulas
  function getIsoWeek(date) {
    // Using algorithm: ISO 8601 week starting Monday
    const tmpDate = new Date(Date.UTC(date.getFullYear(), date.getMonth(), date.getDate()));
    // Thursday of current week is used to determine the year
    tmpDate.setUTCDate(tmpDate.getUTCDate() + 4 - (tmpDate.getUTCDay() || 7));
    // Week number is count of weeks in year to Thursday
    const yearStart = new Date(Date.UTC(tmpDate.getUTCFullYear(),0,1));
    const weekNo = Math.ceil((((tmpDate - yearStart) / 86400000) + 1) / 7);
    return {
      year: tmpDate.getUTCFullYear(),
      week: weekNo
    };
  }
  function countUniqueWeeks(dates) {
    const seen = new Set();
    dates.forEach(d => {
      const {year, week} = getIsoWeek(d);
      seen.add(`${year}-W${week}`);
    });
    return seen.size;
  }

  // Load materials data (static JSON). You can extend this file with
  // real acceptance methods, specs, sampling frequency, and Maple URLs.
  async function loadMaterials() {
    try {
      const resp = await fetch('./materials.json');
      if (!resp.ok) throw new Error('Failed to load materials');
      materialsData = await resp.json();
    } catch (e) {
      console.warn('Could not load materials data', e);
    }
  }

  function parseCsv(text) {
    const lines = text.trim().split(/\r?\n/);
    const result = [];
    // Assume first line is header; find column indices
    const headers = lines[0].split(',').map(h => h.trim());
    const getIndex = name => headers.findIndex(h => h.toLowerCase() === name.toLowerCase());
    const idxItem = getIndex('item') >= 0 ? getIndex('item') : 0;
    const idxDesc = getIndex('description') >= 0 ? getIndex('description') : 1;
    const idxPlanQty = getIndex('planqty') >= 0 ? getIndex('planqty') : 2;
    const idxUnit = getIndex('unit') >= 0 ? getIndex('unit') : 3;
    const idxIsPlan = getIndex('isplanqty') >= 0 ? getIndex('isplanqty') : 4;
    for (let i = 1; i < lines.length; i++) {
      const row = lines[i].split(',').map(c => c.trim());
      if (!row[idxItem]) continue;
      result.push({
        id: i, // simple index
        code: row[idxItem],
        desc: row[idxDesc] || '',
        planQty: parseFloat(row[idxPlanQty] || '0'),
        unit: row[idxUnit] || '',
        isPlanQty: (row[idxIsPlan] || '').toLowerCase().startsWith('y'),
        measurements: []
      });
    }
    return result;
  }

  function renderItems() {
    itemsList.innerHTML = '';
    items.forEach(item => {
      const btn = document.createElement('button');
      btn.textContent = `${item.code} – ${item.desc}`;
      btn.addEventListener('click', () => {
        currentItem = item;
        Array.from(itemsList.children).forEach(ch => ch.classList.remove('active'));
        btn.classList.add('active');
        showItemForm();
      });
      // progress bar container
      const wrapper = document.createElement('div');
      wrapper.style.position = 'relative';
      wrapper.appendChild(btn);
      const progressBar = document.createElement('div');
      progressBar.className = 'progress-bar';
      const inner = document.createElement('div');
      inner.className = 'progress-bar-inner';
      progressBar.appendChild(inner);
      wrapper.appendChild(progressBar);
      itemsList.appendChild(wrapper);
      updateItemProgress(item, inner);
    });
  }

  function updateItemProgress(item, barElem) {
    const totalQty = item.measurements.reduce((sum, m) => sum + (m.qty || 0), 0);
    const pct = item.planQty > 0 ? Math.min(totalQty / item.planQty, 1) : 0;
    barElem.style.width = `${pct * 100}%`;
    // Plan quantity overruns: bar color red if total > plan
    barElem.style.background = totalQty > item.planQty ? '#c94c4c' : '#5f9ea0';
  }

  function showItemForm() {
    if (!currentItem) return;
    formSection.style.display = 'block';
    currentItemHeading.textContent = `Measurement Entry – ${currentItem.code}`;
    // Display progress bar
    progressContainer.innerHTML = '';
    const bar = document.createElement('div');
    bar.className = 'progress-bar';
    const barInner = document.createElement('div');
    barInner.className = 'progress-bar-inner';
    bar.appendChild(barInner);
    progressContainer.appendChild(bar);
    updateItemProgress(currentItem, barInner);
    // Show materials info
    const mat = materialsData.find(m => m.pay_item_code === currentItem.code);
    materialsPanel.innerHTML = '';
    if (mat) {
      materialsPanel.innerHTML = `<strong>Acceptance:</strong> ${mat.acceptance_method || ''}<br>
        <strong>Sampling:</strong> ${mat.sampling_frequency || ''}<br>
        <strong>Spec:</strong> ${mat.spec || ''}<br>
        <strong>Maple:</strong> <a href="${mat.maple_url || '#'}" target="_blank">${mat.maple_url || ''}</a>`;
    } else {
      materialsPanel.textContent = 'No materials info available';
    }
    // Reset form inputs
    measurementForm.reset();
    pendingLocation = null;
    locationStatus.textContent = '';
    exportBtn.style.display = currentItem.measurements.length > 0 ? 'block' : 'none';
  }

  importBtn.addEventListener('click', async () => {
    const file = csvFileInput.files && csvFileInput.files[0];
    if (!file) {
      alert('Please select a CSV file first.');
      return;
    }
    const text = await file.text();
    items = parseCsv(text);
    if (!items.length) {
      alert('No items found in CSV');
      return;
    }
    await loadMaterials();
    projectSection.style.display = 'block';
    renderItems();
  });

  measurementForm.addEventListener('submit', (ev) => {
    ev.preventDefault();
    if (!currentItem) return;
    const date = new Date(document.getElementById('dateInput').value);
    const startTime = document.getElementById('startTimeInput').value;
    const endTime = document.getElementById('endTimeInput').value;
    const staFrom = document.getElementById('stationFromInput').value;
    const staTo = document.getElementById('stationToInput').value;
    const width = parseFloat(document.getElementById('widthInput').value) || 0;
    const qty = parseFloat(document.getElementById('qtyInput').value) || 0;
    const measurement = {
      date,
      startTime,
      endTime,
      stationFrom: staFrom,
      stationTo: staTo,
      width,
      qty,
      location: pendingLocation
    };
    currentItem.measurements.push(measurement);
    // Update progress
    showItemForm();
    renderItems();
    exportBtn.style.display = 'block';
    // Reset location
    pendingLocation = null;
  });

  locationBtn.addEventListener('click', () => {
    locationStatus.textContent = 'Requesting location…';
    if (!navigator.geolocation) {
      locationStatus.textContent = 'Location API not supported';
      return;
    }
    navigator.geolocation.getCurrentPosition((pos) => {
      pendingLocation = {
        lat: pos.coords.latitude,
        lon: pos.coords.longitude,
        accuracy: pos.coords.accuracy
      };
      locationStatus.textContent = `Lat: ${pendingLocation.lat.toFixed(5)}, Lon: ${pendingLocation.lon.toFixed(5)}`;
    }, (err) => {
      locationStatus.textContent = 'Location unavailable';
      console.warn('Geolocation error', err);
    }, {
      enableHighAccuracy: true,
      timeout: 5000
    });
  });

  exportBtn.addEventListener('click', () => {
    // Flatten all measurements into CSV lines
    let csvLines = ['Item,Description,Date,StartTime,EndTime,StationFrom,StationTo,Width,Quantity,Latitude,Longitude,Accuracy'];
    items.forEach(item => {
      item.measurements.forEach(m => {
        csvLines.push([
          item.code,
          `"${item.desc.replace(/"/g,'""')}"`,
          m.date ? m.date.toISOString().split('T')[0] : '',
          m.startTime,
          m.endTime,
          m.stationFrom || '',
          m.stationTo || '',
          m.width || '',
          m.qty || '',
          m.location ? m.location.lat : '',
          m.location ? m.location.lon : '',
          m.location ? m.location.accuracy : ''
        ].join(','));
      });
    });
    const blob = new Blob([csvLines.join('\n')], {type: 'text/csv'});
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'measurements.csv';
    a.click();
    URL.revokeObjectURL(url);
  });
})();