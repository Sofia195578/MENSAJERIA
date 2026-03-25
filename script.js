    const fileInput = document.getElementById('file');
    const countryInput = document.getElementById('country');
    const msgInput = document.getElementById('msg');
    const generateBtn = document.getElementById('generate');
    const previewTbl = document.getElementById('previewTbl');
    const tbody = previewTbl.querySelector('tbody');
    const status = document.getElementById('status');
    const placeholdersArea = document.getElementById('placeholdersArea');
    const placeholdersList = document.getElementById('placeholdersList');
    const openNextBtn = document.getElementById('openNext');

    let rowsData = []; 
    let headers = []; 
    let headerKeys = [];
    let currentIndex = 0;

    function normalizeKey(s) {
      if (s === undefined || s === null) return '';
      return String(s).toLowerCase().replace(/[^a-z0-9]/g, '');
    }

    function normalizePhone(raw, country) {
      if (raw === null || raw === undefined) return '';
      let s = String(raw).trim();
      s = s.replace(/[^\d]/g, '');
      if (s.length === 0) return '';
      s = s.replace(/^0+/, '');
      if (s.startsWith(country)) return s;
      return country + s;
    }

    function makeLink(phone, message) {
      return 'https://web.whatsapp.com/send?phone=' + phone + '&text=' + encodeURIComponent(message);
    }

    function showPlaceholders() {
      placeholdersList.innerHTML = '';
      if (!headerKeys.length) {
        placeholdersArea.style.display = 'none';
        return;
      }
      placeholdersArea.style.display = '';
      headerKeys.forEach((key, i) => {
        const display = '{' + key + '}';
        const chip = document.createElement('span');
        chip.className = 'chip';
        chip.textContent = display;
        placeholdersList.appendChild(chip);
      });
    }

    function buildMessageFromTemplate(template, valuesByKey) {
      if (!template) template = '';
      // reemplazar placeholders {key}
      let result = template.replace(/\{([^}]+)\}/g, (m, p) => {
        const k = normalizeKey(p);
        if (k && valuesByKey.hasOwnProperty(k)) {
          return String(valuesByKey[k] || '');
        }
        // si no existe el placeholder, mantenerlo para que el usuario vea el error
        return m;
      });
      return result;
    }

    function renderTable() {
      tbody.innerHTML = '';
      if (!rowsData.length) { previewTbl.style.display = 'none'; status.textContent = 'No hay filas procesadas.'; return; }
      previewTbl.style.display = '';
      rowsData.forEach((r, i) => {
        const tr = document.createElement('tr');
        tr.innerHTML = `<td>${i+1}</td>
                        <td>${r.phone}</td>
                        <td>${escapeHtml(r.rawName || '')}</td>
                        <td>${escapeHtml(r.message)}</td>
                        <td class="row-actions"><a href="${r.link}" target="_blank">Abrir chat</a></td>`;
        tbody.appendChild(tr);
      });
      status.textContent = `Filas procesadas: ${rowsData.length}. Usa "Abrir siguiente" para avanzar.`;
    }

    function escapeHtml(s) {
      return String(s || '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
    }

    function processRows(rawRows) {
      const country = (countryInput.value || '').replace(/\D/g, '');
      if (!country) { alert('Introduce un código de país válido'); return; }
      const template = msgInput.value || '';

      headers = [];
      headerKeys = [];

      // siempre usamos la primera fila como encabezado
      let dataRows = rawRows;
      if (rawRows.length > 0) {
        headers = rawRows[0].map(h => String(h || '').trim());
        headerKeys = headers.map(h => normalizeKey(h));
        dataRows = rawRows.slice(1);
      }

      // construir rowsData
      rowsData = [];
      for (let i = 0; i < dataRows.length; i++) {
        const row = dataRows[i] || [];
        const rawPhone = row[0];
        const phone = normalizePhone(rawPhone, country);
        if (!phone) continue;
        if (phone.length <= country.length) continue;
        // construir map valuesByKey
        const valuesByKey = {};
        for (let c = 0; c < headers.length; c++) {
          const rawVal = row[c] !== undefined ? row[c] : '';
          const key = headerKeys[c] || normalizeKey(headers[c] || ('col' + (c+1)));
          valuesByKey[key] = rawVal;
        }
        // obtener rawName para mostrar (tratamos de tomar la columna llamada nombre o la segunda columna si existe)
        let rawName = '';
        if (valuesByKey['nombre']) rawName = valuesByKey['nombre'];
        else if (valuesByKey['name']) rawName = valuesByKey['name'];
        else if (row[1] !== undefined) rawName = row[1];
        const message = buildMessageFromTemplate(template, valuesByKey);
        const link = makeLink(phone, message);
        rowsData.push({phone, rawRow: row, rawName: String(rawName || '').trim(), valuesByKey, message, link});
      }

      // mostrar placeholders detectados
      showPlaceholders();
      currentIndex = 0;
      renderTable();
    }

    generateBtn.addEventListener('click', () => {
      const f = fileInput.files[0];
      if (!f) { alert('Selecciona un archivo .xlsx o .csv'); return; }
      status.textContent = 'Leyendo archivo...';
      const reader = new FileReader();
      reader.onload = (e) => {
        const data = e.target.result;
        let workbook;
        try {
          workbook = XLSX.read(data, {type:'array'});
        } catch(err) {
          status.textContent = 'Error leyendo archivo: ' + err;
          return;
        }
        const firstSheet = workbook.SheetNames[0];
        const sheet = workbook.Sheets[firstSheet];
        const rows = XLSX.utils.sheet_to_json(sheet, {header:1, defval:''});
        processRows(rows);
      };
      reader.readAsArrayBuffer(f);
    });

    // actualizar mensajes al cambiar plantilla si ya hay rowsData
    msgInput.addEventListener('input', () => {
      if (!rowsData.length) return;
      const template = msgInput.value || '';
      rowsData = rowsData.map(r => {
        const message = buildMessageFromTemplate(template, r.valuesByKey);
        return {...r, message, link: makeLink(r.phone, message)};
      });
      renderTable();
    });

    openNextBtn.addEventListener('click', () => {
      if (!rowsData.length) { alert('Genera la vista previa primero'); return; }
      if (currentIndex >= rowsData.length) { alert('No hay más enlaces'); return; }
      window.open(rowsData[currentIndex].link, '_blank');
      currentIndex++;
      status.textContent = `Abierto ${currentIndex}/${rowsData.length}`;
    });
