function loadFromStorage() {
      try {
        const saved = localStorage.getItem(LS_KEY);
        const savedNext = localStorage.getItem(LS_NEXT_ID);
        if (saved) {
          data = JSON.parse(saved);
          nextId = savedNext ? parseInt(savedNext, 10) : (Math.max(...data.map(d => d.id), 0) + 1);
        } else {
          data = JSON.parse(JSON.stringify(defaultData));
          nextId = 18;
          persist();
        }
      } catch (e) {
        console.error('Error cargando localStorage:', e);
        data = JSON.parse(JSON.stringify(defaultData));
        nextId = 18;
      }
    }

    function persist() {
      try {
        localStorage.setItem(LS_KEY, JSON.stringify(data));
        localStorage.setItem(LS_NEXT_ID, String(nextId));
      } catch (e) {
        console.error('Error guardando en localStorage:', e);
        showToast('⚠️ No se pudo guardar en local');
      }
      if (typeof queueAutoSync === 'function') {
        queueAutoSync();
      }
    }

    function resetData() {
      if (!confirm('¿Volver a los datos originales? Se perderán todos los cambios.')) return;
      data = JSON.parse(JSON.stringify(defaultData));
      nextId = 18;
      persist();
      updateStats();
      renderCards(currentFilter);
      showToast('Datos restaurados 🔄');
    }

    function importData(event) {
      const file = event.target.files[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = function(e) {
        try {
          const imported = JSON.parse(e.target.result);
          if (Array.isArray(imported) && imported.length > 0) {
            data = imported;
            nextId = Math.max(...data.map(d => d.id), 0) + 1;
            persist();
            updateStats();
            renderCards(currentFilter);
            showToast('JSON importado ✅');
            if (typeof syncDataToSharePoint === 'function' && currentUser) {
              syncDataToSharePoint();
            }
          } else {
            alert('El archivo JSON no tiene el formato esperado.');
          }
        } catch (err) { alert('Error: ' + err.message); }
        event.target.value = '';
      };
      reader.readAsText(file);
    }

    function exportData() {
      const blob = new Blob([JSON.stringify(data, null, 2)], { type: 'application/json' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'bitacora_soporte_' + new Date().toISOString().split('T')[0] + '.json';
      a.click();
      URL.revokeObjectURL(url);
      showToast('JSON descargado 📥');
    }

    // ═══════════════════════════════════════════
    // STATS & FILTROS SOPORTE
    // ═══════════════════════════════════════════
    function updateStats() {
      const total = data.length;
      const ds730n = data.filter(d => d.escaner.toLowerCase().includes('730')).length;
      const ds790wn = data.filter(d => d.escaner.toLowerCase().includes('790')).length;
      const ds530 = data.filter(d => d.escaner.toLowerCase().includes('530')).length;
      const ds770ii = data.filter(d => d.escaner.toLowerCase().includes('770')).length;
      const companies = new Set(data.map(d => d.empresa)).size;

      document.getElementById('stat-total').textContent = total;
      document.getElementById('stat-scanner').textContent = 4;
      document.getElementById('stat-companies').textContent = companies;
      document.getElementById('spec-total').textContent = `📊 ${total} soportes registrados`;
      document.getElementById('spec-colabs').textContent = `👥 ${total} colaboradores`;
      document.getElementById('badge-ds730n').textContent = `${ds730n} soportes`;
      document.getElementById('badge-ds790wn').textContent = `${ds790wn} soportes`;
      document.getElementById('badge-ds530').textContent = `${ds530} soportes`;
      document.getElementById('badge-ds770ii').textContent = `${ds770ii} soportes`;
    }

    function filterCards(type) {
      currentFilter = type;
      document.querySelectorAll('.filter-btn').forEach(b => b.classList.remove('active'));
      document.querySelector(`.filter-btn[data-filter="${type}"]`)?.classList.add('active');
      renderCards(type);
    }

    function filterScanner(type) {
      currentFilter = type;
      document.querySelectorAll('#page-soporte .scanner-card').forEach(c => c.classList.remove('active'));
      document.querySelector(`#page-soporte .scanner-card[data-scanner="${type}"]`)?.classList.add('active');

      document.querySelectorAll('.filter-btn').forEach(b => b.classList.remove('active'));
      if (type !== 'all') {
        document.querySelector(`.filter-btn[data-filter="${type}"]`)?.classList.add('active');
      } else {
        document.querySelector('.filter-btn[data-filter="all"]')?.classList.add('active');
      }
      renderCards(type);
    }

    // ═══════════════════════════════════════════
    // RENDER CARDS SOPORTE
    // ═══════════════════════════════════════════
    function renderCards(filter = 'all') {
      const grid = document.getElementById('cards-grid');
      let filtered = data;

      if (filter !== 'all') {
        if (filter === 'ds730n') filtered = data.filter(d => d.escaner.toLowerCase().includes('730'));
        else if (filter === 'ds790wn') filtered = data.filter(d => d.escaner.toLowerCase().includes('790'));
        else if (filter === 'ds530') filtered = data.filter(d => d.escaner.toLowerCase().includes('530'));
        else if (filter === 'ds770ii') filtered = data.filter(d => d.escaner.toLowerCase().includes('770'));
        else if (filter === 'AGROPECUARIA SANTAMARIA S.A.') filtered = data.filter(d => d.empresa.includes('AGROPECUARIA'));
        else if (filter === 'ACEITES CIMARRONES') filtered = data.filter(d => d.empresa.includes('CIMARRONES'));
      }

      if (filtered.length === 0) {
        grid.innerHTML = '<div class="empty-state">No hay soportes para este filtro</div>';
        return;
      }

      grid.innerHTML = filtered.map(item => {
        const sc = getScannerClass(item.escaner);
        const st = getScannerTag(item.escaner);
        const dateRange = getDateRange(item.actividades);

        const actsSorted = [...item.actividades].sort((a, b) => (a.fecha || '').localeCompare(b.fecha || ''));
        const acts = actsSorted.map(a => `
          <div class="activity-item">
            <span class="act-date">${formatDate(a.fecha)}</span>
            <span class="act-text">${a.texto}</span>
          </div>
        `).join('');

        const actsEdit = item.actividades.map((a, i) => `
          <div class="activity-input-row" data-idx="${i}">
            <input type="date" value="${a.fecha || ''}" class="activity-date-edit" data-idx="${i}">
            <input type="text" value="${a.texto}" class="activity-input-edit" data-idx="${i}" placeholder="Descripción">
            <button class="btn-remove-activity" onclick="removeActivityRow(this)">×</button>
          </div>
        `).join('');

        const digEdit = (item.digitalizadas || []).map((d, i) => `
          <div class="dig-input-row" data-didx="${i}">
            <input type="date" value="${d.fecha || ''}" class="dig-date-edit" data-didx="${i}">
            <input type="number" value="${d.cantidad || ''}" class="dig-count-edit" data-didx="${i}" placeholder="Cantidad" min="0">
            <button class="btn-remove-activity" onclick="removeActivityRow(this)">×</button>
          </div>
        `).join('');

        return `
          <div class="person-card ${sc}" data-id="${item.id}">
            <div class="view-mode" id="view-${item.id}">
              <div class="person-header">
                <div class="person-avatar">
                  ${item.imagen ? `<img src="${item.imagen}" alt="" onerror="this.style.display='none'; this.nextElementSibling.style.display='flex';">` : ''}
                  <div class="avatar-placeholder" style="${item.imagen ? 'display:none;' : 'display:flex;'}">${getInitials(item.nombre)}</div>
                </div>
                <div class="person-actions">
                  <button class="btn-icon" onclick="editCard(${item.id})" title="Editar">✏️</button>
                  <button class="btn-icon delete" onclick="deleteCard(${item.id})" title="Eliminar">🗑️</button>
                </div>
              </div>
              <div class="person-name">${item.nombre}</div>
              <div class="person-role">${item.cargo}</div>
              <div class="person-company">🏢 ${item.empresa}</div>
              <div class="activities-list">${acts}</div>
              ${item.digitalizadas && item.digitalizadas.length > 0 ? `
              <div class="digitalizadas-section">
                <div class="digitalizadas-title">📄 Imágenes digitalizadas</div>
                <div class="digitalizadas-list">
                  ${item.digitalizadas.sort((a,b) => (a.fecha||'').localeCompare(b.fecha||'')).map(d => `
                    <div class="digitalizada-item">
                      <span class="dig-date">${formatDate(d.fecha)}</span>
                      <span class="dig-count">${d.cantidad.toLocaleString()} img</span>
                    </div>
                  `).join('')}
                </div>
                <div class="dig-total">Total: ${item.digitalizadas.reduce((sum,d) => sum + (d.cantidad||0), 0).toLocaleString()} imágenes</div>
              </div>
            ` : ''}
            <div class="date-range-tag">
              <span>📅 ${dateRange}</span>
              <span class="scanner-tag ${sc}">${st}</span>
            </div>
          </div>

            <div class="edit-form" id="edit-${item.id}">
              <div class="form-group">
                <label>Nombre</label>
                <input type="text" id="edit-nombre-${item.id}" value="${item.nombre}">
              </div>
              <div class="form-group">
                <label>Escáner</label>
                <select id="edit-escaner-${item.id}">
                  <option value="Epson ds-730N" ${item.escaner.includes('730') ? 'selected' : ''}>Epson DS-730N</option>
                  <option value="Epson ds-790wn" ${item.escaner.includes('790') ? 'selected' : ''}>Epson DS-790WN</option>
                  <option value="Epson ds-530" ${item.escaner.includes('530') ? 'selected' : ''}>Epson DS-530</option>
                  <option value="Epson ds-770ii" ${item.escaner.includes('770') ? 'selected' : ''}>Epson DS-770 II</option>
                </select>
              </div>
              <div class="form-group">
                <label>Empresa</label>
                <input type="text" id="edit-empresa-${item.id}" value="${item.empresa}">
              </div>
              <div class="form-group">
                <label>Cargo</label>
                <input type="text" id="edit-cargo-${item.id}" value="${item.cargo}">
              </div>
              <div class="form-group">
                <label>Actividades (fecha + descripción)</label>
                <div id="edit-activities-${item.id}">
                  ${actsEdit}
                </div>
                <button class="btn-add-activity" onclick="addActivityToEdit(${item.id})" style="width:100%;margin-top:4px;">+ Agregar actividad</button>
              </div>
              <div class="form-group">
                <label>📄 Imágenes digitalizadas (fecha + cantidad)</label>
                <div id="edit-digitalizadas-${item.id}">
                  ${digEdit}
                </div>
                <button class="btn-add-dig" onclick="addDigitalizadaToEdit(${item.id})" style="width:100%;margin-top:4px;">+ Agregar registro de imágenes</button>
              </div>
              <div class="form-group">
                <label>Estado</label>
                <select id="edit-estado-${item.id}">
                  <option value="Completado" ${item.estado === 'Completado' ? 'selected' : ''}>Completado</option>
                  <option value="Pendiente" ${item.estado === 'Pendiente' ? 'selected' : ''}>Pendiente</option>
                  <option value="En progreso" ${item.estado === 'En progreso' ? 'selected' : ''}>En progreso</option>
                </select>
              </div>
              <div class="form-actions">
                <button class="btn-save" onclick="saveEdit(${item.id})">💾 Guardar</button>
                <button class="btn-cancel" onclick="cancelEdit(${item.id})">❌ Cancelar</button>
              </div>
            </div>
          </div>
        `;
      }).join('');
    }

    function editCard(id) {
      document.getElementById(`view-${id}`).classList.add('hidden');
      document.getElementById(`edit-${id}`).classList.add('active');
    }

    function cancelEdit(id) {
      document.getElementById(`view-${id}`).classList.remove('hidden');
      document.getElementById(`edit-${id}`).classList.remove('active');
    }

    function saveEdit(id) {
      const item = data.find(d => d.id === id);
      if (!item) return;

      const actRows = document.querySelectorAll(`#edit-activities-${id} .activity-input-row`);
      const acts = [];
      actRows.forEach(row => {
        const dateInput = row.querySelector('.activity-date-edit');
        const textInput = row.querySelector('.activity-input-edit');
        if (textInput && textInput.value.trim()) {
          acts.push({ fecha: dateInput ? dateInput.value : '', texto: textInput.value.trim() });
        }
      });

      const digRows = document.querySelectorAll(`#edit-digitalizadas-${id} .dig-input-row`);
      const digs = [];
      digRows.forEach(row => {
        const dateInput = row.querySelector('.dig-date-edit');
        const countInput = row.querySelector('.dig-count-edit');
        if (countInput && countInput.value) {
          digs.push({ fecha: dateInput ? dateInput.value : '', cantidad: parseInt(countInput.value) || 0 });
        }
      });

      item.nombre = document.getElementById(`edit-nombre-${id}`).value;
      item.escaner = document.getElementById(`edit-escaner-${id}`).value;
      item.empresa = document.getElementById(`edit-empresa-${id}`).value;
      item.cargo = document.getElementById(`edit-cargo-${id}`).value;
      item.actividades = acts;
      item.digitalizadas = digs;
      item.estado = document.getElementById(`edit-estado-${id}`).value;

      persist();
      updateStats();
      renderCards(currentFilter);
      showToast('Cambios guardados ✅');
    }

    function deleteCard(id) {
      if (!confirm('¿Eliminar este soporte?')) return;
      data = data.filter(d => d.id !== id);
      persist();
      updateStats();
      renderCards(currentFilter);
      showToast('Soporte eliminado 🗑️');
    }

    function addActivityToEdit(id) {
      const container = document.getElementById(`edit-activities-${id}`);
      const div = document.createElement('div');
      div.className = 'activity-input-row';
      div.innerHTML = `
        <input type="date" value="" class="activity-date-edit">
        <input type="text" placeholder="Descripción" class="activity-input-edit">
        <button class="btn-remove-activity" onclick="removeActivityRow(this)">×</button>
      `;
      container.appendChild(div);
    }

    function addDigitalizadaToEdit(id) {
      const container = document.getElementById(`edit-digitalizadas-${id}`);
      const div = document.createElement('div');
      div.className = 'dig-input-row';
      div.innerHTML = `
        <input type="date" value="" class="dig-date-edit">
        <input type="number" placeholder="Cantidad" class="dig-count-edit" min="0">
        <button class="btn-remove-activity" onclick="removeActivityRow(this)">×</button>
      `;
      container.appendChild(div);
    }

    function removeActivityRow(btn) { btn.parentElement.remove(); }

    // ═══════════════════════════════════════════
    // MODALES SOPORTE
    // ═══════════════════════════════════════════
    function openModal() {
      document.getElementById('modal-overlay').classList.add('active');
      document.getElementById('new-nombre').value = '';
      document.getElementById('new-empresa').value = '';
      document.getElementById('new-cargo').value = '';
      document.getElementById('new-estado').value = 'Completado';
      document.getElementById('new-escaner').value = 'Epson ds-730N';
      document.getElementById('new-activities').innerHTML = `
        <div class="activity-input-row">
          <input type="date" class="activity-date" value="">
          <input type="text" placeholder="Descripción" class="activity-input">
          <button class="btn-remove-activity" onclick="removeActivityRow(this)">×</button>
        </div>
      `;
    }

    function closeModal(e) {
      if (e && e.target !== e.currentTarget) return;
      document.getElementById('modal-overlay').classList.remove('active');
    }

    function addActivityInput(containerId) {
      const container = document.getElementById(containerId);
      const div = document.createElement('div');
      div.className = 'activity-input-row';
      div.innerHTML = `
        <input type="date" class="activity-date" value="">
        <input type="text" placeholder="Descripción" class="activity-input">
        <button class="btn-remove-activity" onclick="removeActivityRow(this)">×</button>
      `;
      container.appendChild(div);
    }

    function saveNewSupport() {
      const rows = document.querySelectorAll('#new-activities .activity-input-row');
      const acts = [];
      rows.forEach(row => {
        const dateInput = row.querySelector('.activity-date');
        const textInput = row.querySelector('.activity-input');
        if (textInput && textInput.value.trim()) {
          acts.push({ fecha: dateInput ? dateInput.value : '', texto: textInput.value.trim() });
        }
      });

      const newItem = {
        id: nextId++,
        escaner: document.getElementById('new-escaner').value,
        empresa: document.getElementById('new-empresa').value || 'Sin empresa',
        cargo: document.getElementById('new-cargo').value || 'Sin cargo',
        nombre: document.getElementById('new-nombre').value || 'Sin nombre',
        actividades: acts.length > 0 ? acts : [{fecha: '', texto: 'Sin actividades'}],
        digitalizadas: [],
        estado: document.getElementById('new-estado').value
      };

      data.push(newItem);
      persist();
      updateStats();
      closeModal();
      renderCards(currentFilter);
      showToast('Nuevo soporte guardado ✅');
    }

    // ═══════════════════════════════════════════
    // LOCALSTORAGE — MANTENIMIENTOS
    // ═══════════════════════════════════════════
