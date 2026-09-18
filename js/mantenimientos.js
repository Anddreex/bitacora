function loadMantenimientos() {
      try {
        const saved = localStorage.getItem(LS_MAINT_KEY);
        const savedNext = localStorage.getItem(LS_MAINT_NEXT_ID);
        if (saved) {
          mantenimientos = JSON.parse(saved);
          maintNextId = savedNext ? parseInt(savedNext, 10) : 1;
        } else {
          mantenimientos = [];
          maintNextId = 1;
        }
      } catch (e) {
        console.error('Error cargando mantenimientos:', e);
        mantenimientos = [];
        maintNextId = 1;
      }
    }

    function persistMantenimientos() {
      try {
        localStorage.setItem(LS_MAINT_KEY, JSON.stringify(mantenimientos));
        localStorage.setItem(LS_MAINT_NEXT_ID, String(maintNextId));
      } catch (e) {
        console.error('Error guardando mantenimientos:', e);
        showToast('⚠️ Error al guardar mantenimiento');
      }
      if (typeof queueAutoSync === 'function') {
        queueAutoSync();
      }
    }

    function exportMaintData() {
      const blob = new Blob([JSON.stringify(mantenimientos, null, 2)], { type: 'application/json' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'bitacora_mantenimientos_' + new Date().toISOString().split('T')[0] + '.json';
      a.click();
      URL.revokeObjectURL(url);
      showToast('Mantenimientos exportados 📥');
    }

    function importMaintData(event) {
      const file = event.target.files[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = function(e) {
        try {
          const imported = JSON.parse(e.target.result);
          if (Array.isArray(imported)) {
            mantenimientos = imported;
            maintNextId = Math.max(...mantenimientos.map(m => m.id), 0) + 1;
            persistMantenimientos();
            renderMantenimientos(currentMaintScanner);
            showToast('Mantenimientos importados ✅');
            if (typeof syncDataToSharePoint === 'function' && currentUser) {
              syncDataToSharePoint();
            }
          } else {
            alert('Formato incorrecto.');
          }
        } catch (err) { alert('Error: ' + err.message); }
        event.target.value = '';
      };
      reader.readAsText(file);
    }

    // ═══════════════════════════════════════════
    // RENDER MANTENIMIENTOS
    // ═══════════════════════════════════════════
    function updateMaintStats() {
      const total = mantenimientos.length;
      const ds730n = mantenimientos.filter(m => m.scanner === 'ds730n').length;
      const ds790wn = mantenimientos.filter(m => m.scanner === 'ds790wn').length;
      const ds530 = mantenimientos.filter(m => m.scanner === 'ds530').length;
      const ds770ii = mantenimientos.filter(m => m.scanner === 'ds770ii').length;

      document.getElementById('maint-spec-total').textContent = `📊 ${total} registros`;
      document.getElementById('maint-count-ds730n').textContent = ds730n;
      document.getElementById('maint-count-ds790wn').textContent = ds790wn;
      document.getElementById('maint-count-ds530').textContent = ds530;
      document.getElementById('maint-count-ds770ii').textContent = ds770ii;
      document.getElementById('maint-badge-ds730n').textContent = `${ds730n} registros`;
      document.getElementById('maint-badge-ds790wn').textContent = `${ds790wn} registros`;
      document.getElementById('maint-badge-ds530').textContent = `${ds530} registros`;
      document.getElementById('maint-badge-ds770ii').textContent = `${ds770ii} registros`;
    }

    function filterMaintScanner(scannerId) {
      currentMaintScanner = scannerId;
      document.querySelectorAll('#page-mantenimientos .scanner-card').forEach(c => c.classList.remove('active'));
      document.querySelector(`#page-mantenimientos .scanner-card[data-maint-scanner="${scannerId}"]`)?.classList.add('active');
      renderMantenimientos(scannerId);
    }

    function renderMantenimientos(scannerFilter) {
      updateMaintStats();
      const container = document.getElementById('mantenimientos-content');

      let filtered = mantenimientos;
      if (scannerFilter !== 'all') {
        filtered = mantenimientos.filter(m => m.scanner === scannerFilter);
      }

      // Ordenar por fecha descendente
      filtered.sort((a, b) => (b.fecha || '').localeCompare(a.fecha || ''));

      if (filtered.length === 0) {
        const scannerName = scannerFilter === 'all' ? 'ningún escáner' : scannerInfo[scannerFilter]?.name;
        container.innerHTML = `
          <div class="maint-empty">
            <h3>🔧 Sin registros</h3>
            <p>No hay mantenimientos registrados para ${scannerName}.<br>Haz clic en "➕ Nuevo mantenimiento" para agregar uno.</p>
          </div>
        `;
        return;
      }

      const html = filtered.map(m => {
        const info = scannerInfo[m.scanner] || scannerInfo.ds730n;
        const imgGrid = (m.imagenes || []).map((img, idx) => {
          const isObj = typeof img === 'object' && img !== null;
          const spId = isObj ? (img.id || '') : '';
          const siteId = isObj ? (img.siteId || '') : '';
          const driveId = isObj ? (img.driveId || '') : '';
          const title = isObj ? (img.name || `Foto ${idx+1}`) : `Foto ${idx+1}`;
          const webUrl = isObj ? (img.webUrl || '') : '';
          const src = isObj ? (spBlobCache.get(spId) || img.downloadUrl || img.webUrl || '') : img;

          const safeSrc = (src || '').replace(/'/g, "\\'");
          const safeWebUrl = (webUrl || '').replace(/'/g, "\\'");
          const safeTitle = (title || '').replace(/'/g, "\\'");

          return `
            <div class="maint-img-wrapper">
              <img src="${src}" class="maint-img-thumb" data-sp-id="${spId}" onclick="openLightbox('${safeSrc}', '${safeWebUrl}', '${safeTitle}')" alt="${title}" onerror="handleSpImageError(this, '${spId}', '${siteId}', '${driveId}')">
              ${webUrl ? `<a href="${webUrl}" target="_blank" rel="noopener noreferrer" class="maint-sp-badge" title="Abrir archivo en SharePoint" onclick="event.stopPropagation()">☁️ SharePoint</a>` : ''}
            </div>
          `;
        }).join('');

        return `
          <div class="maint-card tipo-${m.tipo}">
            <div class="maint-header">
              <div class="maint-meta">
                <span class="maint-date">📅 ${formatDate(m.fecha)}</span>
                <span class="maint-badge ${m.tipo}">${m.tipo}</span>
                <span class="maint-scanner-tag ${m.scanner}">${info.name}</span>
              </div>
            </div>
            <div class="maint-tech">👤 ${m.tecnico}</div>
            <div class="maint-desc">${m.descripcion || 'Sin descripción.'}</div>
            ${m.imagenes && m.imagenes.length > 0 ? `
              <div class="maint-images">${imgGrid}</div>
            ` : ''}
            <div class="maint-actions">
              <button class="btn-small danger" onclick="deleteMaintenance(${m.id})">🗑️ Eliminar</button>
            </div>
          </div>
        `;
      }).join('');

      container.innerHTML = `<div class="maint-list">${html}</div>`;
    }

    function deleteMaintenance(id) {
      if (!confirm('¿Eliminar este mantenimiento?')) return;
      mantenimientos = mantenimientos.filter(m => m.id !== id);
      persistMantenimientos();
      renderMantenimientos(currentMaintScanner);
      showToast('Mantenimiento eliminado 🗑️');
    }

    // ═══════════════════════════════════════════
    // IMÁGENES DE MANTENIMIENTO
    // ═══════════════════════════════════════════
    function handleMaintImages(event) {
      const files = Array.from(event.target.files);
      files.forEach(file => {
        if (!file.type.startsWith('image/')) return;
        const previewUrl = URL.createObjectURL(file);
        maintImageQueue.push({
          file: file,
          preview: previewUrl,
          name: file.name
        });
      });
      renderMaintPreviews();
      event.target.value = '';
    }

    function renderMaintPreviews() {
      const grid = document.getElementById('maint-preview-grid');
      grid.innerHTML = maintImageQueue.map((item, idx) => {
        const previewSrc = typeof item === 'string' ? item : (item.preview || item.downloadUrl || item.webUrl);
        const name = (typeof item === 'object' && item.name) ? item.name : `Foto ${idx+1}`;
        return `
          <div class="preview-item" title="${name}">
            <img src="${previewSrc}" alt="${name}">
            <button type="button" class="remove-img" onclick="removeMaintPreview(${idx})">×</button>
          </div>
        `;
      }).join('');
    }

    function removeMaintPreview(idx) {
      maintImageQueue.splice(idx, 1);
      renderMaintPreviews();
    }

    // ═══════════════════════════════════════════
    // MODAL MANTENIMIENTO
    // ═══════════════════════════════════════════
    function openMaintModal() {
      document.getElementById('modal-maint-overlay').classList.add('active');
      document.getElementById('maint-fecha').value = new Date().toISOString().split('T')[0];
      document.getElementById('maint-tecnico').value = currentUser ? (currentUser.name || '') : '';
      document.getElementById('maint-tipo').value = 'preventivo';
      document.getElementById('maint-descripcion').value = '';
      document.getElementById('maint-scanner').value = currentMaintScanner === 'all' ? 'ds730n' : currentMaintScanner;
      maintImageQueue = [];
      renderMaintPreviews();
      updateMaintModalSpNotice();
    }

    function closeMaintModal(e) {
      if (e && e.target !== e.currentTarget) return;
      document.getElementById('modal-maint-overlay').classList.remove('active');
    }

    async function saveNewMaintenance() {
      const scanner = document.getElementById('maint-scanner').value;
      const fecha = document.getElementById('maint-fecha').value;
      const tecnico = document.getElementById('maint-tecnico').value || 'Sin técnico';
      const tipo = document.getElementById('maint-tipo').value;
      const descripcion = document.getElementById('maint-descripcion').value;
      const saveBtn = document.getElementById('btn-save-maint');

      if (!fecha) {
        alert('Por favor ingresa la fecha del mantenimiento.');
        return;
      }

      const filesToUpload = maintImageQueue.filter(item => item && item.file);
      let savedImages = [];

      if (filesToUpload.length > 0) {
        // Verificar sesión de Microsoft
        if (!currentUser) {
          const wantLogin = confirm(
            'Tienes fotos adjuntas para este mantenimiento.\n\n' +
            '¿Deseas iniciar sesión con tu cuenta corporativa de Microsoft ahora para guardarlas directamente en la biblioteca GESTIONDELCAMBIO de SharePoint?'
          );
          if (wantLogin) {
            try {
              await signIn();
            } catch (err) {
              console.error(err);
            }
          }
        }

        if (currentUser) {
          saveBtn.disabled = true;
          saveBtn.textContent = '⏳ Conectando a SharePoint...';
          try {
            for (let i = 0; i < maintImageQueue.length; i++) {
              const item = maintImageQueue[i];
              if (item && item.file) {
                saveBtn.textContent = `⏳ Subiendo foto ${i + 1} de ${maintImageQueue.length} a SharePoint...`;
                showToast(`Subiendo imagen ${i + 1}/${maintImageQueue.length} a SharePoint ☁️`);
                const spItem = await uploadMaintenanceImageToSharePoint(item.file, scanner);
                savedImages.push(spItem);
              } else if (typeof item === 'object') {
                savedImages.push(item);
              } else if (typeof item === 'string') {
                savedImages.push(item);
              }
            }
          } catch (uploadErr) {
            console.error('Error al subir a SharePoint:', uploadErr);
            alert('Error al subir imagen a SharePoint: ' + uploadErr.message);
            saveBtn.disabled = false;
            saveBtn.textContent = '💾 Guardar mantenimiento';
            return;
          } finally {
            saveBtn.disabled = false;
            saveBtn.textContent = '💾 Guardar mantenimiento';
          }
        } else {
          // Fallback sin sesión: comprimir a base64 ligero
          for (const item of maintImageQueue) {
            if (item && item.file) {
              const b64 = await fileToBase64Optimized(item.file);
              savedImages.push(b64);
            } else if (typeof item === 'string') {
              savedImages.push(item);
            }
          }
        }
      } else {
        // Sin archivos nuevos
        for (const item of maintImageQueue) {
          savedImages.push(item);
        }
      }

      const newMaint = {
        id: maintNextId++,
        scanner: scanner,
        fecha: fecha,
        tecnico: tecnico,
        tipo: tipo,
        descripcion: descripcion,
        imagenes: savedImages
      };

      mantenimientos.push(newMaint);
      persistMantenimientos();
      closeMaintModal();
      renderMantenimientos(currentMaintScanner);
      showToast('Mantenimiento guardado con éxito ✅');
    }

    // ═══════════════════════════════════════════
    // LIGHTBOX
    // ═══════════════════════════════════════════
    function openLightbox(src, webUrl, title) {
      const imgEl = document.getElementById('lightbox-img');
      imgEl.src = src;
      const spLinkEl = document.getElementById('lightbox-sp-link');
      if (spLinkEl) {
        if (webUrl) {
          spLinkEl.href = webUrl;
          spLinkEl.style.display = 'inline-flex';
          spLinkEl.textContent = `☁️ Abrir "${title || 'archivo'}" en SharePoint`;
        } else {
          spLinkEl.style.display = 'none';
        }
      }
      document.getElementById('lightbox').classList.add('active');
    }

    function closeLightbox(e) {
      if (e && e.target !== e.currentTarget && e.target.className !== 'lightbox-close') return;
      document.getElementById('lightbox').classList.remove('active');
    }

    // ═══════════════════════════════════════════
    // AZURE AD & MSAL FUNCTIONS
    // ═══════════════════════════════════════════
