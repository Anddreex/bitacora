async function getSharePointSiteAndDrive(token) {
      if (spCachedSiteId && spCachedDriveId) {
        return { siteId: spCachedSiteId, driveId: spCachedDriveId };
      }

      // 1. Obtener ID del sitio
      if (!spCachedSiteId) {
        const siteEndpoint = `https://graph.microsoft.com/v1.0/sites/${SP_SITE_URL}`;
        const siteRes = await fetch(siteEndpoint, {
          headers: { Authorization: `Bearer ${token}` }
        });
        if (!siteRes.ok) {
          const errBody = await siteRes.text();
          throw new Error(`Error al acceder al sitio de SharePoint (${siteRes.status}): ${errBody}`);
        }
        const siteData = await siteRes.json();
        spCachedSiteId = siteData.id;
      }

      // 2. Obtener lista de bibliotecas (drives)
      if (!spCachedDriveId) {
        const drivesEndpoint = `https://graph.microsoft.com/v1.0/sites/${spCachedSiteId}/drives`;
        const drivesRes = await fetch(drivesEndpoint, {
          headers: { Authorization: `Bearer ${token}` }
        });
        if (!drivesRes.ok) {
          const errBody = await drivesRes.text();
          throw new Error(`Error al obtener bibliotecas (${drivesRes.status}): ${errBody}`);
        }
        const drivesData = await drivesRes.json();
        const drives = drivesData.value || [];

        let targetDrive = drives.find(d => 
          (d.name && d.name.toLowerCase() === SP_LIBRARY_NAME.toLowerCase()) ||
          (d.webUrl && d.webUrl.toLowerCase().includes(SP_LIBRARY_NAME.toLowerCase()))
        );

        if (!targetDrive) {
          // Búsqueda aproximada
          targetDrive = drives.find(d => 
            d.name && d.name.toLowerCase().includes('gestion') && d.name.toLowerCase().includes('cambio')
          );
        }

        if (!targetDrive) {
          const availableNames = drives.map(d => d.name).join(', ');
          console.warn(`Biblioteca "${SP_LIBRARY_NAME}" no encontrada directamente. Bibliotecas disponibles: ${availableNames}`);
          targetDrive = drives[0]; // fallback primera biblioteca
          if (!targetDrive) {
            throw new Error(`No se encontraron bibliotecas en el sitio. Disponibles: ${availableNames}`);
          }
        }

        spCachedDriveId = targetDrive.id;
        console.log(`SharePoint listo: Sitio "${spCachedSiteId}", Biblioteca "${targetDrive.name}" (${spCachedDriveId})`);
      }

      return { siteId: spCachedSiteId, driveId: spCachedDriveId };
    }

    async function uploadMaintenanceImageToSharePoint(file, scanner) {
      const token = await getToken();
      const { siteId, driveId } = await getSharePointSiteAndDrive(token);

      const optimizedBlob = await optimizeImageForUpload(file);
      const scannerClean = (scanner || 'general').replace(/[^a-zA-Z0-9_-]/g, '_');
      const now = new Date();
      const yearMonth = now.toISOString().slice(0, 7);
      const dateStr = now.toISOString().split('T')[0];
      const timeStr = now.toTimeString().split(' ')[0].replace(/:/g, '-');
      const cleanFileName = (file.name || 'foto.jpg').replace(/[^a-zA-Z0-9._-]/g, '_');
      const finalFileName = `${dateStr}_${timeStr}_${cleanFileName}`;

      const f1 = encodeURIComponent('Mantenimientos_Escaneres');
      const f2 = encodeURIComponent(scannerClean);
      const f3 = encodeURIComponent(yearMonth);
      const fn = encodeURIComponent(finalFileName);

      const uploadUrl = `https://graph.microsoft.com/v1.0/sites/${siteId}/drives/${driveId}/root:/${f1}/${f2}/${f3}/${fn}:/content`;

      const uploadRes = await fetch(uploadUrl, {
        method: 'PUT',
        headers: {
          'Authorization': `Bearer ${token}`,
          'Content-Type': file.type || 'image/jpeg'
        },
        body: optimizedBlob
      });

      if (!uploadRes.ok) {
        const errText = await uploadRes.text();
        throw new Error(`Fallo al subir archivo a SharePoint (${uploadRes.status}): ${errText}`);
      }

      const spItem = await uploadRes.json();

      // Generar link organizacional de visualización
      let orgViewUrl = spItem.webUrl;
      try {
        const linkRes = await fetch(`https://graph.microsoft.com/v1.0/sites/${siteId}/drives/${driveId}/items/${spItem.id}/createLink`, {
          method: 'POST',
          headers: {
            'Authorization': `Bearer ${token}`,
            'Content-Type': 'application/json'
          },
          body: JSON.stringify({ type: 'view', scope: 'organization' })
        });
        if (linkRes.ok) {
          const linkJson = await linkRes.json();
          if (linkJson.link && linkJson.link.webUrl) {
            orgViewUrl = linkJson.link.webUrl;
          }
        }
      } catch (e) {
        console.warn('Aviso: no se pudo crear enlace organizacional, usando webUrl directa:', e);
      }

      const downloadUrl = spItem['@microsoft.graph.downloadUrl'] || orgViewUrl || spItem.webUrl;

      if (optimizedBlob) {
        const localBlobUrl = URL.createObjectURL(optimizedBlob);
        spBlobCache.set(spItem.id, localBlobUrl);
      }

      return {
        id: spItem.id,
        name: spItem.name,
        webUrl: orgViewUrl || spItem.webUrl,
        downloadUrl: downloadUrl,
        siteId: siteId,
        driveId: driveId,
        source: 'sharepoint'
      };
    }

    async function handleSpImageError(imgEl, spId, siteId, driveId) {
      if (!spId || !currentUser) return;
      if (imgEl.dataset.spRefreshed) return;
      imgEl.dataset.spRefreshed = 'true';

      try {
        const token = await getToken();
        const sid = siteId || spCachedSiteId;
        const did = driveId || spCachedDriveId;
        if (!sid || !did) return;

        const contentRes = await fetch(`https://graph.microsoft.com/v1.0/sites/${sid}/drives/${did}/items/${spId}/content`, {
          headers: { Authorization: `Bearer ${token}` }
        });
        if (contentRes.ok) {
          const blob = await contentRes.blob();
          const objUrl = URL.createObjectURL(blob);
          spBlobCache.set(spId, objUrl);
          imgEl.src = objUrl;
        }
      } catch (err) {
        console.warn('No se pudo recargar imagen de SharePoint:', err);
      }
    }

    function optimizeImageForUpload(file) {
      return new Promise((resolve) => {
        if (!file.type.startsWith('image/') || file.size < 1.5 * 1024 * 1024) {
          resolve(file);
          return;
        }
        const img = new Image();
        const url = URL.createObjectURL(file);
        img.onload = () => {
          URL.revokeObjectURL(url);
          const maxDim = 1920;
          let width = img.width;
          let height = img.height;
          if (width > maxDim || height > maxDim) {
            if (width > height) {
              height = Math.round((height * maxDim) / width);
              width = maxDim;
            } else {
              width = Math.round((width * maxDim) / height);
              height = maxDim;
            }
          }
          const canvas = document.createElement('canvas');
          canvas.width = width;
          canvas.height = height;
          const ctx = canvas.getContext('2d');
          ctx.drawImage(img, 0, 0, width, height);
          canvas.toBlob((blob) => {
            resolve(blob || file);
          }, 'image/jpeg', 0.85);
        };
        img.onerror = () => {
          URL.revokeObjectURL(url);
          resolve(file);
        };
        img.src = url;
      });
    }

    function fileToBase64Optimized(file) {
      return new Promise((resolve) => {
        const img = new Image();
        const url = URL.createObjectURL(file);
        img.onload = () => {
          URL.revokeObjectURL(url);
          const maxDim = 1000;
          let width = img.width;
          let height = img.height;
          if (width > maxDim || height > maxDim) {
            if (width > height) {
              height = Math.round((height * maxDim) / width);
              width = maxDim;
            } else {
              width = Math.round((width * maxDim) / height);
              height = maxDim;
            }
          }
          const canvas = document.createElement('canvas');
          canvas.width = width;
          canvas.height = height;
          const ctx = canvas.getContext('2d');
          ctx.drawImage(img, 0, 0, width, height);
          resolve(canvas.toDataURL('image/jpeg', 0.7));
        };
        img.onerror = () => {
          URL.revokeObjectURL(url);
          const reader = new FileReader();
          reader.onload = (e) => resolve(e.target.result);
          reader.readAsDataURL(file);
        };
        img.src = url;
      });
    }

    // ═══════════════════════════════════════════
    // SINCRONIZACIÓN DE DATOS (JSON) EN SHAREPOINT
    // ═══════════════════════════════════════════

    let isSyncing = false;
    let syncDebounceTimer = null;

    function setSyncStatus(status, text) {
      const syncBtn = document.getElementById('btn-sync-sp');
      const syncStatusEl = document.getElementById('sp-sync-text');
      if (!syncBtn || !syncStatusEl) return;

      syncBtn.className = 'btn-sync-sp ' + status;
      syncStatusEl.textContent = text;
    }

    async function uploadJsonToSharePoint(filename, jsonContent) {
      const token = await getToken();
      const { siteId, driveId } = await getSharePointSiteAndDrive(token);

      const f1 = encodeURIComponent(SP_DATA_FOLDER);
      const fn = encodeURIComponent(filename);
      const uploadUrl = `https://graph.microsoft.com/v1.0/sites/${siteId}/drives/${driveId}/root:/${f1}/${fn}:/content`;

      const blob = new Blob([JSON.stringify(jsonContent, null, 2)], { type: 'application/json' });

      const res = await fetch(uploadUrl, {
        method: 'PUT',
        headers: {
          'Authorization': `Bearer ${token}`,
          'Content-Type': 'application/json'
        },
        body: blob
      });

      if (!res.ok) {
        const errText = await res.text();
        throw new Error(`Error subiendo ${filename} a SharePoint (${res.status}): ${errText}`);
      }

      return await res.json();
    }

    async function downloadJsonFromSharePoint(filename) {
      const token = await getToken();
      const { siteId, driveId } = await getSharePointSiteAndDrive(token);

      const f1 = encodeURIComponent(SP_DATA_FOLDER);
      const fn = encodeURIComponent(filename);
      const fileUrl = `https://graph.microsoft.com/v1.0/sites/${siteId}/drives/${driveId}/root:/${f1}/${fn}:/content`;

      const res = await fetch(fileUrl, {
        headers: { 'Authorization': `Bearer ${token}` }
      });

      if (res.status === 404) {
        return null; // Aún no existe el archivo en SharePoint
      }

      if (!res.ok) {
        const errText = await res.text();
        throw new Error(`Error descargando ${filename} de SharePoint (${res.status}): ${errText}`);
      }

      return await res.json();
    }

    // Guarda los datos locales (soporte y mantenimientos) en SharePoint
    async function syncDataToSharePoint(silent = false) {
      if (!currentUser) return;
      if (isSyncing) return;

      isSyncing = true;
      setSyncStatus('syncing', 'Guardando en SharePoint...');

      try {
        await Promise.all([
          uploadJsonToSharePoint(SP_SOPORTE_FILE, {
            version: 1,
            updatedAt: new Date().toISOString(),
            updatedBy: currentUser.name || currentUser.username,
            data: data,
            nextId: nextId
          }),
          uploadJsonToSharePoint(SP_MAINT_FILE, {
            version: 1,
            updatedAt: new Date().toISOString(),
            updatedBy: currentUser.name || currentUser.username,
            mantenimientos: mantenimientos,
            maintNextId: maintNextId
          })
        ]);

        const timeStr = new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
        setSyncStatus('synced', `Sincronizado ${timeStr}`);
        if (!silent) {
          showToast('☁️ Datos respaldados en SharePoint');
        }
      } catch (err) {
        console.error('Error al sincronizar con SharePoint:', err);
        setSyncStatus('error', 'Error al sincronizar');
        if (!silent) {
          showToast('⚠️ Error al respaldar en SharePoint');
        }
      } finally {
        isSyncing = false;
      }
    }

    // Descarga los datos de SharePoint y actualiza la aplicación
    async function loadDataFromSharePoint(silent = false) {
      if (!currentUser) return;

      setSyncStatus('syncing', 'Descargando datos...');
      try {
        const [soportePayload, maintPayload] = await Promise.all([
          downloadJsonFromSharePoint(SP_SOPORTE_FILE),
          downloadJsonFromSharePoint(SP_MAINT_FILE)
        ]);

        let loadedSomething = false;

        if (soportePayload && Array.isArray(soportePayload.data) && soportePayload.data.length > 0) {
          data = soportePayload.data;
          nextId = soportePayload.nextId || (Math.max(...data.map(d => d.id), 0) + 1);
          localStorage.setItem(LS_KEY, JSON.stringify(data));
          localStorage.setItem(LS_NEXT_ID, String(nextId));
          updateStats();
          renderCards(currentFilter);
          loadedSomething = true;
        }

        if (maintPayload && Array.isArray(maintPayload.mantenimientos)) {
          mantenimientos = maintPayload.mantenimientos;
          maintNextId = maintPayload.maintNextId || (Math.max(...mantenimientos.map(m => m.id), 0) + 1);
          localStorage.setItem(LS_MAINT_KEY, JSON.stringify(mantenimientos));
          localStorage.setItem(LS_MAINT_NEXT_ID, String(maintNextId));
          if (typeof renderMantenimientos === 'function') {
            renderMantenimientos(currentMaintScanner);
          }
          loadedSomething = true;
        }

        const timeStr = new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
        setSyncStatus('synced', `Sincronizado ${timeStr}`);

        if (loadedSomething) {
          if (!silent) showToast('☁️ Datos cargados desde SharePoint');
        } else {
          // Si no existían aún archivos en SharePoint, subimos los que tenemos actualmente
          await syncDataToSharePoint(true);
        }
      } catch (err) {
        console.error('Error cargando datos de SharePoint:', err);
        setSyncStatus('error', 'Error de conexión');
      }
    }

    // Llama a syncDataToSharePoint de manera retardada (debounce) para no saturar con muchas ediciones
    function queueAutoSync() {
      if (!currentUser) return;
      setSyncStatus('pending', 'Cambios pendientes...');
      if (syncDebounceTimer) clearTimeout(syncDebounceTimer);
      syncDebounceTimer = setTimeout(() => {
        syncDataToSharePoint(true);
      }, 2000);
    }

