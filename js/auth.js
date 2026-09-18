async function initMsal() {
      if (typeof msal === 'undefined') {
        console.warn('MSAL.js aún no está cargado.');
        updateUserUI();
        return;
      }
      try {
        if (!msalInstance) {
          msalInstance = new msal.PublicClientApplication(msalConfig);
          await msalInstance.initialize();
        }
        const accounts = msalInstance.getAllAccounts();
        if (accounts.length > 0) {
          currentUser = accounts[0];
          // Cargar datos sincronizados desde SharePoint en segundo plano
          setTimeout(() => {
            if (typeof loadDataFromSharePoint === 'function') {
              loadDataFromSharePoint(true);
            }
          }, 300);
        }
      } catch (err) {
        console.error('Error al inicializar MSAL:', err);
      }
      updateUserUI();
    }

    async function signIn() {
      if (window.location.protocol === 'file:') {
        alert(
          '⚠️ Aviso para inicio de sesión corporativo:\n\n' +
          'Microsoft Entra ID (Azure AD) requiere que este archivo se abra a través de un servidor local (por ejemplo con Live Server en VS Code: http://localhost:5500) o un servidor web institucional.\n\n' +
          'Si la ventana de Microsoft muestra "URL de redirección no válida", abre el archivo mediante http://localhost.'
        );
      }

      if (typeof msal === 'undefined') {
        alert('La librería de autenticación de Microsoft no está disponible. Revisa tu conexión a internet.');
        return;
      }

      try {
        if (!msalInstance) {
          msalInstance = new msal.PublicClientApplication(msalConfig);
          await msalInstance.initialize();
        }
        const loginResponse = await msalInstance.loginPopup({
          ...loginRequest,
          prompt: "select_account"
        });
        currentUser = loginResponse.account;
        updateUserUI();
        showToast(`Conectado como ${currentUser.name.split(' ')[0]} 👋`);

        // Descargar automáticamente los últimos datos de SharePoint
        if (typeof loadDataFromSharePoint === 'function') {
          await loadDataFromSharePoint(false);
        }
      } catch (error) {
        console.error('Error durante signIn:', error);
        if (error.errorCode !== 'user_cancelled') {
          alert('No se pudo iniciar sesión con Microsoft: ' + (error.errorMessage || error.message));
        }
      }
    }

    async function signOut() {
      if (!confirm('¿Cerrar la sesión de Microsoft 365?')) return;
      try {
        if (msalInstance && currentUser) {
          await msalInstance.logoutPopup({
            account: currentUser,
            mainWindowRedirectUri: window.location.origin + window.location.pathname
          });
        }
      } catch (e) {
        console.warn('Advertencia en logoutPopup:', e);
      }
      currentUser = null;
      spCachedSiteId = null;
      spCachedDriveId = null;
      updateUserUI();
      showToast('Sesión cerrada 🔒');
    }

    async function getToken() {
      if (!msalInstance) {
        msalInstance = new msal.PublicClientApplication(msalConfig);
        await msalInstance.initialize();
      }
      const account = currentUser || msalInstance.getAllAccounts()[0];
      if (!account) {
        throw new Error("No hay usuario autenticado en Microsoft 365.");
      }

      const silentRequest = {
        scopes: ["User.Read", "Sites.ReadWrite.All", "Files.ReadWrite.All"],
        account: account
      };

      try {
        const response = await msalInstance.acquireTokenSilent(silentRequest);
        return response.accessToken;
      } catch (error) {
        console.warn('Token silencioso no disponible, solicitando popup...', error);
        const response = await msalInstance.acquireTokenPopup(silentRequest);
        return response.accessToken;
      }
    }

    function updateUserUI() {
      const loginBtn = document.getElementById('btn-ms-login');
      const profilePill = document.getElementById('user-profile-pill');
      const avatarEl = document.getElementById('user-avatar');
      const nameEl = document.getElementById('user-display-name');
      const syncBtn = document.getElementById('btn-sync-sp');

      if (currentUser) {
        if (loginBtn) loginBtn.style.display = 'none';
        if (profilePill) profilePill.style.display = 'inline-flex';
        if (syncBtn) syncBtn.style.display = 'inline-flex';

        const fullName = currentUser.name || currentUser.username || 'Usuario';
        if (nameEl) nameEl.textContent = fullName;

        if (avatarEl) {
          const parts = fullName.trim().split(' ');
          const initials = parts.length > 1 ? (parts[0][0] + parts[1][0]).toUpperCase() : parts[0].slice(0, 2).toUpperCase();
          avatarEl.textContent = initials;
        }
      } else {
        if (loginBtn) loginBtn.style.display = 'inline-flex';
        if (profilePill) profilePill.style.display = 'none';
        if (syncBtn) syncBtn.style.display = 'none';
      }

      updateMaintModalSpNotice();
    }

    function updateMaintModalSpNotice() {
      const noticeEl = document.getElementById('modal-sp-notice');
      if (!noticeEl) return;
      if (currentUser) {
        noticeEl.className = 'modal-sp-notice connected';
        noticeEl.innerHTML = `
          <span>🟢 <strong>Conectado a SharePoint:</strong> Las fotos se subirán a la biblioteca <em>GESTIONDELCAMBIO</em>.</span>
        `;
      } else {
        noticeEl.className = 'modal-sp-notice disconnected';
        noticeEl.innerHTML = `
          <span>⚠️ <strong>Sin sesión corporativa:</strong> <a href="javascript:void(0)" onclick="signIn()" style="color:var(--verde-palma);font-weight:700;text-decoration:underline;">Inicia sesión con Microsoft</a> para guardar fotos en SharePoint.</span>
        `;
      }
    }

    // ═══════════════════════════════════════════
    // SHAREPOINT GRAPH API FUNCTIONS
    // ═══════════════════════════════════════════
