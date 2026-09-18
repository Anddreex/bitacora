function showToast(msg) {
      const toast = document.getElementById('toast');
      toast.textContent = msg;
      toast.classList.add('show');
      setTimeout(() => toast.classList.remove('show'), 2500);
    }

    function formatDate(dateStr) {
      if (!dateStr) return '';
      const parts = dateStr.split('-');
      if (parts.length === 3) return `${parts[2]}/${parts[1]}/${parts[0]}`;
      return dateStr;
    }

    function getInitials(name) {
      const parts = name.split(' ').filter(p => p.length > 2);
      if (parts.length >= 2) return (parts[0][0] + parts[parts.length-1][0]).toUpperCase();
      return name.substring(0,2).toUpperCase();
    }

    function getScannerClass(escaner) {
      const e = escaner.toLowerCase();
      if (e.includes('730')) return 'ds730n';
      if (e.includes('790')) return 'ds790wn';
      if (e.includes('530')) return 'ds530';
      if (e.includes('770')) return 'ds770ii';
      return 'ds730n';
    }

    function getScannerTag(escaner) {
      const e = escaner.toLowerCase();
      if (e.includes('730')) return 'DS-730N';
      if (e.includes('790')) return 'DS-790WN';
      if (e.includes('530')) return 'DS-530';
      if (e.includes('770')) return 'DS-770 II';
      return escaner;
    }

    function getScannerIdFromName(name) {
      const n = name.toLowerCase();
      if (n.includes('730')) return 'ds730n';
      if (n.includes('790')) return 'ds790wn';
      if (n.includes('530')) return 'ds530';
      if (n.includes('770')) return 'ds770ii';
      return 'ds730n';
    }

    function getDateRange(actividades) {
      if (!actividades || actividades.length === 0) return '';
      const fechas = actividades.map(a => a.fecha).filter(f => f);
      if (fechas.length === 0) return '';
      fechas.sort();
      const primera = formatDate(fechas[0]);
      const ultima = formatDate(fechas[fechas.length - 1]);
      return primera === ultima ? primera : `${primera} → ${ultima}`;
    }

    // ═══════════════════════════════════════════
    // NAVEGACIÓN ENTRE PÁGINAS
    // ═══════════════════════════════════════════
    function showPage(page) {
      document.querySelectorAll('.page').forEach(p => p.classList.remove('active'));
      document.getElementById('page-' + page).classList.add('active');
      document.querySelectorAll('.nav-tab').forEach(t => t.classList.remove('active'));
      document.querySelector(`.nav-tab[data-page="${page}"]`).classList.add('active');

      document.getElementById('header-actions-soporte').style.display = page === 'soporte' ? 'flex' : 'none';
      document.getElementById('header-actions-mantenimientos').style.display = page === 'mantenimientos' ? 'flex' : 'none';

      if (page === 'mantenimientos') {
        renderMantenimientos(currentMaintScanner);
      }
    }

    // ═══════════════════════════════════════════
    // INICIALIZACIÓN DE LA APLICACIÓN
    // ═══════════════════════════════════════════
    loadFromStorage();
    loadMantenimientos();
    updateStats();
    renderCards('all');

    // Inicializar autenticación Microsoft
    window.addEventListener('load', () => {
      initMsal();
    });
