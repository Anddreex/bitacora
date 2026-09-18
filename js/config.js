// ═══════════════════════════════════════════
    // CONSTANTES & DATOS
    // ═══════════════════════════════════════════
    const LS_KEY = 'bitacora_soporte_data';
    const LS_NEXT_ID = 'bitacora_soporte_nextId';
    const LS_MAINT_KEY = 'bitacora_mantenimiento_data';
    const LS_MAINT_NEXT_ID = 'bitacora_mantenimiento_nextId';

    // ═══════════════════════════════════════════
    // AZURE AD & SHAREPOINT (MSAL + GRAPH API)
    // ═══════════════════════════════════════════
    const MSAL_CLIENT_ID = "ab85965d-223e-4ff7-b302-d9902593c784";
    const MSAL_TENANT_ID = "475c298a-c9c9-4796-9911-0b3bbebfea6d";
    const MSAL_AUTHORITY = `https://login.microsoftonline.com/${MSAL_TENANT_ID}`;
    const SP_SITE_URL = "agrowebsas.sharepoint.com:/sites/GESTIONDOCUMENTALGRUPOASM";
    const SP_LIBRARY_NAME = "GESTIONDELCAMBIO";
    const SP_DATA_FOLDER = "Datos_Bitacora";
    const SP_SOPORTE_FILE = "bitacora_soporte.json";
    const SP_MAINT_FILE = "bitacora_mantenimientos.json";

    const msalConfig = {
      auth: {
        clientId: MSAL_CLIENT_ID,
        authority: MSAL_AUTHORITY,
        redirectUri: window.location.origin + window.location.pathname,
      },
      cache: {
        cacheLocation: "sessionStorage",
        storeAuthStateInCookie: false,
      }
    };

    const loginRequest = {
      scopes: ["User.Read", "Sites.ReadWrite.All", "Files.ReadWrite.All"]
    };

    let msalInstance = null;
    let currentUser = null;
    let spCachedSiteId = null;
    let spCachedDriveId = null;
    const spBlobCache = new Map();

const scannerInfo = {
      ds730n: { name: 'Epson DS-730N', color: 'var(--verde-palma)' },
      ds790wn: { name: 'Epson DS-790WN', color: 'var(--naranja)' },
      ds530: { name: 'Epson DS-530', color: 'var(--azul)' },
      ds770ii: { name: 'Epson DS-770 II', color: 'var(--rojo)' }
    };

    let data = [];
    let nextId = 20;
    let currentFilter = 'all';

    let mantenimientos = [];
    let maintNextId = 1;
    let currentMaintScanner = 'all';
    let maintImageQueue = [];

    // ═══════════════════════════════════════════
    // UTILIDADES
    // ═══════════════════════════════════════════
