# Bitácora de Escáneres — Soporte y Mantenimiento

Aplicación web para registrar y consultar incidencias de soporte técnico y mantenimientos de equipos de digitalización (como Epson DS-730N, DS-790WN, DS-530 y DS-770 II), con sincronización en SharePoint.

## Características

- Registro y seguimiento de **soporte técnico** por escáner.
- Control de **mantenimientos** preventivos y correctivos.
- Autenticación con Microsoft (**MSAL.js**) e integración con **SharePoint**.

## Estructura del proyecto

```text
├── index.html
├── css/
├── Img/
└── js/
    ├── config.js
    ├── defaultData.js
    ├── auth.js
    ├── sharepoint.js
    ├── soporte.js
    ├── mantenimientos.js
    └── app.js
```

## Uso

Abre [index.html](index.html) desde un servidor web local o mediante GitHub Pages (requerido para el flujo de autenticación de Microsoft/MSAL).
