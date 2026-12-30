// Todo lo que cambia de una página a otra está en este archivo.

// Planilla donde se guardan las palabras y frases
export const SPREADSHEET_ID = "1rJwf2PmsFyRRGoi160e5nbljfaLOY-KEniZ01M04ruc";
export const SHEET_NAME = "Items"; // pestaña/hoja

// Login con Google
export const OAUTH_CLIENT_ID = "311839636060-a95bamqa6h8gst67tlcgo2puc3frrf9i.apps.googleusercontent.com";
export const SCOPE_PLANILLA = "https://www.googleapis.com/auth/spreadsheets"; // leer y escribir
export const OAUTH_SCOPES = `openid email ${SCOPE_PLANILLA}`;

// Prefijo de lo que se guarda en el navegador. Todas las páginas de un mismo github.io
// comparten ese espacio, así que cada una necesita un prefijo distinto.
export const PREFIJO = "english_study";
