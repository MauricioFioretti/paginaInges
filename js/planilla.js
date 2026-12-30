// Lectura y escritura de los items en Google Sheets.
// Columnas: A id | B type | C level | D group_name | E view_name | F topic | G text | H translation
//           I notes | J known | K starred | L created_at | M updated_at | N owner_email
//
// La planilla es una sola para todos, pero cada persona estudia lo suyo: solo se leen y se cambian
// las filas que tienen su email en la columna N.

import { SHEET_NAME } from "./config.js";
import { armarItem } from "./items.js";
import { cuentaGuardada } from "./oauth.js";
import { agregarFilas, ErrorPlanilla, escribirRangos, leerRangos } from "./sheets.js";

const FILA_VACIA = Array(14).fill("");
const esSi = (celda = "") => /^(true|verdadero|1)$/i.test(celda.trim());

// Devuelve { filas: [{ fila: número, item }], marca: de quién son }
export async function leerLista(token) {
  const persona = cuentaGuardada();
  if (!persona) throw new ErrorPlanilla("token_rechazado"); // al pedir otro permiso se vuelve a leer el email

  const [celdas] = await leerRangos(token, [`${SHEET_NAME}!A2:N`]);
  const filas = celdas
    .map((fila, i) => ({ numero: i + 2, celdas: fila }))
    .filter(({ celdas }) => celdas[6]?.trim() && celdas[13]?.trim().toLowerCase() === persona)
    .map(({ numero, celdas }) => {
      const [id, tipo, nivel, grupo, vista, tema, ingles, traduccion, notas, sabida, favorita, creado] = celdas;
      return {
        fila: numero,
        item: armarItem({
          id, tipo, nivel, grupo, vista, tema, ingles, traduccion, notas,
          sabida: esSi(sabida), favorita: esSi(favorita), creado,
        }),
      };
    });
  return { filas, marca: persona };
}

// plan: lo que devuelve planear() en cambios.js
export async function escribirPlan(token, { editar, vaciar, agregar }, persona) {
  const aCeldas = (item) => [
    item.id, item.tipo, item.nivel, item.grupo, item.vista, item.tema, item.ingles, item.traduccion,
    item.notas, item.sabida, item.favorita, item.creado, new Date().toISOString(), persona,
  ];

  const rangos = {};
  for (const { fila, item, campos } of editar) {
    rangos[`${SHEET_NAME}!A${fila}:N${fila}`] = [aCeldas({ ...item, ...campos })];
  }
  // La fila se vacía y no se elimina: eliminarla correría las de abajo justo cuando otra persona
  // puede estar por escribir en ellas
  for (const fila of vaciar) rangos[`${SHEET_NAME}!A${fila}:N${fila}`] = [FILA_VACIA];

  if (Object.keys(rangos).length) await escribirRangos(token, rangos);
  if (agregar.length) await agregarFilas(token, `${SHEET_NAME}!A:N`, agregar.map(aCeldas));
}
