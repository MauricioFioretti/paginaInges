// La versión anterior de la página guardaba los items en el navegador con otra forma. Acá se
// aprovecha lo que haya quedado. Se puede eliminar a mediados de 2027, junto con lo que lo usa en
// lista.js y scripts.js: para entonces todos los dispositivos ya habrán pasado por acá.

import { borrar, guardar, leerJSON } from "./almacen.js";
import { armarItem } from "./items.js";

const COPIA = "english_study_cache_v1";        // antes era { items, meta }; ahora, la lista sola
const PENDIENTES = "english_study_pending_v1"; // { items }: la lista entera, si algo quedó sin enviar

const convertir = (viejos) => viejos.map((viejo) => armarItem({
  id: viejo.id, tipo: viejo.type, nivel: viejo.level, grupo: viejo.group_name, vista: viejo.view_name,
  tema: viejo.topic, ingles: viejo.text, traduccion: viejo.translation, notas: viejo.notes,
  sabida: viejo.known, favorita: viejo.starred, creado: viejo.created_at,
}));

const copia = leerJSON(COPIA)?.items;
if (copia) guardar(COPIA, convertir(copia));

// Lo que quedó sin enviar es la lista entera y no dice qué se había cambiado. Lo único seguro es
// agregar los items que en la planilla no están: de eso se encarga lista.js después de leerla.
export function tomarPendientes() {
  const items = leerJSON(PENDIENTES)?.items ?? [];
  borrar(PENDIENTES);
  return convertir(items);
}
