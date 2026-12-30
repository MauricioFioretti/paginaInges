// Qué es un item: una palabra o una frase en inglés, con su traducción.
//
// Dos items son el mismo si coinciden el tipo, la vista, el tema y el texto en inglés. Con esos
// cuatro datos se arma "texto", que es por donde lista.js y cambios.js reconocen a cada uno.

const parejo = (dato) => dato.normalize("NFKC").trim().toLowerCase().replace(/[’‘`´]/g, "'").replace(/\s+/g, " ");

export function armarItem({ id, tipo, nivel, grupo, vista, tema, ingles, traduccion, notas, sabida, favorita, creado }) {
  const item = {
    id: id || crypto.randomUUID(),
    tipo: tipo?.trim().toLowerCase() === "word" ? "word" : "phrase",
    nivel: nivel?.trim() || "Core",
    grupo: grupo?.trim() || "1",
    vista: vista?.trim() ?? "",
    tema: tema?.trim() || "general",
    ingles: ingles?.trim() ?? "",
    traduccion: traduccion?.trim() ?? "",
    notas: notas?.trim() ?? "",
    sabida: Boolean(sabida),
    favorita: Boolean(favorita),
    creado: creado || new Date().toISOString(),
  };
  return { texto: [item.tipo, item.vista, item.tema, item.ingles].map(parejo).join("|"), ...item };
}

// Una línea del listado para importar: type|level|group_name|view_name|topic|text|translation|notes
// Devuelve null si le faltan datos. Las notas son opcionales.
export function leerLinea(linea) {
  const [tipo, nivel, grupo, vista, tema, ingles, traduccion, notas] = linea.split("|");
  return ingles?.trim() && traduccion !== undefined
    ? armarItem({ tipo, nivel, grupo, vista, tema, ingles, traduccion, notas })
    : null;
}
