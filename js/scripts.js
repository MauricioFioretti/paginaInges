import "./version-anterior.js"; // va primero: acomoda lo guardado antes de que lo lean los demás
import { claveDe } from "./cambios.js";
import { actualizar, iniciarConexion, yaSeLeyo } from "./conexion.js";
import { leerLinea } from "./items.js";
import {
  agregarItem, alCambiarOtraPestana, borrarItem, buscarItem, editarItem, olvidar, pendientes, sincronizar,
  verLista,
} from "./lista.js";
import { renovarToken, tokenVigente } from "./oauth.js";
import { acomodar, mostrarCartel, sinAcentos, sinSaltos, sinSaltosPorAvisos } from "./pantalla.js";

const $ = (id) => document.getElementById(id);
const lista = $("lista");
const filtros = $("filtros");
const listado = $("listado");

const TIPOS = { word: "Palabra", phrase: "Frase" };
const EJEMPLO = `phrase|A1|1|daily|greetings|How are you?|¿Cómo estás?|saludo básico
word|A1|1|daily|greetings|hello|hola|
word|A1|1|daily|pronouns|I|yo|
phrase|A1|1|daily|introductions|My name is...|Mi nombre es...|`;

// ================== ORDEN Y FILTROS ==================
const comparar = new Intl.Collator("es", { numeric: true }).compare; // el grupo 10 va después del 9
const porTexto = (a, b) => comparar(a.ingles, b.ingles);
const ORDENES = {
  nivel: (a, b) => comparar(a.nivel, b.nivel) || comparar(a.grupo, b.grupo) || comparar(a.vista, b.vista)
    || comparar(a.tema, b.tema) || porTexto(a, b),
  alfabetico: porTexto,
  sabidas: (a, b) => b.sabida - a.sabida || porTexto(a, b),
  pendientes: (a, b) => a.sabida - b.sabida || porTexto(a, b),
};
const ESTADOS = {
  sabidas: (item) => item.sabida,
  pendientes: (item) => !item.sabida,
  favoritas: (item) => item.favorita,
};
const POR_DATO = ["vista", "tema", "tipo", "nivel", "grupo"]; // cada uno con los valores que haya en la lista

function llenarFiltros(items) {
  for (const dato of POR_DATO) {
    const select = filtros.elements[dato];
    const elegido = select.value;
    const valores = [...new Set(items.map((item) => item[dato]).filter(Boolean))].sort(comparar);
    select.replaceChildren(select.options[0], ...valores.map((valor) => new Option(TIPOS[valor] ?? valor, valor)));
    if (valores.includes(elegido)) select.value = elegido;
  }
}

function elegirVisibles(items) {
  const { estado, orden, buscar } = filtros.elements;
  const palabras = sinAcentos(buscar.value).split(/\s+/).filter(Boolean);
  const buscable = ({ ingles, traduccion, notas, nivel, vista, tema }) =>
    sinAcentos([ingles, traduccion, notas, nivel, vista, tema].join(" "));

  return items
    .filter((item) => POR_DATO.every((dato) => ["", item[dato]].includes(filtros.elements[dato].value)))
    .filter(ESTADOS[estado.value] ?? (() => true))
    .filter((item) => !palabras.length || palabras.every((palabra) => buscable(item).includes(palabra)))
    .sort(ORDENES[orden.value]);
}

// ================== LA LISTA EN PANTALLA ==================
const tarjetas = new Map(); // las ya armadas se usan de nuevo en el próximo dibujo

function tarjetaDe(item) {
  const clave = claveDe(item.texto);
  if (!tarjetas.has(clave)) tarjetas.set(clave, $("plantilla-item").content.firstElementChild.cloneNode(true));
  const tarjeta = tarjetas.get(clave);
  if (tarjeta.item === item) return tarjeta;
  tarjeta.item = item;

  const poner = (selector, texto) => { tarjeta.querySelector(selector).textContent = texto; };
  const etiquetas = [item.vista, TIPOS[item.tipo], item.nivel, `Grupo ${item.grupo}`, item.tema].filter(Boolean);
  tarjeta.querySelector(".etiquetas").replaceChildren(...etiquetas.map((texto) => {
    const etiqueta = document.createElement("span");
    etiqueta.textContent = texto;
    return etiqueta;
  }));
  poner(".ingles", item.ingles);
  poner(".traduccion", item.traduccion);
  poner(".notas", item.notas);
  poner(".btn-sabida", item.sabida ? "Ya sé" : "Marcar como ya sé");
  poner(".btn-favorita", item.favorita ? "★ Favorita" : "☆ Favorita");
  tarjeta.querySelector(".btn-sabida").setAttribute("aria-pressed", item.sabida);
  tarjeta.querySelector(".btn-favorita").setAttribute("aria-pressed", item.favorita);
  return tarjeta;
}

function dibujar() {
  const items = verLista();
  llenarFiltros(items);
  const visibles = elegirVisibles(items);
  acomodar(lista, visibles.map(tarjetaDe));

  const sabidas = items.filter(ESTADOS.sabidas).length;
  const avance = items.length ? Math.round((sabidas / items.length) * 100) : 0;
  $("total").textContent = items.length;
  $("sabidas").textContent = sabidas;
  $("pendientes").textContent = items.length - sabidas;
  $("favoritas").textContent = items.filter(ESTADOS.favoritas).length;
  $("avance").textContent = `${avance}%`;
  $("barra").value = avance;
  $("cantidad").textContent = `${visibles.length} ${visibles.length === 1 ? "visible" : "visibles"}`;

  $("vacio").hidden = visibles.length > 0;
  $("vacio").textContent =
    items.length ? "No hay items para mostrar. Probá cambiando los filtros."
    : yaSeLeyo() ? "Todavía no tenés items. Podés importar un listado desde «Importar y exportar»."
    : "Conectate con Google para ver tus items.";
}

const redibujar = () => sinSaltos(lista.children, dibujar);

filtros.addEventListener("submit", (evento) => evento.preventDefault());
filtros.addEventListener("input", () => {
  lista.dataset.modo = filtros.elements.modo.value; // el CSS esconde el inglés o la traducción
  dibujar();
});

// ================== CAMBIAR LA LISTA ==================
let espera;
let sePuedeRenovar = true;

// Después de cada cambio: se ve enseguida y se envía medio segundo después, por si vienen varios
// juntos. Hay que llamarla directamente desde el toque: si venció el permiso, el navegador deja
// abrir la ventana de Google solo en ese momento.
function mostrarYEnviar() {
  redibujar();
  clearTimeout(espera);
  if (tokenVigente()) {
    sePuedeRenovar = true;
    espera = setTimeout(() => actualizar(), 500);
  } else if (sePuedeRenovar && navigator.onLine) {
    sePuedeRenovar = false; // si no se pudo, que no se abra una ventana con cada toque
    actualizar(renovarToken);
  } else actualizar(); // avisa que el cambio quedó sin enviar
}

lista.addEventListener("click", ({ target }) => {
  if (!target.matches("button")) return;
  const { item } = target.closest(".item");
  if (target.matches(".btn-eliminar")) return eliminar(item);
  editarItem(item, target.matches(".btn-sabida") ? { sabida: !item.sabida } : { favorita: !item.favorita });
  mostrarYEnviar();
});

let eliminados = [];
let sePuedeDeshacer = () => false;

function eliminar(item) {
  eliminados = sePuedeDeshacer() ? [...eliminados, item] : [item];
  borrarItem(item);
  mostrarYEnviar();

  const texto = eliminados.length > 1 ? `Se eliminaron ${eliminados.length} items.` : `Se eliminó «${item.ingles}».`;
  sePuedeDeshacer = mostrarCartel(texto, "Deshacer", () => {
    eliminados.filter(({ texto }) => !buscarItem(texto)).forEach(agregarItem);
    mostrarYEnviar();
  });
}

// ================== IMPORTAR Y EXPORTAR ==================
$("form-importar").addEventListener("submit", (evento) => {
  evento.preventDefault();
  const lineas = listado.value.split("\n").filter((linea) => linea.trim());
  const malas = [];
  let nuevos = 0;
  let repetidos = 0;

  for (const linea of lineas) {
    const item = leerLinea(linea);
    const actual = item && buscarItem(item.texto);
    if (!item) malas.push(linea);
    else if (actual) {
      // Se actualiza el contenido, sin perder si ya estaba marcado como sabido o favorito
      const { nivel, grupo, ingles, traduccion, notas } = item;
      editarItem(actual, { nivel, grupo, ingles, traduccion, notas });
      repetidos++;
    } else {
      agregarItem(item);
      nuevos++;
    }
  }

  listado.value = malas.join("\n"); // quedan para corregirlas
  if (nuevos || repetidos) mostrarYEnviar();
  mostrarCartel(`Nuevos: ${nuevos}. Ya estaban y se actualizaron: ${repetidos}.`
    + (malas.length ? ` Con datos faltantes: ${malas.length}, quedaron en el cuadro.` : ""));
});

$("btn-ejemplo").addEventListener("click", () => { listado.value = EJEMPLO; });

// Los archivos salen con los nombres de las columnas de la planilla
function descargar(nombre, datos) {
  const enlace = document.createElement("a");
  enlace.href = URL.createObjectURL(new Blob([JSON.stringify(datos, null, 2)], { type: "application/json" }));
  enlace.download = nombre;
  enlace.click();
  setTimeout(() => URL.revokeObjectURL(enlace.href), 1000);
}

$("btn-exportar-progreso").addEventListener("click", () => {
  descargar("english-study-progress.json", verLista().map((item) => (
    { id: item.id, text: item.ingles, known: item.sabida, starred: item.favorita }
  )));
});

$("btn-exportar-items").addEventListener("click", () => {
  descargar("english-study-items.json", verLista().map((item) => ({
    id: item.id, type: item.tipo, level: item.nivel, group_name: item.grupo, view_name: item.vista,
    topic: item.tema, text: item.ingles, translation: item.traduccion, notes: item.notas,
    known: item.sabida, starred: item.favorita, created_at: item.creado,
  })));
});

// ================== INICIO ==================
dibujar(); // muestra enseguida la copia de la última visita
sinSaltosPorAvisos($("lugar-aviso"), lista);
alCambiarOtraPestana(redibujar);
iniciarConexion({
  nombre: "los items",
  pendientes,
  hayCopia: () => verLista().length > 0,
  olvidar() {
    olvidar();
    dibujar();
  },
  async sincronizar(token) {
    await sincronizar(token);
    return redibujar;
  },
});
