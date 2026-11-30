/**
 * CPMATCH · El Árbol de las Ideas — Apps Script de la planilla
 *
 * Qué hace:
 *  - Recibe las ideas que se envían desde https://claudinhostgo-byte.github.io/CCPP/arbol/
 *    y las AGREGA como filas nuevas en la hoja "Ideas". El script nunca borra ni modifica una fila.
 *  - Devuelve a la página solo las ideas cuyo Estado sea "Publicada".
 *
 * Instalación (una sola vez, con la cuenta Google del CPMATCH):
 *  1. Crear una planilla nueva en Google Sheets (sheets.new). NO compartirla como "cualquiera con el enlace puede editar".
 *  2. Extensiones → Apps Script. Borrar lo que aparezca y pegar este archivo completo. Guardar.
 *  3. En el menú de funciones elegir "preparar" y presionar Ejecutar. Autorizar con la cuenta del CPMATCH.
 *     Esto crea la hoja "Ideas", sus columnas, la lista de estados y protege las ideas originales.
 *  4. Implementar → Nueva implementación → tipo "Aplicación web".
 *     Ejecutar como: Yo. Quién tiene acceso: Cualquier usuario. Implementar.
 *  5. Copiar la URL de la aplicación web (termina en /exec) y pegarla en arbol/index.html, en URL_PLANILLA.
 *
 * Cómo se usa:
 *  - Cada idea llega con Estado "Pendiente". Para mostrarla en el árbol, cambiar su Estado a "Publicada".
 *  - "No publicar" la deja guardada pero oculta. Ninguna idea se borra: todas quedan en la planilla.
 */

const HOJA = 'Ideas';
const LARGO_MAXIMO = 400;
const ESTADOS = ['Pendiente', 'Publicada', 'No publicar'];

function preparar() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = ss.getSheetByName(HOJA) || ss.insertSheet(HOJA);
  if (hoja.getLastRow() === 0) {
    hoja.appendRow(['ID', 'Fecha', 'Idea', 'Estado', 'Nota interna']);
    hoja.getRange('A1:E1').setFontWeight('bold').setBackground('#0A2E5C').setFontColor('#FFFFFF');
    hoja.setFrozenRows(1);
    hoja.setColumnWidth(3, 520);
    hoja.getRange('C:C').setWrap(true);
  }
  const regla = SpreadsheetApp.newDataValidation().requireValueInList(ESTADOS, true).setAllowInvalid(false).build();
  hoja.getRange('D2:D').setDataValidation(regla);
  // Las columnas ID, Fecha e Idea quedan protegidas: solo la cuenta dueña puede editarlas.
  const yaProtegida = hoja.getProtections(SpreadsheetApp.ProtectionType.RANGE).some((p) => p.getDescription() === 'Ideas originales');
  if (!yaProtegida) {
    const p = hoja.getRange('A:C').protect().setDescription('Ideas originales');
    p.removeEditors(p.getEditors());
    if (p.canDomainEdit()) p.setDomainEdit(false);
  }
}

// Recibe una idea nueva y la agrega como fila. Nunca borra ni cambia filas existentes.
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    let datos = {};
    try { datos = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { return responder({ ok: false, error: 'formato' }); }
    if (datos.web) return responder({ ok: true }); // campo trampa para bots: se ignora en silencio
    let idea = String(datos.idea || '').replace(/\s+/g, ' ').trim().slice(0, LARGO_MAXIMO);
    if (idea.length < 5) return responder({ ok: false, error: 'vacia' });
    if (/^[=+\-@]/.test(idea)) idea = "'" + idea; // evita que el texto se interprete como fórmula
    const hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(HOJA);
    const id = Utilities.getUuid().slice(0, 8);
    hoja.appendRow([id, new Date(), idea, 'Pendiente', '']);
    return responder({ ok: true, id: id });
  } finally {
    lock.releaseLock();
  }
}

// Entrega a la página solo las ideas publicadas, sin fecha ni notas internas.
function doGet() {
  const hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(HOJA);
  const filas = hoja.getLastRow() > 1 ? hoja.getRange(2, 1, hoja.getLastRow() - 1, 4).getValues() : [];
  const ideas = filas
    .filter((f) => f[3] === 'Publicada' && String(f[2]).trim())
    .map((f) => ({ id: String(f[0]), idea: String(f[2]).replace(/^'/, '') }));
  return responder({ ok: true, ideas: ideas });
}

function responder(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
