/**
 * Biblioteca Gerencia de Proyectos - servicio de lectura y edición.
 * Se pega en la planilla de control: Extensiones > Apps Script.
 * Luego: Implementar > Nueva implementación > Aplicación web
 *        Ejecutar como: Yo   |   Quién tiene acceso: Cualquier persona
 *
 * ANTES DE IMPLEMENTAR: ejecuta una vez la función "configurar" (botón ▶)
 * para fijar la clave de edición y crear la carpeta raíz en Drive.
 */

const CLAVE_INICIAL = "cambiar-esta-clave";   // clave que pedirá la página en modo Editar
const NOMBRE_RAIZ = "Biblioteca Gerencia de Proyectos";

/* ---------- configuración inicial (ejecutar una vez) ---------- */
function configurar() {
  const p = PropertiesService.getScriptProperties();
  p.setProperty("CLAVE", CLAVE_INICIAL);
  let raizId = p.getProperty("RAIZ");
  if (!raizId) {
    const it = DriveApp.getFoldersByName(NOMBRE_RAIZ);
    const raiz = it.hasNext() ? it.next() : DriveApp.createFolder(NOMBRE_RAIZ);
    raiz.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    raizId = raiz.getId();
    p.setProperty("RAIZ", raizId);
  }
  // crea las carpetas de las categorías que no tengan enlace
  const sh = hoja_("Categorias"), d = sh.getDataRange().getValues(), h = d[0];
  const cCat = h.indexOf("Categoría"), cNom = h.indexOf("Nombre de carpeta en Drive"),
        cEnl = h.indexOf("Enlace de la carpeta en Drive (pegar aquí)");
  for (let i = 1; i < d.length; i++) {
    if (d[i][cCat] && !d[i][cEnl]) {
      const f = crearCarpeta_(d[i][cNom] || d[i][cCat]);
      sh.getRange(i + 1, cEnl + 1).setValue(f.getUrl());
    }
  }
  Logger.log("Listo. Carpeta raíz: " + DriveApp.getFolderById(raizId).getUrl());
}

/* ---------- utilidades ---------- */
function hoja_(n) {
  const sh = SpreadsheetApp.getActive().getSheetByName(n);
  if (!sh) throw new Error("No existe la pestaña " + n);
  return sh;
}
function filas_(n) {
  const v = hoja_(n).getDataRange().getDisplayValues(), h = v.shift();
  return v.map((r, i) => { const o = { _fila: i + 2 }; h.forEach((k, j) => o[k] = r[j]); return o; })
          .filter(o => Object.keys(o).some(k => k !== "_fila" && o[k] !== ""));
}
function encabezados_(n) { return hoja_(n).getRange(1, 1, 1, hoja_(n).getLastColumn()).getValues()[0]; }
function asegurarColumna_(n, col) {
  const h = encabezados_(n);
  if (h.indexOf(col) < 0) hoja_(n).getRange(1, h.length + 1).setValue(col);
}
function carpetaFotos_() {
  const raiz = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty("RAIZ"));
  const it = raiz.getFoldersByName("Fotos noticias");
  if (it.hasNext()) return it.next();
  const f = raiz.createFolder("Fotos noticias");
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return f;
}
function agregarFila_(n, obj) {
  const h = encabezados_(n);
  hoja_(n).appendRow(h.map(k => obj[k] !== undefined ? obj[k] : ""));
}
function setCelda_(n, fila, col, val) {
  const h = encabezados_(n), c = h.indexOf(col);
  if (c < 0) throw new Error("Columna " + col);
  hoja_(n).getRange(fila, c + 1).setValue(val);
}
function idCarpeta_(link) {
  const m = String(link || "").match(/folders\/([\w-]+)/) || String(link || "").match(/[?&]id=([\w-]+)/);
  return m ? m[1] : "";
}
function crearCarpeta_(nombre) {
  const raiz = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty("RAIZ"));
  const f = raiz.createFolder(nombre);
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return f;
}
/* lista archivos y subcarpetas (hasta 4 niveles) */
function arbol_(folder, nivel) {
  const archivos = [], subcarpetas = [];
  const it = folder.getFiles();
  while (it.hasNext()) {
    const f = it.next();
    archivos.push({ id: f.getId(), nombre: f.getName(), tipo: f.getMimeType(),
      tam: f.getSize(), fecha: f.getLastUpdated().toISOString(),
      ver: f.getUrl(), bajar: "https://drive.google.com/uc?export=download&id=" + f.getId() });
  }
  archivos.sort((a, b) => b.fecha.localeCompare(a.fecha));
  if (nivel < 4) {
    const fs = folder.getFolders();
    while (fs.hasNext()) {
      const sf = fs.next();
      const t = arbol_(sf, nivel + 1);
      subcarpetas.push({ id: sf.getId(), nombre: sf.getName(), ver: sf.getUrl(),
        archivos: t.archivos, subcarpetas: t.subcarpetas });
    }
    subcarpetas.sort((a, b) => a.nombre.localeCompare(b.nombre, "es", { numeric: true }));
  }
  return { archivos: archivos, subcarpetas: subcarpetas };
}
/* obtiene (o crea) una ruta de subcarpetas "2025/Enero" dentro de una carpeta */
function ruta_(folder, ruta) {
  String(ruta || "").split("/").map(x => x.trim()).filter(x => x).forEach(n => {
    const it = folder.getFoldersByName(n);
    folder = it.hasNext() ? it.next() : folder.createFolder(n);
  });
  return folder;
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------- lectura pública ---------- */
function doGet() {
  try {
    const cats = filas_("Categorias").map(c => {
      const id = idCarpeta_(c["Enlace de la carpeta en Drive (pegar aquí)"]);
      let t = { archivos: [], subcarpetas: [] };
      if (id) { try { t = arbol_(DriveApp.getFolderById(id), 1); } catch (e) { /* carpeta sin acceso */ } }
      return Object.assign(c, { carpetaId: id, archivos: t.archivos, subcarpetas: t.subcarpetas });
    });
    let links = [];
    try { links = filas_("Links"); } catch (e) {}
    return json_({ ok: true, Categorias: cats, Links: links,
      Indicadores: filas_("Indicadores"), Noticias: filas_("Noticias") });
  } catch (e) { return json_({ ok: false, error: String(e) }); }
}

/* ---------- edición (requiere clave) ---------- */
function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const q = JSON.parse(e.postData.contents);
    const clave = PropertiesService.getScriptProperties().getProperty("CLAVE");
    if (!clave || q.clave !== clave) return json_({ ok: false, error: "Clave incorrecta" });
    const a = q.accion, d = q.datos || {};

    if (a === "verificar") return json_({ ok: true });

    if (a === "link_guardar") {
      const o = { "Nombre": d.nombre, "Enlace": d.enlace, "Tipo (Link/QR)": d.tipo || "Link", "Visible (Sí/No)": "Sí" };
      if (d.fila) Object.keys(o).forEach(k => setCelda_("Links", d.fila, k, o[k]));
      else agregarFila_("Links", o);
    }
    else if (a === "link_borrar") hoja_("Links").deleteRow(d.fila);

    else if (a === "carpeta_crear") {
      const orden = filas_("Categorias").length + 1;
      let url = d.enlace;
      if (!url) url = crearCarpeta_(("0" + orden).slice(-2) + " - " + d.nombre).getUrl();
      agregarFila_("Categorias", { "Orden": orden, "Categoría": d.nombre, "Nombre de carpeta en Drive": d.nombre,
        "Enlace de la carpeta en Drive (pegar aquí)": url, "Descripción breve": d.descripcion || "", "Visible (Sí/No)": "Sí" });
    }
    else if (a === "carpeta_editar") {
      setCelda_("Categorias", d.fila, "Categoría", d.nombre);
      setCelda_("Categorias", d.fila, "Descripción breve", d.descripcion || "");
      if (d.enlace !== undefined) setCelda_("Categorias", d.fila, "Enlace de la carpeta en Drive (pegar aquí)", d.enlace);
    }
    else if (a === "carpeta_ocultar") setCelda_("Categorias", d.fila, "Visible (Sí/No)", "No");

    else if (a === "archivo_subir") {
      const blob = Utilities.newBlob(Utilities.base64Decode(d.base64), d.tipo || "application/octet-stream", d.nombre);
      ruta_(DriveApp.getFolderById(d.carpetaId), d.ruta).createFile(blob);
    }
    else if (a === "subcarpeta_crear") {
      const f = ruta_(DriveApp.getFolderById(d.padreId), d.nombre);
      return json_({ ok: true, id: f.getId() });
    }
    else if (a === "subcarpeta_borrar") DriveApp.getFolderById(d.id).setTrashed(true);
    else if (a === "archivo_borrar") DriveApp.getFileById(d.id).setTrashed(true);

    else if (a === "noticia_crear") {
      let imagen = "";
      if (d.imagen && d.imagen.base64) {
        const f = carpetaFotos_().createFile(Utilities.newBlob(Utilities.base64Decode(d.imagen.base64), "image/jpeg", d.imagen.nombre || "foto.jpg"));
        f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        imagen = f.getId();
      }
      asegurarColumna_("Noticias", "Imagen");
      agregarFila_("Noticias", { "Fecha": d.fecha, "Título": d.titulo, "Resumen": d.resumen,
        "Enlace (opcional)": d.enlace || "", "Visible (Sí/No)": "Sí", "Imagen": imagen });
    }
    else if (a === "noticia_borrar") hoja_("Noticias").deleteRow(d.fila);

    else if (a === "indicador_guardar") {
      ["Indicador", "Valor", "Unidad", "Meta", "Periodo"].forEach(k => {
        if (d[k] !== undefined) setCelda_("Indicadores", d.fila, k, d[k]);
      });
      setCelda_("Indicadores", d.fila, "Fecha de actualización", new Date());
    }
    else return json_({ ok: false, error: "Acción desconocida" });

    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally { lock.releaseLock(); }
}
