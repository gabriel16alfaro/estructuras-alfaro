/* Recibe la solicitud del cotizador, arma un Word con las especificaciones
   y lo envía (junto con los planos) a los correos de la empresa desde Gmail.

   Variables de entorno (Netlify → Project configuration → Environment variables):
     GMAIL_USER          cuenta de Gmail que envía, ej: gabriel.16alfaro@gmail.com
     GMAIL_APP_PASSWORD  contraseña de aplicación de 16 letras de esa cuenta
     DESTINATARIOS       (opcional) correos separados por coma; si no, se usan los de abajo */
import nodemailer from "nodemailer";
import {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  WidthType, HeadingLevel, ShadingType, ImageRun
} from "docx";

const DESTINATARIOS_BASE = ["erivan_alfaro@hotmail.com", "gabriel.16alfaro@gmail.com"];
const MAX_ARCHIVOS = 5;
const MAX_BYTES = 4.3 * 1024 * 1024;   // Netlify acepta ~6 MB por petición (en base64)

export const config = { path: "/api/cotizacion" };

const json = (status, data) => new Response(JSON.stringify(data), {
  status, headers: { "Content-Type": "application/json" }
});
const limpio = (v, max = 300) => String(v ?? "").trim().slice(0, max);
const MAX_MODELOS = 3;

/* Lee ancho y alto de una imagen JPG o PNG (para no deformarla en el Word) */
function tamanoImagen(buf) {
  if (buf.length > 24 && buf.readUInt32BE(0) === 0x89504e47) {
    return { w: buf.readUInt32BE(16), h: buf.readUInt32BE(20) };
  }
  if (buf[0] === 0xff && buf[1] === 0xd8) {
    let i = 2;
    while (i + 9 < buf.length) {
      if (buf[i] !== 0xff) { i++; continue; }
      const m = buf[i + 1];
      if (m === 0xd8 || m === 0x01 || (m >= 0xd0 && m <= 0xd7) || m === 0xff) { i += m === 0xff ? 1 : 2; continue; }
      if (m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc) {
        return { h: buf.readUInt16BE(i + 5), w: buf.readUInt16BE(i + 7) };
      }
      i += 2 + buf.readUInt16BE(i + 2);
    }
  }
  return null;
}
function parrafoImagen(buf) {
  const t = tamanoImagen(buf);
  if (!t || !t.w || !t.h) return null;
  const ancho = Math.min(450, t.w);
  return new Paragraph({ children: [new ImageRun({
    data: buf, transformation: { width: ancho, height: Math.round(ancho * t.h / t.w) }
  })] });
}
function seccionImagenes(titulo, imagenes) {
  if (!imagenes.length) return [];
  const out = [new Paragraph(""),
    new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(titulo)] })];
  for (const im of imagenes) {
    out.push(new Paragraph({ children: [new TextRun({ text: im.titulo, bold: true })] }));
    out.push(parrafoImagen(im.buf) ||
      new Paragraph({ children: [new TextRun({ text: "(imagen no disponible)", italics: true })] }));
  }
  return out;
}

const nombreArchivo = n => limpio(n, 120).replace(/[\\/:*?"<>|\r\n]+/g, "_") || "archivo";

function crearWord(d, archivos, fecha, imgsCatalogo, imgsCliente) {
  const filas = [
    ["Nombre", d.nombre], ["Teléfono / WhatsApp", d.telefono], ["Correo", d.correo || "-"],
    ["Distrito / zona", d.zona || "-"], ["Tipo de trabajo", d.trabajo],
    ["Cantidad", String(d.cantidad)], ["Ancho", d.ancho + " m"], [d.etiquetaAlto, d.alto + " m"],
    ["Medidas", d.medidas], ["Material", d.material], ["Extras", d.extras],
    ["Modelos del catálogo", d.modelos.length ? d.modelos.map(m => m.titulo).join(", ") : "Ninguno"],
    ["Archivos adjuntos", archivos.length ? archivos.map(a => a.filename).join(", ") : "Ninguno"]
  ];
  const celda = (texto, opts = {}) => new TableCell({
    width: { size: opts.ancho, type: WidthType.PERCENTAGE },
    shading: opts.fondo ? { type: ShadingType.CLEAR, color: "auto", fill: opts.fondo } : undefined,
    children: [new Paragraph({ children: [new TextRun({ text: texto, bold: !!opts.negrita })] })]
  });
  const tabla = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: filas.map(([k, v]) => new TableRow({
      children: [celda(k, { ancho: 32, negrita: true, fondo: "F2F2F2" }), celda(String(v), { ancho: 68 })]
    }))
  });
  const detalle = (d.detalle || "Sin detalles adicionales.").split(/\r?\n/)
    .map(l => new Paragraph({ children: [new TextRun(l)] }));

  return Packer.toBuffer(new Document({
    creator: "Estructuras Alfaro - web",
    title: "Solicitud de presupuesto - " + d.nombre,
    sections: [{ children: [
      new Paragraph({ heading: HeadingLevel.TITLE, children: [new TextRun("Solicitud de presupuesto")] }),
      new Paragraph({ children: [new TextRun({ text: "Estructuras Alfaro · Recibida el " + fecha, italics: true })] }),
      new Paragraph(""),
      new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("Datos del cliente y del trabajo")] }),
      tabla,
      new Paragraph(""),
      new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("Descripción del proyecto")] }),
      ...detalle,
      ...seccionImagenes("Modelos elegidos de nuestro catálogo", imgsCatalogo),
      ...seccionImagenes("Imágenes de referencia enviadas por el cliente", imgsCliente),
      new Paragraph(""),
      new Paragraph({ children: [new TextRun({ text: "Precio: ____________________   Validez: 2 semanas", bold: true })] })
    ] }]
  }));
}

export default async (req) => {
  if (req.method !== "POST") return json(405, { error: "Método no permitido." });

  const { GMAIL_USER, GMAIL_APP_PASSWORD, DESTINATARIOS } = process.env;
  if (!GMAIL_USER || !GMAIL_APP_PASSWORD) {
    return json(500, { error: "El envío por correo aún no está configurado." });
  }

  let b;
  try { b = await req.json(); } catch { return json(400, { error: "Datos inválidos." }); }
  if (b.web) return json(200, { ok: true });   // campo trampa: es un robot

  const d = {
    nombre: limpio(b.nombre, 120), telefono: limpio(b.telefono, 40), correo: limpio(b.correo, 120),
    zona: limpio(b.zona, 150), trabajo: limpio(b.trabajo, 80),
    cantidad: Math.max(1, Math.min(999, parseInt(b.cantidad) || 1)),
    ancho: Math.max(0, +b.ancho || 0), alto: Math.max(0, +b.alto || 0),
    etiquetaAlto: b.etiquetaAlto === "Largo" ? "Largo" : "Alto",
    medidas: limpio(b.medidas, 80), material: limpio(b.material, 60),
    extras: limpio(b.extras, 200), detalle: limpio(b.detalle, 4000),
    modelos: (Array.isArray(b.modelos) ? b.modelos : []).slice(0, MAX_MODELOS)
      .map(m => ({ src: limpio(m?.src, 120), titulo: limpio(m?.titulo, 80) || "Modelo" }))
      .filter(m => /^fotos\/[\w.-]+\.(jpe?g|png)$/i.test(m.src))
  };
  if (!d.nombre || !d.telefono || !d.trabajo) {
    return json(400, { error: "Faltan el nombre, el teléfono o el tipo de trabajo." });
  }

  const lista = Array.isArray(b.archivos) ? b.archivos : [];
  if (lista.length > MAX_ARCHIVOS) return json(400, { error: `Máximo ${MAX_ARCHIVOS} archivos.` });
  const archivos = lista.map(a => ({
    filename: nombreArchivo(a.nombre),
    content: Buffer.from(String(a.datos || ""), "base64"),
    contentType: limpio(a.tipo, 100) || "application/octet-stream"
  }));
  if (archivos.reduce((s, a) => s + a.content.length, 0) > MAX_BYTES) {
    return json(413, { error: "Los archivos superan los 4 MB." });
  }

  const fecha = new Date().toLocaleString("es-PE", { timeZone: "America/Lima" });
  // Fotos del catálogo elegidas: se descargan de la propia página
  const imgsCatalogo = await Promise.all(d.modelos.map(async m => {
    try {
      const r = await fetch(new URL("/" + m.src, req.url));
      return { titulo: m.titulo, buf: r.ok ? Buffer.from(await r.arrayBuffer()) : Buffer.alloc(0) };
    } catch { return { titulo: m.titulo, buf: Buffer.alloc(0) }; }
  }));
  // Fotos JPG/PNG que subió el cliente: también se muestran dentro del Word
  const imgsCliente = archivos
    .filter(a => /\.(jpe?g|png)$/i.test(a.filename) || /^image\/(jpeg|png)$/.test(a.contentType))
    .map(a => ({ titulo: a.filename, buf: a.content }));

  const word = await crearWord(d, archivos, fecha, imgsCatalogo, imgsCliente);
  const nombreWord = "Solicitud - " + nombreArchivo(d.nombre) + ".docx";
  const correoValido = /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(d.correo);

  const texto =
`Nueva solicitud de presupuesto desde la página web (${fecha}).

Nombre: ${d.nombre}
Teléfono / WhatsApp: ${d.telefono}
Correo: ${d.correo || "-"}
Zona: ${d.zona || "-"}
Trabajo: ${d.trabajo} (x${d.cantidad})
Medidas: ${d.medidas}
Material: ${d.material}
Extras: ${d.extras}
Modelos del catálogo: ${d.modelos.length ? d.modelos.map(m => m.titulo).join(", ") : "Ninguno"}

Descripción:
${d.detalle || "-"}

Se adjunta el Word con las especificaciones${archivos.length ? " y " + archivos.length + " archivo(s) del cliente" : ""}.`;

  try {
    const transporte = nodemailer.createTransport({
      service: "gmail", auth: { user: GMAIL_USER, pass: GMAIL_APP_PASSWORD.replace(/\s/g, "") }
    });
    await transporte.sendMail({
      from: `"Web Estructuras Alfaro" <${GMAIL_USER}>`,
      to: (DESTINATARIOS ? DESTINATARIOS.split(",").map(s => s.trim()).filter(Boolean) : DESTINATARIOS_BASE).join(", "),
      replyTo: correoValido ? `"${d.nombre.replace(/"/g, "")}" <${d.correo}>` : undefined,
      subject: `Solicitud de presupuesto: ${d.trabajo} - ${d.nombre}`,
      text: texto,
      attachments: [
        { filename: nombreWord, content: word,
          contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" },
        ...archivos
      ]
    });
  } catch (e) {
    console.error("Error al enviar correo:", e);
    return json(502, { error: "No se pudo enviar el correo." });
  }
  return json(200, { ok: true });
};
