import express from "express";
import twilio from "twilio";
import Anthropic from "@anthropic-ai/sdk";
import * as XLSX from "xlsx";
import cron from "node-cron";
import fs from "fs";
import path from "path";
import { fileURLToPath } from "url";
const __dirname = path.dirname(fileURLToPath(import.meta.url));
const app = express();
app.use(express.urlencoded({ extended: false }));
app.use(express.json());
// ─── Clientes ────────────────────────────────────────────────────────────────
const twilioClient = twilio(
  process.env.TWILIO_ACCOUNT_SID,
  process.env.TWILIO_AUTH_TOKEN
);
const anthropic = new Anthropic({ apiKey: process.env.ANTHROPIC_API_KEY });
const TWILIO_NUMBER  = process.env.TWILIO_WHATSAPP_NUMBER;
const PAPA_NUMBER    = process.env.PAPA_WHATSAPP_NUMBER;
const CARNICEROS     = JSON.parse(process.env.CARNICEROS || "{}");
// ─── Base de datos (archivo JSON local) ──────────────────────────────────────
const DB_FILE = path.join(__dirname, "db.json");
function loadDB() {
  if (fs.existsSync(DB_FILE)) return JSON.parse(fs.readFileSync(DB_FILE, "utf8"));
  return { pedidos: [], pagos: [] };
}
function saveDB(db) {
  fs.writeFileSync(DB_FILE, JSON.stringify(db, null, 2));
}
let db = loadDB();
// ─── Helpers ─────────────────────────────────────────────────────────────────
function formatARS(n) {
  if (n == null || isNaN(n)) return "-";
  return "$ " + Math.round(n).toLocaleString("es-AR");
}
async function callClaude(system, userMsg) {
  const res = await anthropic.messages.create({
    model: "claude-sonnet-4-6",
    max_tokens: 1000,
    system,
    messages: [{ role: "user", content: userMsg }],
  });
  return res.content[0].text.trim();
}
async function sendWhatsApp(to, body) {
  await twilioClient.messages.create({ from: TWILIO_NUMBER, to, body });
}
async function sendWhatsAppMedia(to, body, mediaUrl) {
  await twilioClient.messages.create({ from: TWILIO_NUMBER, to, body, mediaUrl: [mediaUrl] });
}
// ─── Prompts ─────────────────────────────────────────────────────────────────
const SYSTEM_DETECT = `Respondé solo con una palabra según el mensaje:
- "pedido"  → entrega de carne
- "pago"    → pago recibido de un carnicero
- "saldo"   → pregunta por saldo o deuda de alguien
- "excel"   → pide el Excel o resumen general
- "otro"    → cualquier otra cosa`;
const SYSTEM_PEDIDO = `Procesás mensajes informales de un abastecedor de carne argentino sobre ENTREGAS.
Extraé para cada entrega: fecha (DD/MM/YYYY, año 2026 si falta), carnicero (nombre), cantidad (medias reses entero, default 1), tipo ("Cerdo" o "Vacuno"), kg (número), precio_kg (número sin símbolos ni puntos de miles).
Respondé SOLO con array JSON válido, sin markdown ni texto extra.
Ejemplo: [{"fecha":"06/01/2026","carnicero":"La Porteña","cantidad":2,"tipo":"Cerdo","kg":100,"precio_kg":10600}]`;
const SYSTEM_PAGO = `Procesás mensajes informales de un abastecedor de carne argentino sobre PAGOS recibidos.
Extraé para cada pago: fecha (DD/MM/YYYY, año 2026 si falta), carnicero (nombre), monto (número en pesos sin símbolos), tipo_pago ("EFT", "Cheque" o "Efectivo"), nota ("cheque fecha vencida" / "falta de fondos" / "falta de endoso" / "" si no hay problema).
Respondé SOLO con array JSON válido, sin markdown ni texto extra.
Ejemplo: [{"fecha":"06/01/2026","carnicero":"Dante","monto":50000,"tipo_pago":"EFT","nota":""}]`;
const SYSTEM_SALDO = `El usuario pregunta por el saldo de un carnicero. Extraé solo el nombre del carnicero mencionado.
Respondé SOLO con el nombre, sin texto extra.`;
// ─── Generar Excel ────────────────────────────────────────────────────────────
function generarExcel() {
  const wb = XLSX.utils.book_new();
  const totalKg    = db.pedidos.reduce((s, r) => s + (r.kg || 0), 0);
  const totalMonto = db.pedidos.reduce((s, r) => s + (r.total || 0), 0);
  const dpedidos   = db.pedidos.map(r => ({
    Fecha: r.fecha || "",
    Carnicero: r.carnicero || "",
    "Medias Reses": r.cantidad ?? "",
    Tipo: r.tipo || "",
    "Kg": r.kg ?? "",
    "Precio x Kg": r.precio_kg ?? "",
    "Total $": r.total ?? "",
  }));
  dpedidos.push({ Fecha: "", Carnicero: "TOTAL", "Medias Reses": db.pedidos.length, Tipo: "", "Kg": totalKg, "Precio x Kg": "", "Total $": totalMonto });
  const ws1 = XLSX.utils.json_to_sheet(dpedidos);
  ws1["!cols"] = [{ wch: 14 }, { wch: 22 }, { wch: 14 }, { wch: 10 }, { wch: 10 }, { wch: 14 }, { wch: 16 }];
  XLSX.utils.book_append_sheet(wb, ws1, "Pedidos");
  const totalPagado = db.pagos.reduce((s, r) => s + (r.monto || 0), 0);
  const dpagos = db.pagos.map(r => ({
    Fecha: r.fecha || "",
    Carnicero: r.carnicero || "",
    "Monto $": r.monto ?? "",
    "Tipo Pago": r.tipo_pago || "",
    Nota: r.nota || "",
  }));
  dpagos.push({ Fecha: "", Carnicero: "TOTAL PAGADO", "Monto $": totalPagado, "Tipo Pago": "", Nota: "" });
  const ws2 = XLSX.utils.json_to_sheet(dpagos);
  ws2["!cols"] = [{ wch: 14 }, { wch: 22 }, { wch: 14 }, { wch: 12 }, { wch: 28 }];
  XLSX.utils.book_append_sheet(wb, ws2, "Pagos");
  const carniceros = [...new Set([
    ...db.pedidos.map(r => r.carnicero),
    ...db.pagos.map(r => r.carnicero),
  ].filter(Boolean))];
  const dsaldos = carniceros.map(c => {
    const debe   = db.pedidos.filter(r => r.carnicero === c).reduce((s, r) => s + (r.total || 0), 0);
    const pagado = db.pagos.filter(r => r.carnicero === c).reduce((s, r) => s + (r.monto || 0), 0);
    return { Carnicero: c, "Total Entregado $": debe, "Total Pagado $": pagado, "Saldo Pendiente $": debe - pagado };
  });
  const ws3 = XLSX.utils.json_to_sheet(dsaldos);
  ws3["!cols"] = [{ wch: 22 }, { wch: 20 }, { wch: 18 }, { wch: 20 }];
  XLSX.utils.book_append_sheet(wb, ws3, "Saldos");
  const filePath = path.join(__dirname, "registro_carne.xlsx");
  XLSX.writeFile(wb, filePath);
  return filePath;
}
// ─── Resumen semanal por carnicero ────────────────────────────────────────────
function resumenCarnicero(nombre) {
  const hoy   = new Date();
  const lunes = new Date(hoy);
  lunes.setDate(hoy.getDate() - ((hoy.getDay() + 6) % 7));
  lunes.setHours(0, 0, 0, 0);
  const pedidosSemana = db.pedidos.filter(r => {
    if (r.carnicero !== nombre) return false;
    const [d, m, y] = (r.fecha || "").split("/");
    const fecha = new Date(`${y}-${m}-${d}`);
    return fecha >= lunes;
  });
  const debe   = db.pedidos.filter(r => r.carnicero === nombre).reduce((s, r) => s + (r.total || 0), 0);
  const pagado = db.pagos.filter(r => r.carnicero === nombre).reduce((s, r) => s + (r.monto || 0), 0);
  const saldo  = debe - pagado;
  if (pedidosSemana.length === 0 && saldo === 0) return null;
  let msg = `🥩 *Resumen semanal*\n\n`;
  if (pedidosSemana.length > 0) {
    msg += `*Entregas esta semana:*\n`;
    for (const p of pedidosSemana) {
      msg += `• ${p.fecha} — ${p.cantidad} media/s ${p.tipo} — ${p.kg} kg — ${formatARS(p.total)}\n`;
    }
    msg += `\n`;
  }
  msg += `*Saldo pendiente: ${formatARS(saldo)}*\n`;
  msg += `\nPagos: transferencia o cheque. Cualquier consulta escribile al patrón.`;
  return msg;
}
// ─── Webhook WhatsApp ─────────────────────────────────────────────────────────
app.post("/webhook", async (req, res) => {
  res.sendStatus(200);
  const from = req.body.From;
  const body = (req.body.Body || "").trim();
  if (!body) return;
  if (from !== PAPA_NUMBER) return;
  try {
    const intent = await callClaude(SYSTEM_DETECT, body);
    if (intent === "pedido") {
      const text    = await callClaude(SYSTEM_PEDIDO, body);
      const parsed  = JSON.parse(text.replace(/```json|```/g, "").trim());
      const nuevos  = parsed.map((r, i) => ({
        id: Date.now() + i, ...r,
        total: r.kg && r.precio_kg ? r.kg * r.precio_kg : null,
      }));
      db.pedidos.push(...nuevos);
      saveDB(db);
      let respuesta = `✅ *Pedido registrado:*\n`;
      for (const p of nuevos) {
        respuesta += `• ${p.carnicero} — ${p.cantidad} media/s ${p.tipo} — ${p.kg} kg — ${formatARS(p.total)}\n`;
      }
      await sendWhatsApp(PAPA_NUMBER, respuesta);
    } else if (intent === "pago") {
      const text   = await callClaude(SYSTEM_PAGO, body);
      const parsed = JSON.parse(text.replace(/```json|```/g, "").trim());
      const nuevos = parsed.map((r, i) => ({ id: Date.now() + i, ...r }));
      db.pagos.push(...nuevos);
      saveDB(db);
      let respuesta = `✅ *Pago registrado:*\n`;
      for (const p of nuevos) {
        respuesta += `• ${p.carnicero} — ${formatARS(p.monto)} — ${p.tipo_pago}`;
        if (p.nota) respuesta += ` ⚠️ *${p.nota.toUpperCase()}*`;
        respuesta += `\n`;
      }
      const problemas = nuevos.filter(p => p.nota && p.nota.trim() !== "");
      if (problemas.length > 0) {
        respuesta += `\n⚠️ *ATENCIÓN:* Hay cheques con problema, revisalos.`;
      }
      await sendWhatsApp(PAPA_NUMBER, respuesta);
    } else if (intent === "saldo") {
      const nombre = await callClaude(SYSTEM_SALDO, body);
      const debe   = db.pedidos.filter(r => r.carnicero === nombre).reduce((s, r) => s + (r.total || 0), 0);
      const pagado = db.pagos.filter(r => r.carnicero === nombre).reduce((s, r) => s + (r.monto || 0), 0);
      const saldo  = debe - pagado;
      await sendWhatsApp(PAPA_NUMBER,
        `📊 *${nombre}*\nTotal entregado: ${formatARS(debe)}\nTotal pagado: ${formatARS(pagado)}\nSaldo pendiente: ${formatARS(saldo)}`
      );
    } else if (intent === "excel") {
      const filePath = generarExcel();
      await sendWhatsApp(PAPA_NUMBER,
        `📥 Excel generado con ${db.pedidos.length} pedidos y ${db.pagos.length} pagos.\n\nDescargalo en: ${process.env.RAILWAY_STATIC_URL || "tu-url.railway.app"}/excel`
      );
    } else {
      await sendWhatsApp(PAPA_NUMBER,
        `Hola! Podés decirme:\n• Una entrega: "La Porteña 2 medias cerdo 100kg a 10600"\n• Un pago: "Dante pagó 50000 por transferencia"\n• Un saldo: "Cuánto debe La Porteña"\n• El Excel: "mandame el excel"`
      );
    }
  } catch (err) {
    console.error("Error en webhook:", err);
    try {
      await sendWhatsApp(PAPA_NUMBER, "Hubo un error procesando el mensaje. Intentá de nuevo.");
    } catch (sendErr) {
      console.error("Error al notificar falla al usuario:", sendErr);
    }
  }
});
// ─── Endpoint para descargar Excel ───────────────────────────────────────────
app.get("/excel", (req, res) => {
  const filePath = generarExcel();
  res.download(filePath, "registro_carne.xlsx");
});
// ─── Health check ─────────────────────────────────────────────────────────────
app.get("/", (req, res) => res.send("OK"));
// ─── Cron: lunes 12:00 hora Argentina ────────────────────────────────────────
cron.schedule("0 12 * * 1", async () => {
  console.log("Enviando resúmenes semanales...");
  for (const [nombre, numero] of Object.entries(CARNICEROS)) {
    try {
      const msg = resumenCarnicero(nombre);
      if (msg) {
        await sendWhatsApp(numero, msg);
        console.log(`Resumen enviado a ${nombre}`);
      }
    } catch (err) {
      console.error(`Error enviando resumen a ${nombre}:`, err);
    }
  }
}, { timezone: "America/Argentina/Buenos_Aires" });
// ─── Handlers globales ────────────────────────────────────────────────────────
process.on("unhandledRejection", (reason) => {
  console.error("UnhandledRejection — el servidor sigue corriendo:", reason);
});
process.on("uncaughtException", (err) => {
  console.error("UncaughtException — el servidor sigue corriendo:", err);
});
// ─── Start ────────────────────────────────────────────────────────────────────
const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`Servidor corriendo en puerto ${PORT}`));
