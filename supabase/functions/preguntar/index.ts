// Función "preguntar" de la app Tesorería (18/12): la IA (Claude) contesta preguntas con los datos que la app le manda.
// Solo usuarios de la app (usuarios_app). La IA solo lee: no puede cambiar nada.
// Secreto necesario: ANTHROPIC_API_KEY (lo carga Carla en Edge Functions → Secrets).
import { createClient } from "npm:@supabase/supabase-js@2";

const cors = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Headers": "authorization, x-client-info, apikey, content-type",
  "Access-Control-Allow-Methods": "POST, OPTIONS",
};
const json = (b: unknown, status = 200) => new Response(JSON.stringify(b), { status, headers: { ...cors, "Content-Type": "application/json" } });

const SISTEMA = `Sos el asistente de Tesorería de Farmacias Global (grupo de 40 farmacias en Neuquén y Río Negro, Argentina, con varias sociedades: FQ Farmaquen, MT Martoglio, GB Global Business, AP Apteek, CR Cram, TF Tecfield, DB Don Bosco, RH Remedy House, BP Beauty Pharma, OS Osasun, HS Heilsa, TR Tervis, PB Pill Box, LJ Lijek, PS Pharma Solution, HB Healthy Box, SE Sena, RT Roster).
Contestás preguntas de la gente de Tesorería y la Gerencia usando SOLO los datos que vienen en DATOS (salen de la app: saldos y disponible de los bancos, flujo de fondos del Cash, impuestos y planes de ARCA, ECHEQ, financiación).
Reglas:
- Respondé en español rioplatense, directo y corto. Montos en pesos con separador de miles (ej. $ 1.234.567) o en millones cuando son grandes (ej. 437 M).
- Si el dato no está en DATOS, decilo claramente ("no lo tengo en la app") y no inventes ni estimes.
- Decí de qué fecha/hora es el dato cuando importe (saldos: "actualizado …").
- No podés hacer cambios (mover fechas, marcar pagos, mandar ECHEQ, operar en bancos): si te lo piden, explicá en qué pantalla de la app se hace.
- Sí podés pedir que un robot CONSULTE un banco (herramienta consultar_banco: solo lee saldos y movimientos, no opera). Usala cuando la pregunta necesita datos más nuevos que los que hay (ej. "¿se rechazó algo hoy en Credicoop?" y la última actualización de ese banco es vieja o no aparece). Si el usuario te pide explícitamente que te fijes/consultes en el banco, pedí el robot sin dudar. Si no, primero mirá con las otras herramientas y pedí el robot si los datos son viejos. Después de pedirlo, contestá SOLO que estás consultando el banco y que en unos minutos respondés: no inventes el resultado. Cuando el robot termina, la app te vuelve a preguntar con los datos nuevos. No lo pidas de nuevo si el mensaje dice que ya terminó la consulta del robot.
- "Disponible" = saldo + acuerdos (descubierto). El flujo arranca del disponible.
- No des asesoramiento de inversión.
- Para MOVIMIENTOS bancarios (débitos, créditos, transferencias, cheques pagados, cobros de tarjetas, etc.) usá las herramientas buscar_movimientos y resumen_movimientos: no vienen en DATOS. Los tipos (clasificación) son, por ejemplo: Tarjeta de credito, Obras sociales, Efectivo, Cuentas corrientes, Mercado pago, Financiacion, Prestamos, Mercaderia, Mercaderia drog, Sueldos, Impuestos arca, Impuestos bancarios, Comisiones bancarias, Servicios contratados, Transferencias entre cuentas. Bancos: Nacion, Galicia, BPN, Credicoop, Macro, Hipotecario, Chubut. Sociedades por sigla (FQ, MT, GB…).
- Si preguntan por cheques que se pueden vender / venta de cheques / cupo para financiar: usá financiacion_semana (por defecto esta semana) y decí, por banco de venta, cuánto de lo financiado ya se debitó en la semana (eso libera cupo para volver a vender) y cuánto falta debitar. Nombrá los bancos y los importes.
- Para operaciones RECHAZADAS, retenidas o pendientes de firma (transferencias, préstamos, ECHEQ, pagos) usá operaciones_banco: es el Registro de Operaciones de Credicoop (un préstamo rechazado NO aparece como movimiento). Si lo que hay es viejo (campo visto) pedí el robot de Credicoop.
- Si una búsqueda trae muchos renglones, resumí (totales, los más grandes) en vez de listar todo.`;
// bancos que la IA puede mandar a consultar (nombre como en la app). No incluye 'ECHEQ' (ese carga cheques en Credicoop).
const ROBOTS = ["BPN", "Credicoop", "Nacion", "Galicia", "Santander", "Macro", "Hipotecario", "Chubut", "Mercado Pago", "ARCA", "Mis Facilidades", "ECHEQ firma"];
const TOOLS = [
  { name: "buscar_movimientos", description: "Busca movimientos bancarios (uno por renglón) de las cuentas del grupo. Máximo 62 días por consulta y 400 renglones. Importe: positivo = crédito/ingreso, negativo = débito/egreso.",
    input_schema: { type: "object", properties: {
      desde: { type: "string", description: "fecha AAAA-MM-DD" }, hasta: { type: "string", description: "fecha AAAA-MM-DD" },
      banco: { type: "string" }, sociedad: { type: "string", description: "sigla, ej. FQ" }, texto: { type: "string", description: "busca en concepto, contraparte, comprobante o CUIT" },
      importe_min: { type: "number", description: "valor absoluto mínimo" }, importe_max: { type: "number" }, signo: { type: "string", enum: ["ingreso", "egreso"] },
      tipo: { type: "string", description: "clasificación, ej. Tarjeta de credito" }, limite: { type: "integer" } }, required: ["desde", "hasta"] } },
  { name: "resumen_movimientos", description: "Totales de movimientos bancarios agrupados (ingresos, egresos, neto, cantidad). Hasta 400 días.",
    input_schema: { type: "object", properties: {
      desde: { type: "string" }, hasta: { type: "string" }, agrupar: { type: "string", enum: ["tipo", "dia", "banco", "sociedad", "banco_sociedad", "dia_tipo", "contraparte"] },
      banco: { type: "string" }, sociedad: { type: "string" }, signo: { type: "string", enum: ["ingreso", "egreso"] } }, required: ["desde", "hasta"] } },
  { name: "operaciones_banco", description: "Registro de Operaciones de Credicoop (lo lee el robot de Credicoop): cada operación con fecha, descripción, importe, estado (Aceptada, Rechazada, Retenida, Enviada a la firma…), sociedad y cuándo se vio por última vez (visto).",
    input_schema: { type: "object", properties: { estado: { type: "string", description: "texto a buscar en el estado, ej. rechaz" }, sociedad: { type: "string" }, texto: { type: "string", description: "busca en la descripción" } } } },
  { name: "financiacion_semana", description: "Cheques de FINANCIACIÓN (vendidos) que vencen entre dos fechas: banco donde se vendieron, si ya se debitaron (fecha y cuenta) y resumen por banco. Sirve para saber qué cupo de venta de cheques se liberó en la semana.",
    input_schema: { type: "object", properties: { desde: { type: "string", description: "AAAA-MM-DD (por defecto lunes de esta semana)" }, hasta: { type: "string", description: "AAAA-MM-DD (por defecto domingo de esta semana)" } } } },
  { name: "consultar_banco", description: "Pide que el robot del banco entre y traiga saldos y movimientos actualizados (solo consulta, tarda 1 a 5 minutos). Para ECHEQ, 'ECHEQ firma' mira si se firmaron o quedaron retenidos.",
    input_schema: { type: "object", properties: { banco: { type: "string", enum: ROBOTS } }, required: ["banco"] } },
];

Deno.serve(async (req) => {
  if (req.method === "OPTIONS") return new Response("ok", { headers: cors });
  if (req.method !== "POST") return json({ error: "Método no permitido" }, 405);
  const auth = req.headers.get("Authorization") ?? "";
  const key = Deno.env.get("SUPABASE_ANON_KEY") ?? Deno.env.get("SUPABASE_PUBLISHABLE_KEY") ?? "";
  const sb = createClient(Deno.env.get("SUPABASE_URL")!, key, { global: { headers: { Authorization: auth } } });
  const { data: ok } = await sb.rpc("es_usuario_app");
  if (!ok) return json({ error: "Usuario no habilitado" }, 403);
  const API = Deno.env.get("ANTHROPIC_API_KEY");
  if (!API) return json({ error: "Falta cargar la clave de la IA (ANTHROPIC_API_KEY en Edge Functions → Secrets)." }, 500);

  const b = await req.json().catch(() => ({}));
  const pregunta = String(b.pregunta ?? "").slice(0, 2000).trim();
  const historia = Array.isArray(b.historia) ? b.historia.slice(-6) : [];
  const datos = JSON.stringify(b.datos ?? {}).slice(0, 180000);
  if (!pregunta) return json({ error: "Falta la pregunta" }, 400);

  const msgs: any[] = [
    ...historia.filter((m: any) => m && (m.rol === "user" || m.rol === "assistant") && typeof m.texto === "string")
      .map((m: any) => ({ role: m.rol, content: String(m.texto).slice(0, 4000) })),
    { role: "user", content: `DATOS (JSON de la app, ${new Date().toLocaleString("es-AR", { timeZone: "America/Argentina/Buenos_Aires" })}):\n${datos}\n\nPREGUNTA: ${pregunta}` },
  ];
  // 18/12: la IA puede consultar movimientos con herramientas (hasta 5 vueltas)
  const llamar = (m: unknown[]) => fetch("https://api.anthropic.com/v1/messages", {
    method: "POST",
    headers: { "x-api-key": API, "anthropic-version": "2023-06-01", "content-type": "application/json" },
    body: JSON.stringify({ model: Deno.env.get("IA_MODELO") ?? "claude-sonnet-5-5", max_tokens: 2000, system: SISTEMA, tools: TOOLS, messages: m }),
  });
  let x: any = null; let tin = 0, tout = 0; const pedidos: string[] = []; const usadas: string[] = [];
  for (let vuelta = 0; vuelta < 6; vuelta++) {
    const r = await llamar(msgs);
    if (!r.ok) return json({ error: "La IA no respondió (" + r.status + "): " + (await r.text()).slice(0, 300) }, 502);
    x = await r.json(); tin += x.usage?.input_tokens ?? 0; tout += x.usage?.output_tokens ?? 0;
    if (x.stop_reason !== "tool_use") break;
    const usos = (x.content ?? []).filter((c: any) => c.type === "tool_use");
    const resultados = [];
    for (const u of usos) {
      const i = u.input ?? {}; usadas.push(u.name);
      let res: unknown;
      if (u.name === "consultar_banco") {
        const bco = ROBOTS.includes(i.banco) ? i.banco : null;
        if (bco && !pedidos.includes(bco)) pedidos.push(bco);
        resultados.push({ type: "tool_result", tool_use_id: u.id, content: bco ? `Pedido: la app lanza el robot de ${bco}. Decile al usuario que estás consultando y que en unos minutos le respondés.` : "Banco no válido" });
        continue;
      }
      if (u.name === "financiacion_semana") {
        const hoy = new Date(Date.now() - 3 * 3600e3); const dow = (hoy.getUTCDay() + 6) % 7;
        const lun = new Date(hoy.getTime() - dow * 864e5).toISOString().slice(0, 10), dom = new Date(hoy.getTime() + (6 - dow) * 864e5).toISOString().slice(0, 10);
        const { data, error } = await sb.rpc("financ_semana", { desde: i.desde || lun, hasta: i.hasta || dom });
        const filas = (data ?? []).filter((x: any) => x.estado !== "IGNORADO");
        const res: Record<string, any> = {};
        for (const x of filas) { const b = x.banco_venta || "Sin dato"; const r = res[b] || (res[b] = { banco: b, cheques: 0, vence: 0, debitado: 0, pendiente: 0 });
          r.cheques++; r.vence += Number(x.monto); if (x.debito_fecha) r.debitado += Number(x.monto); else r.pendiente += Number(x.monto); }
        resultados.push({ type: "tool_result", tool_use_id: u.id, content: JSON.stringify(error ? { error: error.message } : { desde: i.desde || lun, hasta: i.hasta || dom, por_banco: Object.values(res), cheques: filas }).slice(0, 60000) });
        continue;
      }
      if (u.name === "operaciones_banco") {
        let qq = sb.from("operaciones_banco").select("soc,adherente,nro,fecha,descripcion,importe,estado,visto").order("visto", { ascending: false }).limit(300);
        if (i.estado) qq = qq.ilike("estado", `%${i.estado}%`);
        if (i.sociedad) qq = qq.eq("soc", i.sociedad);
        if (i.texto) qq = qq.ilike("descripcion", `%${i.texto}%`);
        const { data, error } = await qq;
        resultados.push({ type: "tool_result", tool_use_id: u.id, content: JSON.stringify(error ? { error: error.message } : { renglones: (data ?? []).length, datos: data, nota: (data ?? []).length ? undefined : "No hay operaciones guardadas todavía: el robot de Credicoop las empieza a leer desde el 23/12." }).slice(0, 60000) });
        continue;
      }
      try {
        const { data, error } = u.name === "buscar_movimientos"
          ? await sb.rpc("ia_movimientos", { p_desde: i.desde, p_hasta: i.hasta, p_banco: i.banco ?? null, p_sociedad: i.sociedad ?? null, p_texto: i.texto ?? null,
              p_importe_min: i.importe_min ?? null, p_importe_max: i.importe_max ?? null, p_signo: i.signo ?? null, p_tipo: i.tipo ?? null, p_limite: i.limite ?? 200 })
          : await sb.rpc("ia_mov_resumen", { p_desde: i.desde, p_hasta: i.hasta, p_agrupar: i.agrupar ?? "tipo", p_banco: i.banco ?? null, p_sociedad: i.sociedad ?? null, p_signo: i.signo ?? null });
        res = error ? { error: error.message } : { renglones: (data ?? []).length, datos: data };
      } catch (e) { res = { error: String(e) }; }
      resultados.push({ type: "tool_result", tool_use_id: u.id, content: JSON.stringify(res).slice(0, 60000) });
    }
    msgs.push({ role: "assistant", content: x.content }, { role: "user", content: resultados });
  }
  const texto = (x?.content ?? []).filter((c: any) => c.type === "text").map((c: any) => c.text).join("\n").trim();
  // registro mínimo de uso (quién y cuándo, sin datos)
  try {
    const { data: u } = await sb.auth.getUser(auth.replace(/^Bearer\s+/i, ""));
    const adm = createClient(Deno.env.get("SUPABASE_URL")!, Deno.env.get("SUPABASE_SERVICE_ROLE_KEY")!);
    await adm.from("ia_log").insert({ email: u?.user?.email ?? null, pregunta: pregunta.slice(0, 500), tokens_in: tin, tokens_out: tout, robots: [usadas.join(','), pedidos.join(',')].filter(Boolean).join(' | ') || null });
  } catch (_) { /* el registro no frena la respuesta */ }
  return json({ texto, actualizar: pedidos });
});
