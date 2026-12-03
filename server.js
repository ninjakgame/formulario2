require("dotenv").config();
const express = require("express"), path = require("path");
const { MongoClient, ObjectId } = require("mongodb");
const ExcelJS = require("exceljs");
const PDFDocument = require("pdfkit");
const PORT = process.env.PORT || 3000;
const SENHA = process.env.ADMIN_SENHA || "admin123"; // troque via variável de ambiente

// Edite as perguntas aqui.
// tipo: "opcao" (escolha única), "multi" (várias escolhas) ou "texto" (resposta livre)
// dica: aparece para a pessoa depois que ela responde. exclusivo: opção que cancela as outras (multi).
const PERGUNTAS = [
  { id: "auto_q1", tipo: "opcao", t: "Como você se considera atualmente?",
    ops: ["Uma pessoa determinada", "Uma pessoa em desenvolvimento", "Uma pessoa insegura", "Uma pessoa motivada", "Ainda estou me conhecendo"],
    dica: "O autoconhecimento começa com uma visão sincera de quem você é hoje." },
  { id: "auto_q2", tipo: "opcao", t: "Qual é sua maior prioridade neste momento?",
    ops: ["Crescimento profissional", "Desenvolvimento pessoal", "Estabilidade financeira", "Formação acadêmica", "Realização de sonhos pessoais"],
    dica: "Reconhecer suas prioridades ajuda a direcionar seu tempo e suas escolhas." },
  { id: "auto_q3", tipo: "opcao", t: "Você acredita que conhece suas principais habilidades?",
    ops: ["Sim, conheço bem minhas habilidades", "Conheço algumas", "Tenho dúvidas sobre minhas capacidades", "Ainda preciso descobrir minhas habilidades"],
    dica: "Suas habilidades podem ser desenvolvidas. Identificar seus pontos fortes é um passo importante." },
  { id: "auto_q4", tipo: "opcao", t: "O que mais motiva você a buscar seus objetivos?",
    ops: ["Família", "Realização pessoal", "Independência financeira", "Crescimento profissional", "Realização de sonhos"],
    dica: "Ter clareza sobre suas motivações pode ajudar a manter o foco." },
  { id: "auto_q5", tipo: "opcao", t: "Como você costuma lidar com os desafios?",
    ops: ["Enfrento com determinação", "Procuro ajuda quando necessário", "Tento resolver sozinho", "Tenho dificuldade para enfrentá-los", "Costumo desistir diante das dificuldades"],
    dica: "Enfrentar desafios também envolve reconhecer quando pedir ajuda." },
  { id: "auto_q6", tipo: "opcao", t: "Você costuma planejar seu futuro?",
    ops: ["Sim, tenho objetivos definidos", "Tenho alguns planos", "Penso no futuro, mas não me planejo", "Ainda não tenho objetivos definidos"],
    dica: "Transformar sonhos em metas e etapas pode tornar o futuro mais alcançável." },
  { id: "auto_q7", tipo: "opcao", t: "Você acredita que está no caminho certo para alcançar seus objetivos?",
    ops: ["Sim", "Parcialmente", "Não", "Ainda não sei"],
    dica: "Reavaliar o caminho faz parte do processo de crescimento." },
  { id: "auto_q8", tipo: "opcao", t: "Como você se imagina daqui a cinco anos?",
    ops: ["Com estabilidade profissional", "Realizado financeiramente", "Com formação acadêmica concluída", "Empreendendo ou tendo meu próprio negócio", "Ainda estou definindo meu futuro"],
    dica: "Visualizar onde deseja chegar ajuda a pensar nos passos que pode começar a dar hoje." },
  { id: "auto_q9", tipo: "texto", t: "Quais são os principais objetivos que você deseja alcançar nos próximos anos?",
    dica: "Pense em objetivos pessoais, profissionais, acadêmicos ou financeiros. Escreva com suas próprias palavras." },
  { id: "auto_q10", tipo: "texto", t: "Se você pudesse mudar algo na sua vida hoje para se aproximar do futuro que deseja, o que mudaria e por quê?",
    dica: "Reflita sobre uma atitude, hábito ou decisão que poderia aproximar você dos seus objetivos." }
];

// Persistência obrigatória no MongoDB (local ou MongoDB Atlas).
let col = null;
let mongoClient = null;

async function iniciar() {
  const uri = process.env.MONGODB_URI;
  if (!uri) {
    throw new Error("MONGODB_URI não configurada. Crie o arquivo .env ou configure a variável no Render.");
  }
  mongoClient = new MongoClient(uri, { serverSelectionTimeoutMS: 10000 });
  await mongoClient.connect();
  const db = mongoClient.db(process.env.MONGODB_DB || "questionario_autoconhecimento");
  col = db.collection("respostas");
  await col.createIndex({ ts: -1 });
  console.log("MongoDB conectado. Banco: " + db.databaseName + " | Coleção: respostas");
}

const todas = async () =>
  col.find({}).sort({ ts: 1 }).toArray();

async function salvar(r) {
  await col.insertOne(r);
}

function resumo(rs) {
  const atuais = rs.filter(r => r.a && Object.prototype.hasOwnProperty.call(r.a, "auto_q1"));
  return {
    total: atuais.length,
    perguntas: PERGUNTAS.map(q => {
      const base = { id: q.id, t: q.t, tipo: q.tipo };
      if (q.tipo === "texto")
        return { ...base, textos: atuais.filter(r => r.a[q.id]).slice(-30).reverse().map(r => r.a[q.id]) };
      const c = Object.create(null); q.ops.forEach(o => c[o] = 0);
      atuais.forEach(r => { const x = r.a[q.id]; (Array.isArray(x) ? x : [x]).forEach(v => { if (v in c) c[v]++; }); });
      return { ...base, contagem: c, respondentes: atuais.filter(r => r.a[q.id] != null).length };
    }),
    recentes: atuais.slice(-5).reverse().map(r => ({ ts: r.ts, v: r.a[PERGUNTAS[0].id], nome: r.nome }))
  };
}

const app = express();
app.set("trust proxy", 1);
app.use(express.json({ limit: "20kb" }));

function auth(req, res, next) {
  const d = Buffer.from((req.headers.authorization || "").split(" ")[1] || "", "base64").toString();
  if (d.slice(d.indexOf(":") + 1) === SENHA) return next();
  res.set("WWW-Authenticate", 'Basic realm="Painel"').status(401).send("Acesso restrito");
}

// Limite simples por IP: 20 envios por hora
const envios = new Map();
function limite(req, res, next) {
  const agora = Date.now(), l = (envios.get(req.ip) || []).filter(t => agora - t < 3600000);
  if (l.length >= 20) return res.status(429).json({ erro: "Muitas tentativas. Tente mais tarde." });
  l.push(agora); envios.set(req.ip, l); next();
}

const clientes = [];
async function transmitir() {
  const msg = `data: ${JSON.stringify(resumo(await todas()))}\n\n`;
  clientes.forEach(c => c.write(msg));
}

app.get("/api/perguntas", (req, res) => res.json(PERGUNTAS));

app.post("/api/responder", limite, async (req, res) => {
  const nome = typeof req.body?.nome === "string" ? req.body.nome.trim().slice(0, 120) : "";
  if (nome.length < 2)
    return res.status(400).json({ erro: "Informe seu nome completo." });
  const a = {}, b = (req.body && req.body.a) || {}, erro = () => res.status(400).json({ erro: "Responda todas as perguntas obrigatórias." });
  for (const q of PERGUNTAS) {
    const v = b[q.id];
    if (q.tipo === "opcao") { if (!q.ops.includes(v)) return erro(); a[q.id] = v; }
    else if (q.tipo === "multi") {
      if (!Array.isArray(v) || !v.length || !v.every(x => q.ops.includes(x))) return erro();
      a[q.id] = [...new Set(v)];
    } else if (q.tipo === "texto") {
      if (typeof v !== "string" || !v.trim()) return erro();
      a[q.id] = v.trim().slice(0, 500);
    }
  }
  const registro = { nome, a, ts: Date.now() };
  await salvar(registro);
  transmitir();
  res.json({ ok: true });
});

app.get("/api/resultados", auth, async (req, res) => res.json(resumo(await todas())));

app.get("/api/pessoas", auth, async (req, res) => {
  const rs = await todas();
  res.json(rs.map(r => ({ id: String(r._id), nome: r.nome || "", ts: r.ts })));
});

// Buscar todos os dados de uma participação para preencher a edição.
app.get("/api/pessoas/:id", auth, async (req, res) => {
  try {
    if (!ObjectId.isValid(req.params.id)) return res.status(400).json({ erro: "Participante inválido." });
    const pessoa = await col.findOne({ _id: new ObjectId(req.params.id) });
    if (!pessoa) return res.status(404).json({ erro: "Participante não encontrado." });
    res.json({ id: String(pessoa._id), nome: pessoa.nome || "", ts: pessoa.ts, a: pessoa.a || {} });
  } catch (error) {
    console.error("Erro ao buscar participante:", error);
    res.status(500).json({ erro: "Não foi possível carregar os dados do participante." });
  }
});

// Salvar nome e todas as respostas editadas.
app.patch("/api/pessoas/:id", auth, async (req, res) => {
  try {
    if (!ObjectId.isValid(req.params.id)) return res.status(400).json({ erro: "Participante inválido." });
    const nome = typeof req.body?.nome === "string" ? req.body.nome.trim().slice(0, 120) : "";
    if (nome.length < 2) return res.status(400).json({ erro: "Informe o nome completo." });
    const entrada = req.body?.a || {}, a = {};
    for (const q of PERGUNTAS) {
      const v = entrada[q.id];
      if (q.tipo === "opcao") {
        if (!q.ops.includes(v)) return res.status(400).json({ erro: `Responda corretamente: ${q.t}` });
        a[q.id] = v;
      } else if (q.tipo === "multi") {
        if (!Array.isArray(v) || !v.length || !v.every(x => q.ops.includes(x)))
          return res.status(400).json({ erro: `Responda corretamente: ${q.t}` });
        a[q.id] = [...new Set(v)];
      } else if (q.tipo === "texto") {
        if (typeof v !== "string" || !v.trim())
          return res.status(400).json({ erro: `Preencha: ${q.t}` });
        a[q.id] = v.trim().slice(0, 500);
      }
    }
    const result = await col.updateOne({ _id: new ObjectId(req.params.id) }, { $set: { nome, a } });
    if (!result.matchedCount) return res.status(404).json({ erro: "Participante não encontrado." });
    transmitir();
    res.json({ ok: true });
  } catch (error) {
    console.error("Erro ao editar participante:", error);
    res.status(500).json({ erro: "Não foi possível editar o participante." });
  }
});

// Excluir uma resposta/participação permanentemente.
app.delete("/api/pessoas/:id", auth, async (req, res) => {
  try {
    if (!ObjectId.isValid(req.params.id)) return res.status(400).json({ erro: "Participante inválido." });
    const result = await col.deleteOne({ _id: new ObjectId(req.params.id) });
    if (!result.deletedCount) return res.status(404).json({ erro: "Participante não encontrado." });
    transmitir();
    res.json({ ok: true });
  } catch (error) {
    console.error("Erro ao excluir participante:", error);
    res.status(500).json({ erro: "Não foi possível excluir o participante." });
  }
});

// Importar participantes de uma planilha Excel para a mesma coleção do MongoDB.
app.post("/api/importar/excel", auth, express.raw({ type: "application/octet-stream", limit: "10mb" }), async (req, res) => {
  try {
    if (!Buffer.isBuffer(req.body) || !req.body.length)
      return res.status(400).json({ erro: "Selecione um arquivo Excel (.xlsx)." });
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(req.body);
    const ws = wb.getWorksheet("Respostas") || wb.worksheets[0];
    if (!ws || ws.rowCount < 2)
      return res.status(400).json({ erro: 'A planilha precisa ter uma linha de cabeçalho e pelo menos um participante.' });
    const normalizar = v => String(v == null ? "" : v).normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().replace(/\s+/g, " ").trim();
    const cabecalhos = new Map();
    ws.getRow(1).eachCell((cell, col) => cabecalhos.set(normalizar(cell.value), col));
    const colunaNome = cabecalhos.get(normalizar("Nome do participante"));
    const colunasPerguntas = PERGUNTAS.map((q, i) => cabecalhos.get(normalizar(`Pergunta ${i + 1}: ${q.t}`)));
    if (!colunaNome || colunasPerguntas.some(c => !c))
      return res.status(400).json({ erro: 'Cabeçalhos não reconhecidos. Use o modelo baixado em “Exportar Excel” e preencha a aba “Respostas”, sem alterar os títulos das colunas.' });
    const registros = [], problemas = [];
    let duplicados = 0;
    // Compara o conteúdo completo (nome + todas as respostas), ignorando diferenças
    // de maiúsculas/minúsculas, acentos e espaços extras. Respostas diferentes
    // da mesma pessoa continuam podendo ser cadastradas como uma nova participação.
    const normalizarValor = v => String(v == null ? "" : v).normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "").toLocaleLowerCase("pt-BR").replace(/\s+/g, " ").trim();
    const assinatura = r => JSON.stringify([
      normalizarValor(r.nome),
      ...PERGUNTAS.map(q => {
        const v = r.a?.[q.id];
        return Array.isArray(v) ? v.map(normalizarValor).sort() : normalizarValor(v);
      })
    ]);
    const existentes = await col.find({}, { projection: { nome: 1, a: 1 } }).toArray();
    const assinaturasConhecidas = new Set(existentes.map(assinatura));
    for (let n = 2; n <= ws.rowCount; n++) {
      const row = ws.getRow(n);
      const nome = String(row.getCell(colunaNome).text || "").trim().slice(0, 120);
      const valoresLinha = colunasPerguntas.map(c => String(row.getCell(c).text || "").trim());
      if (!nome && valoresLinha.every(v => !v)) continue;
      if (nome.length < 2) { problemas.push(`Linha ${n}: nome ausente ou inválido.`); continue; }
      const a = {}; let erro = "";
      PERGUNTAS.forEach((q, i) => {
        const bruto = valoresLinha[i];
        if (q.tipo === "opcao") {
          if (!q.ops.includes(bruto)) erro = `Linha ${n}: resposta inválida ou vazia na pergunta ${i + 1}.`;
          else a[q.id] = bruto;
        } else if (q.tipo === "multi") {
          const itens = bruto.split(";").map(x => x.trim()).filter(Boolean);
          if (!itens.length || !itens.every(x => q.ops.includes(x))) erro = `Linha ${n}: resposta inválida ou vazia na pergunta ${i + 1}.`;
          else a[q.id] = [...new Set(itens)];
        } else {
          if (!bruto) erro = `Linha ${n}: resposta vazia na pergunta ${i + 1}.`;
          else a[q.id] = bruto.slice(0, 500);
        }
      });
      if (erro) { problemas.push(erro); continue; }
      const registro = { nome, a, ts: Date.now() };
      const chave = assinatura(registro);
      if (assinaturasConhecidas.has(chave)) { duplicados++; continue; }
      assinaturasConhecidas.add(chave); // também evita duplicatas dentro do próprio Excel
      registros.push(registro);
      if (registros.length + problemas.length + duplicados > 500) break;
    }
    if (ws.rowCount > 501) return res.status(400).json({ erro: "Importe no máximo 500 linhas de participantes por arquivo." });
    if (registros.length) {
      await col.insertMany(registros);
      transmitir();
    }
    res.json({ ok: true, importados: registros.length, duplicados, ignorados: problemas.length, problemas: problemas.slice(0, 20), mensagem: registros.length ? "Novas participações adicionadas." : "Nenhuma informação nova encontrada. Os dados existentes foram preservados." });
  } catch (error) {
    console.error("Erro ao importar Excel:", error);
    res.status(400).json({ erro: "Não foi possível ler o Excel. Confira se o arquivo é .xlsx válido." });
  }
});

app.get("/api/exportar/excel", auth, async (req, res) => {
  try {
    const rs = await todas();
    const wb = new ExcelJS.Workbook();
    wb.creator = "Questionário - Quem sou eu e onde quero chegar?";
    wb.created = new Date();
    wb.modified = new Date();

    // Planilha principal: uma linha por participante e uma coluna por pergunta.
    const ws = wb.addWorksheet("Respostas", {
      views: [{ state: "frozen", ySplit: 1, xSplit: 2 }],
      pageSetup: { orientation: "landscape", fitToPage: true, fitToWidth: 1 }
    });
    ws.columns = [
      { header: "Nome do participante", key: "nome", width: 28 },
      { header: "Data e horário", key: "data", width: 22 },
      ...PERGUNTAS.map((q, i) => ({ header: `Pergunta ${i + 1}: ${q.t}`, key: q.id, width: 42 }))
    ];
    rs.forEach(r => {
      const row = {
        nome: r.nome || "",
        data: r.ts ? new Date(r.ts).toLocaleString("pt-BR", { timeZone: "America/Fortaleza" }) : ""
      };
      PERGUNTAS.forEach(q => {
        const value = r.a?.[q.id];
        row[q.id] = Array.isArray(value) ? value.join("; ") : (value == null ? "" : String(value));
      });
      ws.addRow(row);
    });
    const header = ws.getRow(1);
    header.font = { bold: true, color: { argb: "FFFFFFFF" }, size: 11 };
    header.alignment = { vertical: "middle", horizontal: "center", wrapText: true };
    header.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF344054" } };
    header.height = 42;
    ws.eachRow((row, rowNumber) => {
      if (rowNumber > 1) {
        row.alignment = { vertical: "top", wrapText: true };
        row.height = 32;
        if (rowNumber % 2 === 0) {
          row.eachCell(cell => { cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF2F4F7" } }; });
        }
      }
    });
    ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: ws.columnCount } };

    // Segunda planilha: visão geral das respostas objetivas.
    const resumoWs = wb.addWorksheet("Resumo");
    resumoWs.columns = [
      { header: "Pergunta", key: "pergunta", width: 62 },
      { header: "Alternativa", key: "alternativa", width: 58 },
      { header: "Quantidade", key: "quantidade", width: 16 },
      { header: "Percentual", key: "percentual", width: 16 }
    ];
    resumoWs.addRow({ pergunta: "Total de participantes", alternativa: "", quantidade: rs.length, percentual: "100%" });
    PERGUNTAS.forEach((q, i) => {
      if (q.tipo === "texto") return;
      const contagem = {};
      q.ops.forEach(op => contagem[op] = 0);
      rs.forEach(r => {
        const value = r.a?.[q.id];
        (Array.isArray(value) ? value : [value]).forEach(op => {
          if (Object.prototype.hasOwnProperty.call(contagem, op)) contagem[op]++;
        });
      });
      const total = rs.filter(r => r.a?.[q.id] != null).length;
      Object.entries(contagem).forEach(([alternativa, quantidade], index) => {
        resumoWs.addRow({
          pergunta: index === 0 ? `${i + 1}. ${q.t}` : "",
          alternativa,
          quantidade,
          percentual: total ? `${(quantidade / total * 100).toFixed(1).replace(".", ",")}%` : "0%"
        });
      });
    });
    resumoWs.getRow(1).font = { bold: true, color: { argb: "FFFFFFFF" } };
    resumoWs.getRow(1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF344054" } };
    resumoWs.getRow(1).alignment = { vertical: "middle", horizontal: "center", wrapText: true };
    resumoWs.getRow(1).height = 28;
    resumoWs.views = [{ state: "frozen", ySplit: 1 }];
    resumoWs.autoFilter = { from: "A1", to: `D${Math.max(1, resumoWs.rowCount)}` };
    resumoWs.eachRow((row, rowNumber) => {
      if (rowNumber > 1) row.alignment = { vertical: "top", wrapText: true };
    });

    const buffer = await wb.xlsx.writeBuffer();
    const filename = `respostas-questionario-${new Date().toISOString().slice(0, 10)}.xlsx`;
    res.status(200);
    res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
    res.setHeader("Content-Disposition", `attachment; filename="${filename}"`);
    res.setHeader("Content-Length", buffer.length);
    res.setHeader("Cache-Control", "no-store");
    res.end(Buffer.from(buffer));
  } catch (error) {
    console.error("Erro ao exportar Excel:", error);
    if (!res.headersSent) res.status(500).json({ erro: "Não foi possível gerar o arquivo Excel. Tente novamente." });
    else res.end();
  }
});

app.get("/api/exportar/pdf", auth, async (req, res) => {
  const rs = await todas();
  res.setHeader("Content-Type", "application/pdf");
  res.setHeader("Content-Disposition", "attachment; filename=respostas-questionario.pdf");
  const doc = new PDFDocument({ size: "A4", margin: 45, bufferPages: true });
  doc.pipe(res);
  doc.fontSize(18).fillColor("#3730a3").text("Respostas do questionário", { align: "center" });
  doc.moveDown(0.3).fontSize(10).fillColor("#555").text("Quem sou eu e onde quero chegar?", { align: "center" });
  doc.moveDown();
  doc.fontSize(10).fillColor("#111").text(`Total de participantes: ${rs.length}`);
  rs.forEach((r, idx) => {
    if (doc.y > 700) doc.addPage();
    doc.moveDown(0.8).fontSize(12).fillColor("#7c3aed").text(`${idx + 1}. ${r.nome || "Sem nome"}`);
    doc.text(`Data: ${r.ts ? new Date(r.ts).toLocaleString("pt-BR") : ""}`);
    PERGUNTAS.forEach((q, i) => {
      const v = r.a?.[q.id];
      doc.moveDown(0.25).fontSize(9).fillColor("#3730a3").text(`${i + 1}. ${q.t}`);
      doc.fontSize(9).fillColor("#222").text(Array.isArray(v) ? v.join(", ") : (v || "Não respondida"));
    });
    doc.moveDown(0.5).strokeColor("#ddd").moveTo(45, doc.y).lineTo(550, doc.y).stroke();
  });
  doc.end();
});

app.get("/api/stream", auth, async (req, res) => {
  res.set({ "Content-Type": "text/event-stream", "Cache-Control": "no-cache", Connection: "keep-alive" });
  res.flushHeaders();
  clientes.push(res);
  res.write(`data: ${JSON.stringify(resumo(await todas()))}\n\n`);
  const hb = setInterval(() => res.write(": ping\n\n"), 25000);
  req.on("close", () => { clearInterval(hb); clientes.splice(clientes.indexOf(res), 1); });
});

app.get("/admin", auth, (req, res) => res.sendFile(path.join(__dirname, "private", "admin.html")));
app.use(express.static(path.join(__dirname, "public")));

iniciar()
  .then(() => app.listen(PORT, () => console.log("Servidor rodando na porta " + PORT)))
  .catch(e => {
    console.error("Falha ao iniciar:", e.message);
    process.exit(1);
  });

process.on("SIGTERM", async () => {
  if (mongoClient) await mongoClient.close();
  process.exit(0);
});
