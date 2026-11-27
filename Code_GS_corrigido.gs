const MP_ACCESS_TOKEN = "SEU_ACCESS_TOKEN_DE_PRODUCAO_AQUI";
const ADMIN_SENHA = "ContabeisAdmin2026";
const LINK_SITE_VERCEL = "https://rifa-da-virada-contabeis.vercel.app/";

const PRECO_UNITARIO = 3.00;
const PRECO_PAR = 5.00;
const SHEET_NUMEROS = "Numeros";
const SHEET_VENDAS = "Vendas";
const SHEET_VENDEDORES = "Vendedores";
const SHEET_PENDENCIAS = "Pendencias_Vendedores";
const SHEET_SORTEIOS = "Historico_Sorteios";

function calcularValorTotal(quantidade) {
  const pares = Math.floor(quantidade / 2);
  const avulso = quantidade % 2;
  return (pares * PRECO_PAR) + (avulso * PRECO_UNITARIO);
}

function inicializarPlanilhaSeNecessario(ss) {
  let sheetNum = ss.getSheetByName(SHEET_NUMEROS);
  if (!sheetNum) sheetNum = ss.insertSheet(SHEET_NUMEROS);
  if (sheetNum.getLastRow() === 0) {
    sheetNum.appendRow(["Numero", "Status", "Id_Venda", "Comprador_Email", "Data_Atualizacao"]);
  }
  if (sheetNum.getLastRow() === 1) {
    const iniciais = [];
    const agora = new Date();
    for (let i = 1; i <= 100; i++) {
      iniciais.push([String(i).padStart(3, '0'), "DISPONIVEL", "", "", agora]);
    }
    sheetNum.getRange(2, 1, 100, 5).setValues(iniciais);
    sheetNum.getRange(2, 1, 100, 1).setNumberFormat("@");
  }

  let sheetVendas = ss.getSheetByName(SHEET_VENDAS);
  if (!sheetVendas) sheetVendas = ss.insertSheet(SHEET_VENDAS);
  if (sheetVendas.getLastRow() === 0) {
    sheetVendas.appendRow(["Id_Venda", "Nome", "Email", "Telefone", "Numeros", "Valor_Total", "Status_Pagamento", "MP_Payment_ID", "Data"]);
  }

  let sheetVend = ss.getSheetByName(SHEET_VENDEDORES);
  if (!sheetVend) {
    sheetVend = ss.insertSheet(SHEET_VENDEDORES);
    sheetVend.appendRow(["ID_Vendedor", "Nome", "Senha_PIN", "Total_Arrecadado", "Total_Repassado", "Saldo_Pendente"]);
    sheetVend.appendRow(["VEND01", "Fabiano Silva", "1234", '=IFERROR(SUMIFS(Pendencias_Vendedores!F:F; Pendencias_Vendedores!B:B; A2); 0)', 0, "=D2-E2"]);
  }

  let sheetPend = ss.getSheetByName(SHEET_PENDENCIAS);
  if (!sheetPend) {
    sheetPend = ss.insertSheet(SHEET_PENDENCIAS);
    sheetPend.appendRow(["Id_Venda", "ID_Vendedor", "Nome_Vendedor", "Comprador", "Numeros", "Valor_Cobrado", "Status_Prestacao", "Data"]);
  }

  return sheetNum;
}

// 1. Endpoint GET
function doGet(e) {
  const parametros = (e && e.parameter) ? e.parameter : {};

  // API JSON do sorteio: consumida tanto pela Vercel quanto pelo Web App.
  if (parametros.acao === "dados_sorteio") {
    const resultado = obterParticipantesParaSorteio();
    return ContentService
      .createTextOutput(JSON.stringify(resultado))
      .setMimeType(ContentService.MimeType.JSON);
  }

  if (parametros.page === "vendedor") {
    return HtmlService.createHtmlOutputFromFile("Vendedor")
      .setTitle("Painel do Vendedor • Rifa da Virada")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  if (parametros.page === "admin") {
    return HtmlService.createHtmlOutputFromFile("Admin")
      .setTitle("Administração & Tesouraria • Rifa da Virada")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  if (parametros.page === "sorteio") {
    return HtmlService.createHtmlOutputFromFile("Sorteio")
      .setTitle("Sorteio Oficial • Rifa da Virada")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  // Endpoint original do quadro público de números.
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = inicializarPlanilhaSeNecessario(ss);
  const data = sheet.getDataRange().getValues();
  const numeros = [];

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] !== "") {
      numeros.push({
        numero: String(data[i][0]).padStart(3, "0"),
        status: String(data[i][1])
      });
    }
  }

  return ContentService
    .createTextOutput(JSON.stringify({
      status: "success",
      precoUnitario: PRECO_UNITARIO,
      precoPar: PRECO_PAR,
      numeros: numeros
    }))
    .setMimeType(ContentService.MimeType.JSON);
}

// 2. Endpoint POST
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.tryLock(15000);
  
  try {
    const postData = JSON.parse(e.postData.contents);
    
    if (postData.type === "payment" || (postData.action && postData.action.includes("payment"))) {
      const paymentId = postData.data ? postData.data.id : postData.id;
      processarWebhookMercadoPago(paymentId);
      return ContentService.createTextOutput(JSON.stringify({ status: "ok" })).setMimeType(ContentService.MimeType.JSON);
    }
    
    if (postData.acao === "criar_pagamento") {
      return criarCobrancaMercadoPago(postData);
    }

    if (postData.acao === "registrar_ganhador") {
      const novoHistorico = registrarGanhadorSorteio(postData.ganhador);
      return ContentService.createTextOutput(JSON.stringify({
        status: "success",
        historico: novoHistorico
      })).setMimeType(ContentService.MimeType.JSON);
    }
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ status: "error", message: err.toString() })).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

// =========================================================================
// FUNÇÕES CHAMADAS PELO PAINEL DO VENDEDOR (Vendedor.html)
// =========================================================================

function autenticarVendedor(usuarioDigitado, cpfDigitado) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  inicializarPlanilhaSeNecessario(ss);
  const sheetVend = ss.getSheetByName(SHEET_VENDEDORES);
  const data = sheetVend.getDataRange().getValues();

  const normalizarTexto = (txt) => String(txt || "")
    .trim()
    .toLowerCase()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "");

  const limparCpf = (cpf) => {
    const apenasNumeros = String(cpf || "").replace(/\D/g, "");
    return apenasNumeros ? apenasNumeros.padStart(11, '0') : "";
  };

  const userBusca = normalizarTexto(usuarioDigitado);
  const cpfBusca = limparCpf(cpfDigitado);

  for (let i = 1; i < data.length; i++) {
    const idPlanilha = normalizarTexto(data[i][0]);
    const nomePlanilha = normalizarTexto(data[i][1]);
    const cpfPlanilha = limparCpf(data[i][2]);

    if ((userBusca === idPlanilha || userBusca === nomePlanilha) && cpfBusca !== "" && cpfBusca === cpfPlanilha) {
      return {
        sucesso: true,
        id: String(data[i][0]).trim().toUpperCase(),
        nome: String(data[i][1]).trim(),
        pendente: Number(data[i][5]) || 0
      };
    }
  }
  return { sucesso: false, mensagem: "Usuário ou CPF incorretos." };
}

function obterDadosPainelVendedor(idVendedor) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetNum = inicializarPlanilhaSeNecessario(ss);
  const dataNum = sheetNum.getDataRange().getValues();
  
  const numeros = [];
  for (let i = 1; i < dataNum.length; i++) {
    if (dataNum[i][0] !== "") {
      numeros.push({
        numero: String(dataNum[i][0]).padStart(3, '0'),
        status: String(dataNum[i][1])
      });
    }
  }

  const sheetPend = ss.getSheetByName(SHEET_PENDENCIAS);
  const dataPend = sheetPend.getDataRange().getValues();
  const historico = [];
  let totalPendente = 0;

  for (let j = 1; j < dataPend.length; j++) {
    if (String(dataPend[j][1]).toUpperCase() === String(idVendedor).toUpperCase()) {
      const valor = Number(dataPend[j][5]) || 0;
      if (dataPend[j][6] === "PENDENTE_PRESTACAO") {
        totalPendente += valor;
      }
      historico.push({
        comprador: String(dataPend[j][3]),
        numeros: String(dataPend[j][4]),
        valor: valor,
        status: String(dataPend[j][6]),
        data: Utilities.formatDate(new Date(dataPend[j][7]), "America/Rio_Branco", "dd/MM HH:mm")
      });
    }
  }

  return {
    numeros: numeros,
    totalPendente: totalPendente,
    historico: historico.reverse()
  };
}

function registrarVendaPresencial(dados) {
  const lock = LockService.getScriptLock();
  lock.tryLock(15000);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheetNum = inicializarPlanilhaSeNecessario(ss);
    const sheetVendas = ss.getSheetByName(SHEET_VENDAS);
    const sheetPend = ss.getSheetByName(SHEET_PENDENCIAS);

    const escolhidos = dados.numeros;
    const dataNum = sheetNum.getDataRange().getValues();
    const linhasParaTravar = [];

    for (let i = 1; i < dataNum.length; i++) {
      const numPlanilha = String(dataNum[i][0]).padStart(3, '0');
      if (escolhidos.includes(numPlanilha)) {
        if (dataNum[i][1] !== "DISPONIVEL") {
          return { sucesso: false, mensagem: `O número ${numPlanilha} já foi vendido ou reservado!` };
        }
        linhasParaTravar.push(i + 1);
      }
    }

    const agora = new Date();
    const idVenda = "PRESENCIAL-" + agora.getTime();
    const valorInformado = parseFloat(dados.valorPago);
    const emailComprador = dados.email ? dados.email.trim() : "";

    linhasParaTravar.forEach(linha => {
      sheetNum.getRange(linha, 2).setValue("PAGO");
      sheetNum.getRange(linha, 3).setValue(idVenda);
      sheetNum.getRange(linha, 4).setValue(emailComprador || `Vendedor: ${dados.nomeVendedor}`);
      sheetNum.getRange(linha, 5).setValue(agora);
    });

    sheetVendas.appendRow([
      idVenda, dados.nomeComprador, emailComprador, dados.telefone || "-",
      escolhidos.join(", "), valorInformado, "APROVADO (VENDEDOR)", dados.idVendedor, agora
    ]);

    sheetPend.appendRow([
      idVenda, dados.idVendedor, dados.nomeVendedor, dados.nomeComprador,
      escolhidos.join(", "), valorInformado, "PENDENTE_PRESTACAO", agora
    ]);

    verificarEExpandirGrade(sheetNum);

    if (emailComprador && emailComprador.includes("@")) {
      const todosDoComprador = buscarTodosNumerosPorEmail(sheetNum, emailComprador);
      const anteriores = todosDoComprador.filter(n => !escolhidos.includes(n));
      enviarEmailComprovante(dados.nomeComprador, emailComprador, escolhidos, anteriores);
    }

    return { sucesso: true, mensagem: "Venda registrada e números travados com sucesso!" };
  } catch (err) {
    return { sucesso: false, mensagem: "Erro ao registrar: " + err.toString() };
  } finally {
    lock.releaseLock();
  }
}

// =========================================================================
// FUNÇÕES COMPARTILHADAS E CHECKOUT ONLINE
// =========================================================================

function verificarEExpandirGrade(sheetNum) {
  const numData = sheetNum.getDataRange().getValues();
  let disponiveisRestantes = 0;
  let maiorNumeroAtual = 0;

  for (let i = 1; i < numData.length; i++) {
    const numAtual = parseInt(numData[i][0], 10);
    if (numAtual > maiorNumeroAtual) maiorNumeroAtual = numAtual;
    if (numData[i][1] === "DISPONIVEL") disponiveisRestantes++;
  }

  if (disponiveisRestantes <= 25) {
    const novasLinhas = [];
    const agora = new Date();
    const linhaInicial = sheetNum.getLastRow() + 1;
    for (let k = 1; k <= 100; k++) {
      const proximoNum = String(maiorNumeroAtual + k).padStart(3, '0');
      novasLinhas.push([proximoNum, "DISPONIVEL", "", "", agora]);
    }
    sheetNum.getRange(linhaInicial, 1, 100, 5).setValues(novasLinhas);
    sheetNum.getRange(linhaInicial, 1, 100, 1).setNumberFormat("@");
  }
}

function buscarTodosNumerosPorEmail(sheetNum, email) {
  const numData = sheetNum.getDataRange().getValues();
  const lista = [];
  for (let i = 1; i < numData.length; i++) {
    if (numData[i][1] === "PAGO" && String(numData[i][3]).toLowerCase() === email.toLowerCase()) {
      lista.push(String(numData[i][0]).padStart(3, '0'));
    }
  }
  return lista;
}

function criarCobrancaMercadoPago(dados) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetNum = inicializarPlanilhaSeNecessario(ss);
  const sheetVendas = ss.getSheetByName(SHEET_VENDAS);
  
  const escolhidos = dados.numeros;
  const dataNum = sheetNum.getDataRange().getValues();
  
  const linhasParaAtualizar = [];
  for (let i = 1; i < dataNum.length; i++) {
    const numPlanilha = String(dataNum[i][0]).padStart(3, '0');
    if (escolhidos.includes(numPlanilha)) {
      if (dataNum[i][1] !== "DISPONIVEL") {
        return ContentService.createTextOutput(JSON.stringify({
          status: "error",
          message: `O número ${numPlanilha} acabou de ser escolhido por outra pessoa. Atualize o quadro.`
        })).setMimeType(ContentService.MimeType.JSON);
      }
      linhasParaAtualizar.push(i + 1);
    }
  }
  
  const idVenda = "RIFA-" + new Date().getTime();
  const valorTotal = calcularValorTotal(escolhidos.length);
  const webhookUrl = ScriptApp.getService().getUrl();
  const textoQtd = escolhidos.length === 1 ? "1 número" : `${escolhidos.length} números`;
  
  const payloadMP = {
    items: [{
      title: `Rifa da Virada - Contábeis UFAC (${textoQtd}: ${escolhidos.join(", ")})`,
      quantity: 1,
      currency_id: "BRL",
      unit_price: valorTotal
    }],
    payer: { name: dados.nome, email: dados.email },
    back_urls: { success: LINK_SITE_VERCEL, failure: LINK_SITE_VERCEL, pending: LINK_SITE_VERCEL },
    auto_return: "approved",
    external_reference: idVenda,
    notification_url: webhookUrl,
    payment_methods: { excluded_payment_types: [{ id: "ticket" }] }
  };
  
  const options = {
    method: "post",
    contentType: "application/json",
    headers: { Authorization: "Bearer " + MP_ACCESS_TOKEN },
    payload: JSON.stringify(payloadMP)
  };
  
  const response = UrlFetchApp.fetch("https://api.mercadopago.com/checkout/preferences", options);
  const mpResult = JSON.parse(response.getContentText());
  
  const agora = new Date();
  linhasParaAtualizar.forEach(linha => {
    sheetNum.getRange(linha, 2).setValue("RESERVADO");
    sheetNum.getRange(linha, 3).setValue(idVenda);
    sheetNum.getRange(linha, 4).setValue(dados.email);
    sheetNum.getRange(linha, 5).setValue(agora);
  });
  
  sheetVendas.appendRow([
    idVenda, dados.nome, dados.email, dados.telefone,
    escolhidos.join(", "), valorTotal, "PENDENTE", "", agora
  ]);
  
  return ContentService.createTextOutput(JSON.stringify({
    status: "success",
    init_point: mpResult.init_point,
    idVenda: idVenda
  })).setMimeType(ContentService.MimeType.JSON);
}

function processarWebhookMercadoPago(paymentId) {
  const url = `https://api.mercadopago.com/v1/payments/${paymentId}`;
  const res = UrlFetchApp.fetch(url, { method: "get", headers: { Authorization: "Bearer " + MP_ACCESS_TOKEN } });
  const payment = JSON.parse(res.getContentText());
  
  if (payment.status === "approved") {
    confirmarVendaEAtualizarGrade(payment.external_reference, paymentId);
  }
}

function confirmarVendaEAtualizarGrade(idVenda, paymentId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetVendas = ss.getSheetByName(SHEET_VENDAS);
  const sheetNum = ss.getSheetByName(SHEET_NUMEROS);
  
  const vendasData = sheetVendas.getDataRange().getValues();
  let emailComprador = "";
  let nomeComprador = "";
  let numerosNovos = [];
  let jaProcessada = false;
  
  for (let i = 1; i < vendasData.length; i++) {
    if (vendasData[i][0] === idVenda) {
      if (vendasData[i][6] === "APROVADO") {
        jaProcessada = true;
        break;
      }
      sheetVendas.getRange(i + 1, 7).setValue("APROVADO");
      sheetVendas.getRange(i + 1, 8).setValue(paymentId);
      nomeComprador = vendasData[i][1];
      emailComprador = vendasData[i][2];
      numerosNovos = String(vendasData[i][4]).split(",").map(n => n.trim());
      break;
    }
  }
  
  if (jaProcessada || !emailComprador) return;
  
  const numData = sheetNum.getDataRange().getValues();
  for (let i = 1; i < numData.length; i++) {
    if (numData[i][2] === idVenda) {
      sheetNum.getRange(i + 1, 2).setValue("PAGO");
    }
  }
  
  verificarEExpandirGrade(sheetNum);
  const todosDoComprador = buscarTodosNumerosPorEmail(sheetNum, emailComprador);
  const numerosAnteriores = todosDoComprador.filter(n => !numerosNovos.includes(n));
  enviarEmailComprovante(nomeComprador, emailComprador, numerosNovos, numerosAnteriores);
}

function enviarEmailComprovante(nome, email, novos, anteriores) {
  const blocoAnteriores = anteriores.length > 0 
    ? `<p style="color:#cccccc; font-size:14px; margin-top:15px;"><strong>Seus números adquiridos anteriormente:</strong><br>
       <span style="color:#f3d06b; font-size:16px; letter-spacing:2px;">${anteriores.join(" • ")}</span></p>` 
    : "";

  const htmlBody = `
  <div style="background-color:#0b132b; padding:30px 15px; font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; color:#ffffff;">
    <div style="max-width:520px; margin:0 auto; background: linear-gradient(145deg, #111d42 0%, #091526 100%); border: 2px solid #d4af37; border-radius: 16px; overflow:hidden; box-shadow: 0 10px 25px rgba(0,0,0,0.5);">
      <div style="background: linear-gradient(90deg, #006b3f 0%, #009b3a 100%); padding: 20px; text-align:center; border-bottom: 3px solid #f472b6;">
        <span style="background-color:#f472b6; color:#0b132b; font-weight:bold; font-size:11px; padding:4px 10px; border-radius:20px; text-transform:uppercase; letter-spacing:1px;">1ª Turma de Ciências Contábeis • UFAC</span>
        <h1 style="margin:10px 0 0 0; color:#ffffff; font-size:26px; letter-spacing:1px;">✨ RIFA DA VIRADA ✨</h1>
      </div>
      <div style="padding: 30px 25px; text-align:center;">
        <p style="font-size:16px; color:#e2e8f0; margin-top:0;">Olá, <strong>${nome}</strong>! Seu pagamento foi confirmado.</p>
        <p style="font-size:14px; color:#cbd5e1;">Guarde com carinho os seus números da sorte. Você está concorrendo e ajudando a realizar o sonho da nossa festa de formatura!</p>
        <div style="background-color: rgba(212, 175, 55, 0.12); border: 1px dashed #d4af37; border-radius: 12px; padding: 20px; margin: 20px 0;">
          <p style="margin:0 0 10px 0; font-size:12px; text-transform:uppercase; color:#f3d06b; letter-spacing:1.5px;">Números Adquiridos Agora</p>
          <div style="font-size:26px; font-weight:bold; color:#ffffff; letter-spacing:3px;">${novos.join(" • ")}</div>
        </div>
        ${blocoAnteriores}
        <div style="margin-top:30px; padding-top:20px; border-top: 1px solid rgba(255,255,255,0.1);">
          <p style="font-size:14px; color:#f3d06b; font-weight:bold; margin-bottom:15px;">🍀 Boa sorte no sorteio! Quer aumentar suas chances?</p>
          <a href="${LINK_SITE_VERCEL}" style="display:inline-block; background: linear-gradient(90deg, #d4af37 0%, #f3d06b 100%); color:#0b132b; font-weight:bold; text-decoration:none; padding:12px 28px; border-radius:30px; font-size:14px;">COMPRAR MAIS NÚMEROS</a>
        </div>
      </div>
      <div style="background-color:#070d1d; padding:15px; text-align:center; font-size:11px; color:#64748b;">
        Comissão de Formatura • Ciências Contábeis UFAC<br>Este é um comprovante automático. Guarde este e-mail.
      </div>
    </div>
  </div>`;

  MailApp.sendEmail({
    to: email,
    subject: `🎟️ Seus números da Rifa da Virada (${novos.join(", ")}) - Contábeis UFAC`,
    htmlBody: htmlBody
  });
}

function liberarReservasExpiradas() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetNum = ss.getSheetByName(SHEET_NUMEROS);
  if (!sheetNum) return;
  const data = sheetNum.getDataRange().getValues();
  const agora = new Date().getTime();
  const tempoLimite = 20 * 60 * 1000;

  for (let i = 1; i < data.length; i++) {
    if (data[i][1] === "RESERVADO" && data[i][4]) {
      const dataReserva = new Date(data[i][4]).getTime();
      if (agora - dataReserva > tempoLimite) {
        sheetNum.getRange(i + 1, 2).setValue("DISPONIVEL");
        sheetNum.getRange(i + 1, 3).setValue("");
        sheetNum.getRange(i + 1, 4).setValue("");
      }
    }
  }
}

function criarAbasECabecalhosVendedores() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let sheetVend = ss.getSheetByName(SHEET_VENDEDORES);
  if (!sheetVend) {
    sheetVend = ss.insertSheet(SHEET_VENDEDORES);
  }
  
  const cabecalhoVend = ["ID_Vendedor", "Nome", "Senha_PIN", "Total_Arrecadado", "Total_Repassado", "Saldo_Pendente"];
  sheetVend.getRange(1, 1, 1, 6).setValues([cabecalhoVend]).setFontWeight("bold").setBackground("#fef3c7");
  
  sheetVend.getRange("A:A").setNumberFormat("@");
  sheetVend.getRange("C:C").setNumberFormat("@");
  sheetVend.getRange("D2:F100").setNumberFormat("R$ #,##0.00");

  if (sheetVend.getLastRow() === 1) {
    sheetVend.getRange(2, 1, 1, 6).setValues([[
      "VEND01",
      "Fabiano Silva",
      "1234",
      '=IFERROR(SUMIFS(Pendencias_Vendedores!F:F; Pendencias_Vendedores!B:B; A2); 0)',
      0,
      "=D2-E2"
    ]]);
  }

  let sheetPend = ss.getSheetByName(SHEET_PENDENCIAS);
  if (!sheetPend) {
    sheetPend = ss.insertSheet(SHEET_PENDENCIAS);
  }

  const cabecalhoPend = ["Id_Venda", "ID_Vendedor", "Nome_Vendedor", "Comprador", "Numeros", "Valor_Cobrado", "Status_Prestacao", "Data"];
  sheetPend.getRange(1, 1, 1, 8).setValues([cabecalhoPend]).setFontWeight("bold").setBackground("#fce7f3");
  sheetPend.getRange("F2:F1000").setNumberFormat("R$ #,##0.00");

  sheetVend.autoResizeColumns(1, 6);
  sheetPend.autoResizeColumns(1, 8);
}

// =========================================================================
// FUNÇÕES EXCLUSIVAS DO PAINEL DE ADMINISTRAÇÃO (Admin.html)
// =========================================================================

function autenticarAdmin(senhaDigitada) {
  if (String(senhaDigitada).trim() === String(ADMIN_SENHA).trim()) {
    return { sucesso: true };
  }
  return { sucesso: false, mensagem: "Senha de administrador incorreta." };
}

function obterDashboardAdmin(senhaDigitada) {
  if (String(senhaDigitada).trim() !== String(ADMIN_SENHA).trim()) {
    return { sucesso: false, mensagem: "Acesso negado." };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  inicializarPlanilhaSeNecessario(ss);

  const sheetNum = ss.getSheetByName(SHEET_NUMEROS);
  const sheetVendas = ss.getSheetByName(SHEET_VENDAS);
  const sheetVend = ss.getSheetByName(SHEET_VENDEDORES);
  const sheetPend = ss.getSheetByName(SHEET_PENDENCIAS);

  const numData = sheetNum.getDataRange().getValues();
  let totalPagos = 0;
  let totalDisponiveis = 0;
  for (let i = 1; i < numData.length; i++) {
    if (numData[i][1] === "PAGO") totalPagos++;
    if (numData[i][1] === "DISPONIVEL") totalDisponiveis++;
  }

  const vendasData = sheetVendas.getDataRange().getValues();
  let totalArrecadadoGeral = 0;
  let totalOnline = 0;
  let totalVendedores = 0;
  let qtdVendasValidas = 0;
  const listaCompradores = [];

  for (let i = 1; i < vendasData.length; i++) {
    const idVenda = vendasData[i][0];
    if (!idVenda) continue;
    const status = String(vendasData[i][6]);
    const valor = Number(vendasData[i][5]) || 0;
    const isAprovada = status.includes("APROVADO");

    if (isAprovada) {
      totalArrecadadoGeral += valor;
      qtdVendasValidas++;
      if (String(idVenda).startsWith("PRESENCIAL-")) {
        totalVendedores += valor;
      } else {
        totalOnline += valor;
      }
    }

    listaCompradores.push({
      idVenda: String(idVenda),
      nome: String(vendasData[i][1]),
      email: String(vendasData[i][2] || "-"),
      telefone: String(vendasData[i][3] || "-"),
      numeros: String(vendasData[i][4]),
      valor: valor,
      status: status,
      origem: String(idVenda).startsWith("PRESENCIAL-") ? `Vendedor (${vendasData[i][7]})` : "Online (Mercado Pago)",
      data: vendasData[i][8] ? Utilities.formatDate(new Date(vendasData[i][8]), "America/Rio_Branco", "dd/MM/yyyy HH:mm") : "-"
    });
  }

  const ticketMedio = qtdVendasValidas > 0 ? (totalArrecadadoGeral / qtdVendasValidas) : 0;

  const vendData = sheetVend.getDataRange().getValues();
  const pendData = sheetPend.getDataRange().getValues();

  const mapaVendedores = {};
  for (let i = 1; i < vendData.length; i++) {
    if (!vendData[i][0]) continue;
    const idV = String(vendData[i][0]).trim().toUpperCase();
    mapaVendedores[idV] = {
      id: idV,
      nome: String(vendData[i][1]),
      totalVendido: 0,
      pendente: 0,
      quitado: 0,
      qtdVendas: 0
    };
  }

  for (let j = 1; j < pendData.length; j++) {
    const statusPend = String(pendData[j][6]);
    if (statusPend === "ESTORNADO") continue;
    const idV = String(pendData[j][1]).trim().toUpperCase();
    const val = Number(pendData[j][5]) || 0;

    if (!mapaVendedores[idV]) {
      mapaVendedores[idV] = { id: idV, nome: String(pendData[j][2]), totalVendido: 0, pendente: 0, quitado: 0, qtdVendas: 0 };
    }
    mapaVendedores[idV].totalVendido += val;
    mapaVendedores[idV].qtdVendas += 1;
    if (statusPend === "PENDENTE_PRESTACAO") {
      mapaVendedores[idV].pendente += val;
    } else if (statusPend === "QUITADO") {
      mapaVendedores[idV].quitado += val;
    }
  }

  const listaVendedores = Object.values(mapaVendedores);
  const ordenados = [...listaVendedores].sort((a, b) => b.totalVendido - a.totalVendido);
  const melhorVendedor = ordenados.length > 0 ? ordenados[0] : null;
  const piorVendedor = ordenados.length > 0 ? ordenados[ordenados.length - 1] : null;
  const vendedoresPendentes = listaVendedores.filter(v => v.pendente > 0);

  return {
    sucesso: true,
    insights: {
      totalArrecadadoGeral: totalArrecadadoGeral,
      totalOnline: totalOnline,
      totalVendedores: totalVendedores,
      ticketMedio: ticketMedio,
      qtdVendasValidas: qtdVendasValidas,
      totalPagos: totalPagos,
      totalDisponiveis: totalDisponiveis,
      melhorVendedor: melhorVendedor,
      piorVendedor: piorVendedor
    },
    vendedores: ordenados,
    vendedoresPendentes: vendedoresPendentes,
    compradores: listaCompradores.reverse()
  };
}

function estornarCompraAdmin(senhaDigitada, idVenda) {
  if (String(senhaDigitada).trim() !== String(ADMIN_SENHA).trim()) {
    return { sucesso: false, mensagem: "Senha inválida." };
  }

  const lock = LockService.getScriptLock();
  lock.tryLock(15000);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheetNum = ss.getSheetByName(SHEET_NUMEROS);
    const sheetVendas = ss.getSheetByName(SHEET_VENDAS);
    const sheetPend = ss.getSheetByName(SHEET_PENDENCIAS);

    const numData = sheetNum.getDataRange().getValues();
    let numerosLiberados = [];
    for (let i = 1; i < numData.length; i++) {
      if (String(numData[i][2]) === String(idVenda)) {
        numerosLiberados.push(String(numData[i][0]).padStart(3, '0'));
        sheetNum.getRange(i + 1, 2).setValue("DISPONIVEL");
        sheetNum.getRange(i + 1, 3).setValue("");
        sheetNum.getRange(i + 1, 4).setValue("");
        sheetNum.getRange(i + 1, 5).setValue(new Date());
      }
    }

    const vendasData = sheetVendas.getDataRange().getValues();
    for (let j = 1; j < vendasData.length; j++) {
      if (String(vendasData[j][0]) === String(idVenda)) {
        sheetVendas.getRange(j + 1, 7).setValue("ESTORNADO");
        break;
      }
    }

    const pendData = sheetPend.getDataRange().getValues();
    for (let k = 1; k < pendData.length; k++) {
      if (String(pendData[k][0]) === String(idVenda)) {
        sheetPend.getRange(k + 1, 7).setValue("ESTORNADO");
        break;
      }
    }

    return {
      sucesso: true,
      mensagem: `Venda ${idVenda} estornada! Os números (${numerosLiberados.join(", ") || "vinculados"}) já estão disponíveis novamente.`
    };
  } catch (err) {
    return { sucesso: false, mensagem: "Erro ao estornar: " + err.toString() };
  } finally {
    lock.releaseLock();
  }
}

function quitarPendenciasVendedorAdmin(senhaDigitada, idVendedor) {
  if (String(senhaDigitada).trim() !== String(ADMIN_SENHA).trim()) {
    return { sucesso: false, mensagem: "Senha inválida." };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetPend = ss.getSheetByName(SHEET_PENDENCIAS);
  const sheetVend = ss.getSheetByName(SHEET_VENDEDORES);

  const pendData = sheetPend.getDataRange().getValues();
  let totalQuitadoAgora = 0;

  for (let i = 1; i < pendData.length; i++) {
    if (String(pendData[i][1]).trim().toUpperCase() === String(idVendedor).trim().toUpperCase() &&
        pendData[i][6] === "PENDENTE_PRESTACAO") {
      sheetPend.getRange(i + 1, 7).setValue("QUITADO");
      totalQuitadoAgora += Number(pendData[i][5]) || 0;
    }
  }

  const vendData = sheetVend.getDataRange().getValues();
  for (let j = 1; j < vendData.length; j++) {
    if (String(vendData[j][0]).trim().toUpperCase() === String(idVendedor).trim().toUpperCase()) {
      const repassadoAnterior = Number(vendData[j][4]) || 0;
      sheetVend.getRange(j + 1, 5).setValue(repassadoAnterior + totalQuitadoAgora);
      break;
    }
  }

  return {
    sucesso: true,
    mensagem: `Repasse de R$ ${totalQuitadoAgora.toFixed(2)} confirmado e pendências quitadas!`
  };
}

// =========================================================================
// FUNÇÕES DO SORTEIO OFICIAL (Sorteio.html) - CAPTURA DUPLA BLINDADA
// =========================================================================

/**
 * Função chamada pela página Sorteio.html por google.script.run.
 * Mantém a leitura no próprio Apps Script, sem fetch externo/CORS.
 */
function carregarDadosDaRoleta() {
  return obterParticipantesParaSorteio();
}

function obterParticipantesParaSorteio() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    inicializarPlanilhaSeNecessario(ss);
    const sheetNum = ss.getSheetByName(SHEET_NUMEROS);
    const sheetVendas = ss.getSheetByName(SHEET_VENDAS);
    const sheetPend = ss.getSheetByName(SHEET_PENDENCIAS);

    const mapaVendedorPorVenda = {};
    if (sheetPend && sheetPend.getLastRow() > 1) {
      const pendData = sheetPend.getDataRange().getValues();
      for (let p = 1; p < pendData.length; p++) {
        const idP = String(pendData[p][0] || "").trim();
        if (idP) {
          mapaVendedorPorVenda[idP] = String(pendData[p][2] || "");
        }
      }
    }

    const mapaVendas = {};
    const mapaPorNumeroAprovado = {};

    if (sheetVendas && sheetVendas.getLastRow() > 1) {
      const vendasData = sheetVendas.getDataRange().getValues();
      for (let v = 1; v < vendasData.length; v++) {
        const idVenda = String(vendasData[v][0] || "").trim();
        if (!idVenda) continue;

        const statusVenda = String(vendasData[v][6] || "").trim().toUpperCase();
        const vendaAprovada = statusVenda === "APROVADO" || statusVenda.startsWith("APROVADO (");
        const isPresencial = idVenda.startsWith("PRESENCIAL-");
        const nomeVendedor = isPresencial 
          ? (mapaVendedorPorVenda[idVenda] || `Vendedor (${String(vendasData[v][7] || "")})`) 
          : "Sistema (Online)";

        let dataFormatada = "-";
        const rawData = vendasData[v][8];
        if (rawData instanceof Date && !isNaN(rawData.getTime())) {
          dataFormatada = Utilities.formatDate(rawData, "America/Rio_Branco", "dd/MM/yyyy 'às' HH:mm");
        } else if (rawData) {
          dataFormatada = String(rawData);
        }

        const infoObj = {
          comprador: String(vendasData[v][1] || "Comprador"),
          telefone: String(vendasData[v][3] || "Não informado"),
          vendedor: String(nomeVendedor),
          dataCompra: String(dataFormatada)
        };

        mapaVendas[idVenda] = infoObj;

        // Mapeia também pelos números na coluna E da aba Vendas (caso aprovada)
        if (vendaAprovada) {
          const numsStr = String(vendasData[v][4] || "");
          numsStr.split(",").forEach(n => {
            const limpo = n.replace(/\D/g, "");
            if (limpo) {
              mapaPorNumeroAprovado[limpo.padStart(3, '0')] = infoObj;
            }
          });
        }
      }
    }

    const participantesMap = {};

    // 1ª fonte: Aba Numeros com status PAGO
    if (sheetNum && sheetNum.getLastRow() > 1) {
      const numData = sheetNum.getDataRange().getValues();
      for (let i = 1; i < numData.length; i++) {
        const statusNum = String(numData[i][1] || "").trim().toUpperCase();
        if (statusNum === "PAGO") {
          const numero = String(numData[i][0] || "").replace(/\D/g, "").padStart(3, '0');
          const idVenda = String(numData[i][2] || "").trim();
          const infoVenda = mapaVendas[idVenda] || mapaPorNumeroAprovado[numero] || {
            comprador: String(numData[i][3] || "Comprador"),
            telefone: "Não informado",
            vendedor: "Sistema",
            dataCompra: "-"
          };

          participantesMap[numero] = {
            numero: numero,
            comprador: infoVenda.comprador,
            telefone: infoVenda.telefone,
            vendedor: infoVenda.vendedor,
            dataCompra: infoVenda.dataCompra
          };
        }
      }
    }

    // 2ª fonte (garantia): Números de vendas APROVADAS na aba Vendas que por acaso não estejam como PAGO na aba Numeros
    Object.keys(mapaPorNumeroAprovado).forEach(num => {
      if (!participantesMap[num]) {
        const info = mapaPorNumeroAprovado[num];
        participantesMap[num] = {
          numero: num,
          comprador: info.comprador,
          telefone: info.telefone,
          vendedor: info.vendedor,
          dataCompra: info.dataCompra
        };
      }
    });

    const participantes = Object.values(participantesMap).sort((a, b) => a.numero.localeCompare(b.numero));

    return {
      sucesso: true,
      participantes: participantes,
      historico: obterHistoricoSorteios()
    };
  } catch (err) {
    return {
      sucesso: false,
      erro: String(err),
      participantes: [],
      historico: []
    };
  }
}

/** Registra o ganhador e devolve o histórico atualizado à página. */
function salvarGanhadorDaRoleta(ganhador) {
  return registrarGanhadorSorteio(ganhador);
}

function registrarGanhadorSorteio(ganhador) {
  if (!ganhador || !ganhador.numero) {
    throw new Error("Dados do ganhador não foram informados.");
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheetSort = ss.getSheetByName(SHEET_SORTEIOS);

  if (!sheetSort) {
    sheetSort = ss.insertSheet(SHEET_SORTEIOS);
    sheetSort.appendRow([
      "Data_Hora_Sorteio",
      "Numero",
      "Comprador",
      "Vendedor",
      "Data_Compra",
      "Telefone"
    ]);
  }

  const agora = Utilities.formatDate(
    new Date(),
    "America/Rio_Branco",
    "dd/MM/yyyy HH:mm:ss"
  );

  sheetSort.appendRow([
    agora,
    String(ganhador.numero || "").replace(/\D/g, "").padStart(3, "0"),
    String(ganhador.comprador || ""),
    String(ganhador.vendedor || ""),
    String(ganhador.dataCompra || ""),
    String(ganhador.telefone || "")
  ]);

  SpreadsheetApp.flush();
  return obterHistoricoSorteios();
}

function obterHistoricoSorteios() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetSort = ss.getSheetByName(SHEET_SORTEIOS);
  if (!sheetSort || sheetSort.getLastRow() <= 1) return [];

  const data = sheetSort.getDataRange().getValues();
  const lista = [];
  for (let i = 1; i < data.length; i++) {
    if (!data[i][1]) continue;
    
    let dataStr = "-";
    if (data[i][0] instanceof Date && !isNaN(data[i][0].getTime())) {
      dataStr = Utilities.formatDate(data[i][0], "America/Rio_Branco", "dd/MM/yyyy HH:mm:ss");
    } else if (data[i][0]) {
      dataStr = String(data[i][0]);
    }

    lista.push({
      dataSorteio: String(dataStr),
      numero: String(data[i][1]).padStart(3, '0'),
      comprador: String(data[i][2] || ""),
      vendedor: String(data[i][3] || ""),
      dataCompra: String(data[i][4] || ""),
      telefone: String(data[i][5] || "")
    });
  }

  return lista.reverse().slice(0, 10);
}