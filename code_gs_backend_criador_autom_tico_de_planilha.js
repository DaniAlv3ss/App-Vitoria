/**
 * VITÓRIA CAMILLI MAKEUP — BACKEND GOOGLE APPS SCRIPT
 * Cria automaticamente a planilha no Google Drive e gerencia Clientes, Serviços e Agendamentos.
 */

const SPREADSHEET_NAME = 'DB - Vitória Camilli Makeup';
const SHEET_NAMES = {
  clients: 'Clientes',
  services: 'Servicos',
  appointments: 'Agendamentos'
};

/**
 * Ponto de entrada do Web App
 */
function doGet() {
  getOrCreateDatabase_();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Vitória Camilli Makeup — Gestão & Agenda')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Localiza a planilha vinculada ou busca/cria automaticamente no Google Drive
 */
function getOrCreateDatabase_() {
  let ss = null;

  // 1. Tenta pegar planilha vinculada (se o script foi criado dentro de uma planilha)
  try {
    ss = SpreadsheetApp.getActiveSpreadsheet();
  } catch (e) {
    ss = null;
  }

  // 2. Se for um script independente (script.google.com), busca pelo ID salvo ou pelo nome no Drive
  if (!ss) {
    const props = PropertiesService.getScriptProperties();
    const savedId = props.getProperty('DB_SPREADSHEET_ID');
    if (savedId) {
      try {
        ss = SpreadsheetApp.openById(savedId);
      } catch (e) {
        ss = null;
      }
    }

    if (!ss) {
      const files = DriveApp.getFilesByName(SPREADSHEET_NAME);
      if (files.hasNext()) {
        ss = SpreadsheetApp.open(files.next());
      } else {
        ss = SpreadsheetApp.create(SPREADSHEET_NAME);
      }
      props.setProperty('DB_SPREADSHEET_ID', ss.getId());
    }
  }

  setupSheetsIfNeeded_(ss);
  return ss;
}

/**
 * Cria as 3 abas necessárias e popula os dados iniciais se estiverem vazias
 */
function setupSheetsIfNeeded_(ss) {
  // --- ABA 1: CLIENTES ---
  let shCli = ss.getSheetByName(SHEET_NAMES.clients);
  if (!shCli) shCli = ss.insertSheet(SHEET_NAMES.clients);
  if (shCli.getLastRow() === 0) {
    shCli.appendRow(['id', 'name', 'phone', 'insta', 'skin', 'foundation', 'allergies']);
    shCli.getRange(1, 1, 1, 7).setFontWeight('bold').setBackground('#D4E6E5');
    shCli.appendRow(['c1', 'Camila Andrade', '(19) 99812-3344', '@camila.andrade', 'Mista', 'Kohll Blindada / MAC NC25', 'Nenhuma']);
    shCli.appendRow(['c2', 'Juliana Ferraz (Noiva)', '(19) 99745-8821', '@juferraz', 'Seca', 'Dior Backstage 2N', 'Olhos sensíveis a cílios muito pesados']);
    shCli.appendRow(['c3', 'Beatriz Monteiro', '(19) 99123-4567', '@biamonteiro', 'Oleosa', 'Kohll / Estée Lauder 3W1', 'Nenhuma']);
    shCli.appendRow(['c4', 'Fernanda Lima', '(19) 99654-7788', '@ferlima', 'Normal', 'NARS Punjab', 'Alergia a látex (usar cola sem látex)']);
  }

  // --- ABA 2: SERVIÇOS ---
  let shSrv = ss.getSheetByName(SHEET_NAMES.services);
  if (!shSrv) shSrv = ss.insertSheet(SHEET_NAMES.services);
  if (shSrv.getLastRow() === 0) {
    shSrv.appendRow(['id', 'name', 'price', 'duration', 'desc']);
    shSrv.getRange(1, 1, 1, 5).setFontWeight('bold').setBackground('#D4E6E5');
    shSrv.appendRow(['s1', 'Noiva Premium', 2490, 240, 'Teste de make e penteado, alta durabilidade, massagem, escalda-pés, café/drink e robes.']);
    shSrv.appendRow(['s2', 'Noiva Clássica', 1690, 180, 'Teste de maquiagem e penteado, café para a noiva, assessoria e robe (100% no estúdio).']);
    shSrv.appendRow(['s3', 'Make Social + Cílios', 220, 75, 'Preparação de pele blindada, maquiagem completa e cílios postiços.']);
    shSrv.appendRow(['s4', 'Madrinha / Formanda', 260, 90, 'Pele de alta durabilidade à prova de lágrimas e cílios de seda.']);
    shSrv.appendRow(['s5', 'Atendimento Externo VIP', 450, 120, 'Atendimento no local do evento com maleta completa (sob consulta de deslocamento).']);
  }

  // --- ABA 3: AGENDAMENTOS ---
  let shApt = ss.getSheetByName(SHEET_NAMES.appointments);
  if (!shApt) shApt = ss.insertSheet(SHEET_NAMES.appointments);
  if (shApt.getLastRow() === 0) {
    shApt.appendRow(['id', 'clientId', 'serviceId', 'date', 'time', 'location', 'price', 'deposit', 'status', 'notes']);
    shApt.getRange(1, 1, 1, 10).setFontWeight('bold').setBackground('#D4E6E5');
    shApt.appendRow(['a1', 'c1', 's3', "'2026-12-09", "'14:00", 'Estúdio Vitória Camilli', 220, 66, 'confirmed', 'Festa de formatura, quer brilho champagne nos olhos.']);
    shApt.appendRow(['a2', 'c3', 's4', "'2026-12-09", "'16:00", 'Estúdio Vitória Camilli', 260, 260, 'confirmed', 'Madrinha de casamento, vestido verde esmeralda.']);
    shApt.appendRow(['a3', 'c4', 's3', "'2026-12-10", "'10:30", 'Estúdio Vitória Camilli', 220, 66, 'pending', 'Usar cola de cílios sem látex!']);
    shApt.appendRow(['a4', 'c2', 's1', "'2026-12-12", "'11:00", 'Estúdio Vitória Camilli', 2490, 747, 'confirmed', 'Dia da Noiva Premium — cerimônia às 16h30.']);
  }

  // Remove a aba padrão "Página1" ou "Sheet1" se ela estiver vazia
  const defaultSheet = ss.getSheetByName('Página1') || ss.getSheetByName('Sheet1');
  if (defaultSheet && defaultSheet.getLastRow() === 0 && ss.getSheets().length > 1) {
    ss.deleteSheet(defaultSheet);
  }
}

/**
 * Retorna todos os dados da planilha para o Frontend
 */
function getInitialData() {
  const ss = getOrCreateDatabase_();
  const tz = Session.getScriptTimeZone() || 'America/Sao_Paulo';

  const readSheet = (name) => {
    const sh = ss.getSheetByName(name);
    const data = sh.getDataRange().getValues();
    if (data.length <= 1) return [];
    const headers = data[0];

    return data.slice(1).filter(r => r[0] !== '').map(row => {
      const obj = {};
      headers.forEach((h, i) => {
        let val = row[i];
        if (val instanceof Date) {
          if (h === 'date') {
            val = Utilities.formatDate(val, tz, 'yyyy-MM-dd');
          } else if (h === 'time') {
            val = Utilities.formatDate(val, tz, 'HH:mm');
          }
        }
        if (h === 'price' || h === 'deposit' || h === 'duration') {
          val = Number(val) || 0;
        } else {
          val = String(val);
        }
        obj[h] = val;
      });
      return obj;
    });
  };

  return {
    spreadsheetUrl: ss.getUrl(),
    clients: readSheet(SHEET_NAMES.clients),
    services: readSheet(SHEET_NAMES.services),
    appointments: readSheet(SHEET_NAMES.appointments)
  };
}

/**
 * Salva nova cliente na planilha
 */
function saveClientDB(client) {
  const ss = getOrCreateDatabase_();
  const sh = ss.getSheetByName(SHEET_NAMES.clients);
  sh.appendRow([
    client.id,
    client.name,
    client.phone,
    client.insta || '',
    client.skin || 'Mista',
    client.foundation || '',
    client.allergies || 'Nenhuma'
  ]);
  return getInitialData();
}

/**
 * Salva novo serviço/pacote na planilha
 */
function saveServiceDB(service) {
  const ss = getOrCreateDatabase_();
  const sh = ss.getSheetByName(SHEET_NAMES.services);
  sh.appendRow([
    service.id,
    service.name,
    Number(service.price) || 0,
    Number(service.duration) || 60,
    service.desc || ''
  ]);
  return getInitialData();
}

/**
 * Exclui serviço/pacote pelo ID
 */
function deleteServiceDB(id) {
  const ss = getOrCreateDatabase_();
  const sh = ss.getSheetByName(SHEET_NAMES.services);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(id)) {
      sh.deleteRow(i + 1);
      break;
    }
  }
  return getInitialData();
}

/**
 * Cria ou atualiza um agendamento na planilha
 */
function saveAppointmentDB(apt) {
  const ss = getOrCreateDatabase_();
  const sh = ss.getSheetByName(SHEET_NAMES.appointments);
  const rows = sh.getDataRange().getValues();

  const rowValues = [
    apt.id,
    apt.clientId,
    apt.serviceId,
    "'" + apt.date,
    "'" + apt.time,
    apt.location,
    Number(apt.price) || 0,
    Number(apt.deposit) || 0,
    apt.status,
    apt.notes || ''
  ];

  let updated = false;
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(apt.id)) {
      sh.getRange(i + 1, 1, 1, rowValues.length).setValues([rowValues]);
      updated = true;
      break;
    }
  }

  if (!updated) {
    sh.appendRow(rowValues);
  }

  return getInitialData();
}

/**
 * Exclui um agendamento pelo ID
 */
function deleteAppointmentDB(id) {
  const ss = getOrCreateDatabase_();
  const sh = ss.getSheetByName(SHEET_NAMES.appointments);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(id)) {
      sh.deleteRow(i + 1);
      break;
    }
  }
  return getInitialData();
}