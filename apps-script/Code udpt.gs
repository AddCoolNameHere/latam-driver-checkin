/**
 * LATAM Street View — Backend (v5)
 * Google Apps Script
 *
 * Adicionado em v5:
 * - Endpoint POST type:'checkout' — registra fim de expediente do driver
 *   (GPS atual, TKM mapeados, KM dirigidos, observações)
 * - Atualiza a linha do check-in da manhã, ou cria nova linha marcada como
 *   "checkout sem check-in" se o driver esqueceu de checkar de manhã
 * - Novas colunas na aba Driver Daily Check-in (autocriadas):
 *   U=Checkout Timestamp, V=Checkout Lat, W=Checkout Lng, X=TKM Mapped,
 *   Y=Total KM Driven, Z=Checkout Notes, AA=Has Checkin (Yes/No)
 * - Endpoint GET getTimesheet&startDate&endDate — folha de ponto agregada
 * - Email automático quinzenal com Excel anexado (dias 1 e 15 às 8h)
 *   - Dia 1: cobre 16-fim do mês anterior
 *   - Dia 15: cobre 1-15 do mês atual
 *   - Anexo XLSX gerado nativamente via Spreadsheet temporário
 *
 * Tudo da v4 continua igual.
 *
 *
 * Este arquivo gerencia o portal de check-in dos drivers, o dashboard
 * interno E os emails automáticos de alerta.
 *
 * ================================================================
 * INSTRUÇÕES DE DEPLOY (igual às versões anteriores)
 * ================================================================
 *
 * 1) Abra LATAM_MASTERSHEET no Google Sheets
 * 2) Menu Extensões → Apps Script
 * 3) APAGUE TUDO que estiver no arquivo Código.gs
 * 4) COLE este código inteiro
 * 5) No topo, na linha CONFIG, coloque o ID correto da planilha
 * 6) Preencha também os emails em EMAIL_CONFIG (veja abaixo)
 * 7) Ctrl+S pra salvar
 * 8) Implantar → Gerenciar implantações → Editar (lápis) na implantação
 *    existente → em "Versão" escolher "Nova versão" → Implantar
 *
 * ================================================================
 * PASSO EXTRA v4 — CONFIGURAR TRIGGERS DE EMAIL (1 VEZ SÓ)
 * ================================================================
 *
 * Depois de publicar, precisa rodar UMA VEZ a função `setupEmailTriggers()`
 * pra agendar os envios automáticos:
 *
 * 1) No editor de Apps Script, selecione "setupEmailTriggers" no dropdown
 *    ao lado do botão Executar
 * 2) Clique "Executar"
 * 3) Vai pedir permissão de acesso ao Gmail — autorize
 * 4) Vai aparecer "Execução concluída" no log
 *
 * Pronto. A partir de amanhã, o email diário chega toda manhã às 9h
 * (horário de São Paulo) e o resumo semanal toda segunda às 9h.
 *
 * Se quiser parar os emails depois: rode `removeEmailTriggers()`.
 *
 * ================================================================
 * O QUE MUDOU NA V4
 * ================================================================
 *
 * Novidades vs v3:
 * - sendDailyReport() — email diário às 9h com drivers > 24h sem check-in
 *   e alertas críticos (vehicle issues)
 * - sendWeeklyReport() — email de resumo semanal às segundas 9h com
 *   scorecards, economia total, CTS progress, top/bottom drivers
 * - setupEmailTriggers() — função de setup, rodar 1x no editor
 * - removeEmailTriggers() — se quiser desativar depois
 *
 * Todos os endpoints e funções da v3 continuam funcionando igual.
 *
 * ================================================================
 */


// ================================================================
// CONFIGURAÇÃO
// ================================================================

const CONFIG = {
  spreadsheetId: '1hwRnvbIKHWMRVY84lT6svbCg5BcMKkIJ7iaKpnNOGjg',  // da URL, entre /d/ e /edit
  hrSheet: 'HR and Vendors Database',
  checkinSheet: 'Driver Daily Check-in',
  baseSheet: 'Driver Base Location',
  dashboardHmSheet: 'DASHBOARD (HM)',
  ctsGoalSheet: 'CTS Goal Management',
  driverCalendarSheet: 'DRIVER CALENDAR',
  vidCalendarSheet: 'VID Monthly CALENDAR',  // renomeada (antes era 'VID CALENDAR')
  rampSheet: 'Ramp DATABASE',
  rawCtsSheet: 'RAW CTS DATA',
  assetsSheet: 'Assets Management',
  diskLedgerSheet: 'SSD Tracking',           // v5.86: confirmação disco a disco do relatório semanal (auto-criada)
  diskSwapSheet: 'Disk Swaps',               // v5.88: troca de disco na câmera (desligada na v6.02 — só histórico)
  diskHandoverSheet: 'Disk Handovers',       // v6.02: troca de disco ENTRE motoristas (disk-swap.html; auto-criada)
  vidSwapSheet: 'VID Swaps',                 // v6.02: carro (VID) muda de mão (vid-swap.html; auto-criada)
  swapExtrasSheet: 'Swap Extras',            // v6.08: nomes "fora da lista" aprovados (pessoas/warehouses extras por país; auto-criada)
  swapOthersSheet: 'Swap Others',            // v6.08: nomes digitados nas trocas esperando revisão (swap-review.html; auto-criada)
  swapWarehouseCopySheet: 'Warehouses (cópia)', // v6.08: última cópia boa da lista de warehouses (só colunas públicas; auto-criada)
  workConfirmSheet: 'Work Confirmations',    // v5.89: motorista confirma dias/horas da quinzena (confirmar-horas.html; auto-criada)
  pausesSheet: 'Driver Pauses',              // v6.01: PAUSE/RESUME do app dos motoristas (auto-criada)
  opsLeadsSheet: 'Ops Leads',                // v6.01: lista do "ops lead de hoje" do check-in (auto-criada; o admin preenche)
  assetsPhotoFolderId: '',                  // v5.23: opcional — Drive folder ID pras fotos do form semanal. Se vazio usa parent da spreadsheet
  pmoNotesSheet: 'PMO Notes',                // v5.24: aba pra notes/coments do pmo.html (auto-criada na primeira chamada)
  finesSheet: 'Fines LATAM',
  vehicleIssuesSheet: 'Vehicle Issues Tracking',
  // v5.16: cash flow
  cashTransferSheet: 'Cash Transfer Management',
  cashReceiptsBrSheet: 'Cash Receipts BR',
  cashReceiptsHcSheet: 'Cash Receipts HC',
  cashReceiptsFolderName: 'cash_receipts_uploads',  // pasta no Drive (auto-criada)
  // v5.25: argentina cash divergencias (ar-divergencias.html)
  argentinaCashSheet: 'Argentina Cash',
  argentinaCashFolderId: '1FfKbF6yuvNDBU7ID-7SGv9apobf0xiTX',  // pasta fixa no Drive pra anexos
  // v5.34: recrutamento (recruitment.html)
  recruitmentSheet: 'Recruitment',
  // v5.35: timesheet/payroll (timesheet.html) — leitura crua da aba pra exibir horas + valor hora
  timesheetTabSheet: 'Timesheet',
  // v5.40: ajustes de payroll (reembolsos/bônus/descontos) lançados pelo super admin no timesheet.html
  payrollAdjustmentsSheet: 'Payroll Adjustments',
  // v5.42: MyMaps (ops-map.html) — uploads mensais do Google MyMaps (KML/KMZ → GeoJSON)
  myMapsSheet: 'MyMaps Uploads',           // metadados dos uploads (auto-criada)
  myMapsFolderName: 'LATAM MyMaps Uploads', // pasta no Drive (auto-criada), subpasta por país
  // v5.46: curadoria de VIDs vira tri-estado (Active | Inactive | Cancelled) na coluna Status
  vidStatusSheet: 'VID Status',            // curadoria manual de VIDs ativos por país (auto-criada)
  // v5.76: documentos dos motoristas (driver-docs.html) — CPF/DNI + CNH + fotos
  driverDocsSheet: 'Driver Documents',            // metadados dos envios (auto-criada)
  scopeAssignmentsSheet: 'Scope Assignments',     // v5.77: áreas do country_scopes atribuídas a motoristas (auto-criada)
  driverDocsFolderName: 'LATAM Driver Documents', // pasta raiz no Drive (auto-criada): país > motorista
  // v5.81: dados da CTS vêm do "CTS Mirror" (cópia de hora em hora da planilha
  // da CTS, feita pelo cts-mirror.gs na conta aceolution). Mais confiável que
  // a RAW CTS DATA / CTS Goal Management da Mastersheet. Se o espelho falhar,
  // cai na aba da Mastersheet. Ver bloco "CTS MIRROR" mais abaixo.
  ctsMirrorId: '18lTqa5I0bNcPiLCXUpid9dGT19x4r7vTlKZ7b23C_NM',
  ctsMirrorKmsSheet: 'KMS',
  ctsMirrorTargetsSheet: 'Targets',
  ctsMirrorQcSheet: 'QC',
};

// ================================================================
// CONFIG DE EMAIL (v4)
// ================================================================

const EMAIL_CONFIG = {
  // Lista de destinatários daily/weekly (vírgulas separando múltiplos emails)
  recipients: 'lucas.fuss@aceolution.com',

  // Lista de destinatários do Timesheet quinzenal (você + colegas do RH/payroll)
  // Pode ser igual ou diferente da lista acima
  timesheetRecipients: 'lucas.fuss@aceolution.com, lucas@aceolution.com, bia@aceolution.com',

  // v5.16: notificações de cash requests/receipts (pedidos de dinheiro/reembolso)
  cashRecipients: 'lucas.fuss@aceolution.com',

  // v5.85: resumo semanal de cash (pedidos + recibos da semana passada), toda segunda.
  // Ver sendWeeklyCashDigest / setupWeeklyCashDigest.
  cashDigestRecipients: 'bia@aceolution.com, santhosh.b@aceolution.com, priyaspb@aceolution.com',
  cashDigestHour: 8,  // 8h SP = 16:30 na Índia

  // v5.88: aviso de troca de disco (botão TROCA DE DISCO no app) — quem trocou, de onde, códigos e fotos.
  diskSwapRecipients: 'davidromero@aceolution.com',

  // Link público do dashboard (pra botão "Abrir dashboard" nos emails)
  dashboardUrl: 'https://addcoolnamehere.github.io/latam-driver-checkin/dashboard.html',

  // Horário dos triggers (em hora de SP / UTC-3)
  dailyHour: 9,     // 9h da manhã
  weeklyHour: 9,    // 9h da manhã também
  weeklyDay: ScriptApp.WeekDay.MONDAY,  // toda segunda
  timesheetHour: 8, // 8h da manhã nos dias 1 e 15

  // Threshold de "sem check-in" pro email diário (em horas)
  missingThresholdHours: 48,

  // Só manda email se tem algo pra reportar
  skipEmptyDailyReports: true,

  // v5.99: relatórios da América do Norte (EUA/Canadá), em inglês — diário + semanal (segunda) às
  // ~12h30 de Nova Jersey (escritório). Fuso America/New_York (horário de verão automático).
  // v6.11: era 10h30 NJ = 7h30 na Califórnia, antes do pessoal da costa oeste fazer check-in (eles
  // entram ~7h15–8h PT). 12h30 NJ = 9h30 PT = 11h30 CT. Script Property NA_REPORT_TIME ("HH:MM", 24h,
  // hora de NJ) troca o horário sem reimplantar — depois roda setupNaReportTriggers() no editor.
  // Destinatários: vazio = os mesmos do `recipients`; a Script Property NA_REPORT_RECIPIENTS manda
  // mais que isto (dá pra trocar sem reimplantar). Ver sendNaDailyReport / setupNaReportTriggers.
  // v6.05: NA_DAILY_EXTRA (vírgulas) soma gente SÓ no diário NA (showNaReportRecipients() mostra as listas).
  naRecipients: '',
  // v6.01: aviso de PAUSE/RESUME do app vai pra MESMA turma dos relatórios: EUA/Canadá → destinatários NA
  // (NA_REPORT_RECIPIENTS); resto → `recipients`. A Script Property PAUSE_NOTIFY (vírgulas) soma gente nos dois.
  // v6.07: o motorista que pausou vai em CÓPIA (cc) — PAUSE_CC_DRIVER = no desliga.
  naTimeZone: 'America/New_York',
  naReportHour: 12,     // v6.11: era 10
  naReportMinute: 30,
};


// ================================================================
// ENDPOINTS GET (leitura)
// ================================================================

function doGet(e) {
  try {
    const action = e.parameter.action || 'getDrivers';

    // ---- Endpoints originais (portal de check-in) ----

    if (action === 'getDrivers') {
      // v5.32: inclui drivers em offboarding pro check-in não deixar ninguém de fora
      // v5.51: cache de 30min — a lista quase não muda e a leitura da HR inteira é cara
      // v5.84: inclui quem está de FÉRIAS (Situation=Vacation) + campo situation —
      // o app dos motoristas faz login por essa lista e mostra "de férias".
      // Chave v2: a lista mudou de formato, não reaproveita o cache antigo.
      const cache = CacheService.getScriptCache();
      const cached = cache.get('checkin_drivers_v3');
      if (cached) return jsonResponse({ success: true, drivers: JSON.parse(cached), cached: true });
      const drivers = getActiveDrivers(true, true);
      try { cache.put('checkin_drivers_v3', JSON.stringify(drivers), 1800); } catch (e) {}
      return jsonResponse({ success: true, drivers: drivers });
    }

    if (action === 'getBase') {
      const email = e.parameter.email;
      return jsonResponse({ success: true, base: getDriverBase(email) });
    }

    if (action === 'getLastArea') {
      const email = e.parameter.email;
      return jsonResponse({ success: true, area: getDriverLastArea(email) });
    }

    // ---- Endpoints v2 (dashboard) ----

    if (action === 'getDriversFull') {
      return jsonResponse({ success: true, drivers: getDriversWithAddress() });
    }

    if (action === 'getDashboardData') {
      const days = parseInt(e.parameter.days) || 7;
      return jsonResponse({ success: true, data: getDashboardData(days) });
    }

    if (action === 'getDriverHistory') {
      const email = e.parameter.email;
      const days = parseInt(e.parameter.days) || 30;
      return jsonResponse({ success: true, history: getDriverHistory(email, days) });
    }

    // v5.4: check-ins por período (dia específico ou range) — pra filtros específicos do dashboard
    if (action === 'getCheckinsByPeriod') {
      const startDate = e.parameter.startDate; // 'YYYY-MM-DD'
      const endDate = e.parameter.endDate || startDate;
      return jsonResponse({ success: true, checkins: getCheckinsByPeriod(startDate, endDate) });
    }

    // v5.5: dados de transações Ramp (cartões corporativos) — pra dashboard separado
    if (action === 'getRampData') {
      const startDate = e.parameter.startDate; // 'YYYY-MM-DD'
      const endDate = e.parameter.endDate || startDate;
      return jsonResponse({ success: true, data: getRampData(startDate, endDate) });
    }

    // v5.18: Cash transactions (pedidos + recibos) - pra ramp.html sub-aba Cash
    if (action === 'getCashTransactions') {
      const startDate = e.parameter.startDate;
      const endDate = e.parameter.endDate || startDate;
      return jsonResponse({ success: true, data: getCashTransactions_(startDate, endDate) });
    }

    // v5.19: base do driver (pra mapa do modal de transação cash)
    if (action === 'getDriverBase') {
      const email = e.parameter.email;
      if (!email) return jsonResponse({ success: false, error: 'email obrigatório' });
      return jsonResponse({ success: true, base: getDriverBase(email) });
    }

    // v5.21: info consolidada do driver pro modal do driver no ramp.html
    if (action === 'getDriverInfo') {
      const email = e.parameter.email;
      const name = e.parameter.name;
      if (!email && !name) return jsonResponse({ success: false, error: 'email ou name obrigatório' });
      return jsonResponse({ success: true, info: getDriverInfo_(email, name) });
    }

    // v5.6: lista de drivers ativos com eficiência (pra seletor + rankings na driver-profile)
    if (action === 'getDriversList') {
      return jsonResponse({ success: true, drivers: getDriversList_() });
    }

    // v5.25: lista de motoristas argentinos ativos (pra ar-divergencias.html)
    if (action === 'getArgentinaDrivers') {
      return jsonResponse({ success: true, drivers: getArgentinaDrivers_() });
    }

    // v5.29: scope das areas de coleta por pais (pra country_scopes.html)
    // Le aba "CSV ARGENTINA" ou "CSV COLOMBIA" da MASTERSHEET
    // v5.34: dados da aba Recruitment (resumo por país + lista de vagas abertas)
    if (action === 'getRecruitmentData') {
      return jsonResponse({ success: true, data: getRecruitmentData_() });
    }

    if (action === 'getCountryScope') {
      const country = String(e.parameter.country || '').toUpperCase();
      return jsonResponse({ success: true, areas: getCountryScope_(country) });
    }

    // v5.77: atribuições de áreas → motoristas (country_scopes.html)
    if (action === 'getScopeAssignments') {
      const country = String(e.parameter.country || '').toUpperCase();
      return jsonResponse({ success: true, assignments: getScopeAssignments_(country) });
    }

    // v5.31: lista de divergencias da aba 'Argentina Cash' (pra ar-divergencias-admin.html)
    if (action === 'getArgentinaCashSubmissions') {
      return jsonResponse({ success: true, submissions: getArgentinaCashSubmissions_() });
    }

    // v5.6: payload completo de profile do driver (eficiência + idle + VID + base)
    if (action === 'getDriverProfile') {
      const email = e.parameter.email;
      if (!email) return jsonResponse({ success: false, error: 'email obrigatório' });
      return jsonResponse({ success: true, profile: getDriverProfile_(email) });
    }

    // v5.39: cronograma compartilhado do lançamento AR (ar-launch-calendar.html)
    if (action === 'getArLaunchSchedule') {
      return jsonResponse({ success: true, schedule: getArLaunchSchedule_() });
    }

    // v5.91: HR Global configurada? (só contagens, sem dado pessoal)
    if (action === 'getHrGlobalStatus') {
      return jsonResponse(getHrGlobalStatus_());
    }

    // v5.6: ping de saúde — retorna versão deployada (útil pra debugar deploys)
    if (action === 'ping') {
      // Faz uma chamada real à getDriversList_ pra confirmar que a função existe
      // E retorna stats de eficiência. Se isso funcionar, deploy tá certo.
      let stats = { error: null, totalDrivers: 0, withEff: 0, sampleEff: null };
      try {
        const list = getDriversList_();
        stats.totalDrivers = list.length;
        stats.withEff = list.filter(d => d.efficiency !== null && d.efficiency > 0).length;
        const sample = list.find(d => d.efficiency > 0);
        if (sample) stats.sampleEff = { name: sample.name, eff: sample.efficiency };
      } catch (err) {
        stats.error = String(err);
      }
      return jsonResponse({
        success: true,
        version: 'v6.12',   // v6.12: horas confirmadas no confirmar-horas → dias da aba da ACE (Worked = Approved; Final intocado) — prévia ?action=fillAceFromConfirmations, gravar fillAceArgentinaConfirmedNow() · v6.11: relatórios NA às ~12h30 NJ (era 10h30 — a Califórnia ainda não tinha feito check-in) + Script Property NA_REPORT_TIME · v6.10: Plano 2027 — admissão CLT no fuso de São Paulo (vinha 1 dia antes) · v6.09: Plano 2027 — custo pra demitir (CLT, Brasil): admissão da Mastersheet (Joining Date/Renovation Date) + cotação do dólar · v6.08: trocas — "com quem foi" (motorista | warehouse da ACERTUS) + "Outro" vai pra revisão (swap-review.html: adicionar à lista ou trocar por um existente) + listas só do país do motorista · Plano 2027: assignar áreas do My Maps (aba Áreas Assignadas) · v6.07: motorista vai em cópia nos e-mails de pausa/retomada (PAUSE_CC_DRIVER=no desliga) · v6.06: check-ins de teste NA (01–02/12) ficam na planilha mas somem de toda leitura (isTestCheckinTs_) · v6.05: limpeza dos testes NA corta em 02/12 17:16 NY (não pega o checkout real das 19h22) + Script Property NA_DAILY_EXTRA (gente só no diário NA) · v6.03: admin pode ganhar páginas extras de super admin + pages[] aceita pasta (/2027/) · v6.02: aba Trocas do app (VID swap + troca de disco entre motoristas), documentos do carro no driver-docs, limpeza dos check-ins de teste NA · v6.01: PAUSE/RESUME no app (aba Driver Pauses + e-mail), ops lead do dia no check-in (aba Ops Leads + coluna Ops Lead) · v6.00: solicitação de acesso ao portal (request-access.html → planilha própria + e-mail; aprovar/recusar no admin-users) + regiões por usuário no auth.js · v5.99: relatórios NA + correções da planilha dos EUA + dedupe HR Global + payroll NA · v5.98: América do Norte (Mastersheet RH)
        ctsSource: _rawCtsSourceUsed,   // 'mirror' (CTS Mirror) | 'mastersheet' (fallback)
        portalHr: portalHrStatus_(),    // v5.98: { configured, syncedMinAgo, naSyncedMinAgo } — só Script Properties
        endpoints: ['getDrivers', 'getBase', 'getDashboardData', 'getDriverHistory',
                    'getCheckinsByPeriod', 'getRampData', 'getDriversList', 'getDriverProfile',
                    'getDriverCalendar', 'getVidCalendar', 'getAvailableMonths',
                    'getDriverSsds', 'getDriverVehicleIssues',
                    'getLastAssetsForm', 'getDriverDisks', 'getDiskOverview', 'POST diskSwap', 'POST diskHandover', 'POST vidSwap', 'getPMONotes', 'getArgentinaDrivers',
                    'getCountryScope', 'getDriverDocsStatus',
                    'getScopeAssignments', 'POST saveScopeAssignments', 'POST deleteScopeAssignments',
                    'POST analyzeDriver', 'POST saveVehicleIssue', 'POST assetWeekly',
                    'POST savePMONote', 'POST editPMONote', 'POST deletePMONote',
                    'POST submitArgentinaCash', 'POST submitDriverDocs', 'POST updateAuthUsers',
                    'POST requestAccess', 'POST getAccessRequests', 'POST resolveAccessRequest',
                    'getSwapPlaces', 'POST getSwapOthers', 'POST resolveSwapOther',
                    'getOpsLeads', 'getShiftState', 'POST pauseShift', 'POST resumeShift',
                    'previewDailyReport', 'previewNaDailyReport', 'previewNaWeeklyReport',
                    'getRecruitmentData', 'getTimesheetTab', 'getPayrollCheckin', 'getCtsTimesheet', 'getWorkConfirmations', 'POST saveWorkConfirmation', 'fillAceFromConfirmations', 'writeAceHours', 'POST writeAceHoursManual',
                    'getPayrollAdjustments', 'POST savePayrollAdjustment', 'POST deletePayrollAdjustment',
                    'getCrimeOverlay',
                    'getArLaunchSchedule', 'POST saveArLaunchSchedule',
                    'listMyMaps', 'getMyMap', 'POST saveMyMap',
                    'getTkmReportOptions', 'getTkmReport', 'getFleetVids',
                    'getVidStatus', 'POST saveVidStatus',
                    'getClientMetrics', 'getClientMetricsBatch', 'getClientWeeks', 'getVidCounts', 'previewWeeklyReport',
                    'POST saveGlobalDriver', 'getHrGlobalStatus', 'POST getHrGlobal',
                    'POST getPlan2027', 'POST importPlan2027', 'POST geocodePlan2027', 'POST savePlan2027Geo',
                    'POST savePlan2027Decision', 'POST savePlan2027Map', 'POST getPlan2027Map', 'POST deletePlan2027Map', 'POST updatePlan2027Map',
                    'POST assignPlan2027Area', 'POST unassignPlan2027Area'],
        timestamp: new Date().toISOString(),
        diagnostic: stats,
      });
    }

    // ---- Endpoints v3 (dados calculados da mastersheet) ----

    if (action === 'getHotelModeByCountry') {
      return jsonResponse({ success: true, countries: getHotelModeByCountry() });
    }

    // v5.97: prévia do relatório semanal renderizada no navegador — só monta o HTML, NÃO envia e-mail
    if (action === 'previewWeeklyReport') {
      const r = buildWeeklyReport_();
      return HtmlService.createHtmlOutput('<p style="font:12px Arial;color:#64748B;max-width:680px;margin:12px auto;">Prévia · nada foi enviado · assunto: ' +
        r.subject.replace(/</g, '&lt;') + '</p>' + r.html).setTitle('Prévia — LATAM Weekly');
    }

    // v5.99: prévias dos outros relatórios — só montam o HTML, NÃO enviam e-mail.
    // previewDailyReport = diário LATAM (PT) · previewNaDailyReport / previewNaWeeklyReport = América do Norte (EN)
    if (action === 'previewDailyReport' || action === 'previewNaDailyReport' || action === 'previewNaWeeklyReport') {
      const isNa = action !== 'previewDailyReport';
      const r = !isNa ? buildDailyReport_() : (action === 'previewNaDailyReport' ? buildNaDailyReport_() : buildNaWeeklyReport_());
      const note = isNa ? 'Preview · nothing was sent · subject: ' : 'Prévia · nada foi enviado · assunto: ';
      return HtmlService.createHtmlOutput('<p style="font:12px Arial;color:#64748B;max-width:680px;margin:12px auto;">' + note +
        r.subject.replace(/</g, '&lt;') + '</p>' + r.html)
        .setTitle(action === 'previewDailyReport' ? 'Prévia — LATAM Daily' : (action === 'previewNaDailyReport' ? 'Preview — NA Daily' : 'Preview — NA Weekly'));
    }

    if (action === 'getHotelModeByDriver') {
      return jsonResponse({ success: true, drivers: getHotelModeByDriver() });
    }

    // Debug: lista exatamente os headers da linha 11 com posição/tamanho
    if (action === 'debugHeaders') {
      const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
      const sheet = getSheetWithFallback_(ss, CONFIG.dashboardHmSheet, ['DASHBOARD', 'Dashboard', 'Dashboard (HM)']);
      const lastCol = sheet.getLastColumn();
      const headers = sheet.getRange(11, 1, 1, lastCol).getValues()[0];
      const debug = headers.map((h, i) => ({
        col: String.fromCharCode(65 + i),
        index: i,
        raw: h,
        type: typeof h,
        length: String(h || '').length,
        trimmed: String(h || '').trim(),
      }));
      return jsonResponse({ success: true, lastCol: lastCol, headers: debug });
    }

    if (action === 'getCtsGoals') {
      return jsonResponse({ success: true, goals: getCtsGoals() });
    }

    // v5.2: dados das abas DRIVER CALENDAR e VID CALENDAR
    if (action === 'getDriverCalendar') {
      const monthYear = e.parameter.month;  // ex: '4.2026' (opcional)
      if (monthYear) {
        return jsonResponse({ success: true, data: getDriverCalendarByMonth_(monthYear) });
      }
      return jsonResponse({ success: true, data: getDriverCalendar() });
    }

    if (action === 'getVidCalendar') {
      // VID CALENDAR não tem multi-mês — sempre retorna o mês atual.
      // O monthYear, se passado, é só passado de volta no payload pra UI saber.
      const monthYear = e.parameter.month;
      const data = getVidCalendar();
      if (monthYear && monthYear !== (data.month + '.' + data.year)) {
        // Se pediram outro mês, marca que VID Calendar não tem
        data._monthMismatch = true;
        data._requestedMonth = monthYear;
      }
      return jsonResponse({ success: true, data: data });
    }

    // v5.7: lista de meses disponíveis na RAW CTS DATA (pra dropdown no PDF export)
    if (action === 'getAvailableMonths') {
      return jsonResponse({ success: true, months: getAvailableMonths_() });
    }

    // v5.15: dados consolidados pro Monthly Business Review (PPTX)
    if (action === 'getMonthlyReportData') {
      const month = parseInt(e.parameter.month, 10);
      const year = parseInt(e.parameter.year, 10);
      if (!month || !year) return jsonResponse({ success: false, error: 'month/year obrigatórios' });
      return jsonResponse({ success: true, data: getMonthlyReportData_(month, year) });
    }

    // v5.43: opções pros dropdowns do export TKM Report (meses/anos dos seletores B9/D9 + países)
    if (action === 'getTkmReportOptions') {
      return jsonResponse(getTkmReportOptions_());
    }

    // v5.43: dados do TKM Monthly Report pro PDF (big numbers + lista de motoristas) por mês/ano/país
    if (action === 'getTkmReport') {
      const month = parseInt(e.parameter.month, 10);
      const year = parseInt(e.parameter.year, 10);
      const country = e.parameter.country || 'ALL';
      if (!month || !year) return jsonResponse({ success: false, error: 'month/year obrigatórios' });
      return jsonResponse(getTkmReport_(month, year, country));
    }

    // v5.58: portal do CLIENTE (client-metrics.html) — KPIs + lista de motoristas
    // por país/mês, derivado direto da RAW CTS DATA (inclui Map Type: swarm/churn).
    // Público (sem login) — só dados operacionais agregados, nada financeiro.
    if (action === 'getClientMetrics') {
      const month = parseInt(e.parameter.month, 10) || null;
      const year = parseInt(e.parameter.year, 10) || null;
      const country = e.parameter.country || 'ALL';
      // v5.59: CACHE DE SERVIDOR (30min). A montagem é cara (lê a RAW CTS
      // inteira) — 45s+ por chamada. Sem isso, CADA visitante do portal
      // público pagaria esse custo e estouraria o timeout do frontend.
      // ?nocache=1 força recalcular.
      const cacheKey = 'clientMetrics_' + month + '_' + year + '_' + country;
      const cache = CacheService.getScriptCache();
      if (e.parameter.nocache !== '1') {
        const hit = cache.get(cacheKey);
        if (hit) return ContentService.createTextOutput(hit).setMimeType(ContentService.MimeType.JSON);
      }
      const payload = getClientMetrics_(month, year, country);
      if (payload && payload.success) {
        try {
          const str = JSON.stringify(payload);
          // limite do CacheService é 100KB por chave — acima disso, só não cacheia
          if (str.length < 95000) cache.put(cacheKey, str, 1800);
          else Logger.log('getClientMetrics: payload ' + str.length + 'B — grande demais pro cache');
        } catch (e2) { Logger.log('getClientMetrics cache falhou: ' + e2); }
      }
      return jsonResponse(payload);
    }

    // v5.72: visão SEMANAL do portal do cliente (/cts-data, aba "Weekly").
    // Devolve as últimas N semanas de uma vez — ler a RAW CTS é o custo, e ela
    // é lida uma vez só. A página troca de semana e compara duas sem refetch.
    // Público (sem login), mesmo escopo do getClientMetrics.
    if (action === 'getClientWeeks') {
      const weeksBack = parseInt(e.parameter.weeks, 10) || 8;
      const cacheKey = 'clientWeeks_' + weeksBack;
      const cache = CacheService.getScriptCache();
      if (e.parameter.nocache !== '1') {
        const hit = cache.get(cacheKey);
        if (hit) return ContentService.createTextOutput(hit).setMimeType(ContentService.MimeType.JSON);
      }
      const payload = getClientWeeks_(weeksBack);
      if (payload && payload.success) {
        try {
          const str = JSON.stringify(payload);
          if (str.length < 95000) cache.put(cacheKey, str, 1800);
          else Logger.log('getClientWeeks: payload ' + str.length + 'B — grande demais pro cache');
        } catch (e2) { Logger.log('getClientWeeks cache falhou: ' + e2); }
      }
      return jsonResponse(payload);
    }

    // v5.64: batch pro snapshot do portal — ALL + cada país numa requisição só.
    // Como tudo roda no MESMO doGet, o _rawCtsCache (e o _activeCarsCache) são
    // reaproveitados: a RAW CTS é lida 1x em vez de 1x por país. Corta o tempo
    // de geração do snapshot de ~5min pra ~1-2min. Uso interno (GitHub Action).
    if (action === 'getClientMetricsBatch') {
      const month = parseInt(e.parameter.month, 10) || null;
      const year = parseInt(e.parameter.year, 10) || null;
      const all = getClientMetrics_(month, year, 'ALL');
      const out = { success: true, all: all, byCountry: {} };
      if (all && all.success && Array.isArray(all.countries)) {
        all.countries.forEach(function (c) {
          out.byCountry[c] = getClientMetrics_(all.month, all.year, c);
        });
      } else {
        out.success = false;
        out.error = (all && all.error) || 'falha no ALL';
      }
      return jsonResponse(out);
    }

    // v5.44: frota inteira por VID — última posição conhecida de cada VID (pro ops-map)
    if (action === 'getFleetVids') {
      return jsonResponse({ success: true, vids: getFleetVids_() });
    }

    // v5.45: curadoria manual de VIDs ativos por país (ops-map admin)
    if (action === 'getVidStatus') {
      return jsonResponse({ success: true, status: getVidStatus_() });
    }

    // v5.67: contagem de VIDs por país a partir da curadoria (aba VID Status).
    // Endpoint leve — o dashboard usa isso em vez de recalcular tudo, e é a
    // MESMA fonte que o portal do cliente (/cts-data). Curou no ops-map →
    // muda nos dois.
    if (action === 'getVidCounts') {
      const counts = getVidStatusCountsByCountry_();
      let fleetSrc = { byCountry: {} };
      try { fleetSrc = getClientFleetStatus_(); } catch (e) { Logger.log('getVidCounts: frota falhou: ' + e); }
      const out = {};
      let totalActive = 0;
      for (const k in counts) {
        const ref = fleetSrc.byCountry[k] || {};
        out[k] = {
          active: counts[k].active,
          inactive: counts[k].inactive,
          cancelled: counts[k].cancelled,
          curated: counts[k].curated,
          fleetCalendar: safeNumber(ref.fleet),
        };
        totalActive += counts[k].active;
      }
      return jsonResponse({ success: true, byCountry: out, totalActive: totalActive });
    }

    // v5.16: drivers ativos agrupados por país (pra dropdown na cash.html)
    if (action === 'getActiveDriversByCountry') {
      return jsonResponse({ success: true, drivers: getActiveDriversByCountry_() });
    }

    // v6.01: lista do "ops lead de hoje" (check-in) — aba "Ops Leads": Nome | País (vazio = todos) | Ativo
    if (action === 'getOpsLeads') {
      return jsonResponse(getOpsLeads_());
    }
    // v6.01: pausa aberta do motorista (home do app: mostra RESUME/CHECKOUT). O app chama com nocache=1.
    if (action === 'getShiftState') {
      return jsonResponse(getShiftState_(e.parameter.email));
    }
    // v6.08: trocas (vid-swap/disk-swap) — warehouses do país + extras aprovados. PÚBLICO: sem contato da planilha.
    if (action === 'getSwapPlaces') {
      return jsonResponse(getSwapPlaces_(e.parameter.country || ''));
    }

    // v5.14: lista de SSDs do driver (pro dropdown no check-in)
    if (action === 'getDriverSsds') {
      const email = e.parameter.email;
      if (!email) return jsonResponse({ success: false, error: 'email obrigatório' });
      // v5.51: cache de 30min por motorista — discos quase não mudam no dia
      const ssdCache = CacheService.getScriptCache();
      const ssdKey = 'checkin_ssds_' + email;
      const ssdCached = ssdCache.get(ssdKey);
      if (ssdCached) return jsonResponse({ success: true, ssds: JSON.parse(ssdCached), cached: true });
      const ssds = getDriverSsdsByEmail_(email);
      try { ssdCache.put(ssdKey, JSON.stringify(ssds), 1800); } catch (e) {}
      return jsonResponse({ success: true, ssds: ssds });
    }

    // v5.14: issues abertas/em-andamento de um driver (pro driver-profile)
    if (action === 'getDriverVehicleIssues') {
      const email = e.parameter.email;
      if (!email) return jsonResponse({ success: false, error: 'email obrigatório' });
      return jsonResponse({ success: true, issues: getDriverVehicleIssues_(email) });
    }

    // v5.23: última resposta do driver na aba Assets Management (pré-fill do form semanal)
    // OBS: match por email aqui (diferente do getDriverAssets_(vid) privado que match por VID)
    if (action === 'getLastAssetsForm') {
      const email = e.parameter.email;
      if (!email) return jsonResponse({ success: false, error: 'email obrigatório' });
      return jsonResponse({ success: true, assets: getLastAssetsForm_(email) });
    }

    // v5.86: discos que estão com o motorista (aba SSD Tracking) + transferências
    // que outros motoristas fizeram pra ele e ainda não foram confirmadas.
    if (action === 'getDriverDisks') {
      const email = e.parameter.email;
      if (!email) return jsonResponse({ success: false, error: 'email obrigatório' });
      return jsonResponse(Object.assign({ success: true }, getDriverDisks_(email)));
    }

    // v5.87: página de discos (disks.html) — todos os discos, quem tem, transferências, devoluções.
    if (action === 'getDiskOverview') {
      return jsonResponse(Object.assign({ success: true }, getDiskOverview_()));
    }

    // v5.24: PMO Notes — lista/filtra notes do pmo.html
    // Suporta ?limit=N (default 200) e ?driverEmail=... (filtra server-side opcional)
    if (action === 'getPMONotes' || action === 'getAllPMONotes') {
      return jsonResponse(getPMONotesHandler_(e));
    }

    // v5: folha de ponto — retorna check-ins + checkouts agregados por dia/driver
    if (action === 'getTimesheet') {
      const startDate = e.parameter.startDate; // 'YYYY-MM-DD'
      const endDate = e.parameter.endDate;     // 'YYYY-MM-DD'
      return jsonResponse({ success: true, rows: getTimesheet(startDate, endDate) });
    }

    // v5.35: timesheet/payroll — leitura crua da aba "Timesheet" (headers + rows)
    // Frontend (timesheet.html) faz auto-discovery das colunas
    if (action === 'getTimesheetTab') {
      return jsonResponse(getTimesheetTab_());
    }

    // v5.53: payroll derivado do check-in — horas "aprovadas" + salario base por driver.
    // ?start=YYYY-MM-DD&end=YYYY-MM-DD (default: quinzena corrente 1-15 / 16-fim).
    if (action === 'getPayrollCheckin') {
      return jsonResponse(getPayrollCheckin_(e.parameter.start, e.parameter.end));
    }

    // v5.79: folha de ponto da RAW CTS — horas de sistema ligado por motorista/dia.
    // ?startDate=YYYY-MM-DD&endDate=YYYY-MM-DD (default: quinzena corrente). Dado CRU;
    // a regra de crédito (≥3h = dia cheio etc.) é aplicada no dashboard.
    if (action === 'getCtsTimesheet') {
      return jsonResponse(getCtsTimesheet_(e.parameter.startDate, e.parameter.endDate));
    }

    // v5.89: confirmações de dias/horas dos motoristas (confirmar-horas.html).
    // ?startDate=&endDate= (período exato, opcional) &email= (opcional). Só o envio mais recente.
    if (action === 'getWorkConfirmations') {
      return jsonResponse(getWorkConfirmations_(e.parameter.startDate, e.parameter.endDate, e.parameter.email));
    }

    // v5.55: escreve as horas calculadas na coluna "Hrs Worked" da aba REAL da quinzena na ACE.
    // ?tab=<nome exato da aba>&start=&end=&confirm=1. Sem &tab = lista as abas; sem confirm=1 = DRY-RUN.
    // v5.83: prévia das horas da Argentina na ACE (gravar = fillAceArgentinaNow / gatilho)
    if (action === 'fillAceArgentina') {
      return jsonResponse(fillAceArgentina_(e.parameter.tab || '', false));
    }

    // v6.12: prévia das horas confirmadas (confirmar-horas) → dias da aba da ACE. GET nunca grava;
    // gravar = fillAceArgentinaConfirmedNow() no editor.
    if (action === 'fillAceFromConfirmations') {
      return jsonResponse(fillAceFromConfirmations_({
        country: e.parameter.country || 'argentina', start: e.parameter.start, end: e.parameter.end,
        tab: e.parameter.tab || '', confirm: false,
      }));
    }

    if (action === 'writeAceHours') {
      return jsonResponse(writeAceHours_(e.parameter.tab, e.parameter.start, e.parameter.end, e.parameter.confirm));
    }

    // v5.40: ajustes de payroll (reembolsos/bônus/descontos) por driver+quinzena
    // ?quinzena=YYYY-MM-DD filtra pra uma quinzena específica (opcional)
    if (action === 'getPayrollAdjustments') {
      return jsonResponse(getPayrollAdjustments_(e.parameter.quinzena || ''));
    }

    // v5.41: overlay de risco/crime no dashboard — proxy + cache da API do Fogo Cruzado
    // ?days=30 (default, max 90). Retorna pontos {lat,lng,date,city,state,reason,victims,policeAction}
    // dos 4 estados cobertos (RJ/PE/BA/PA). Token email/senha em PropertiesService.
    if (action === 'getCrimeOverlay') {
      const days = Math.min(90, Math.max(1, parseInt(e.parameter.days, 10) || 30));
      return jsonResponse(getCrimeOverlay_(days));
    }

    // v5.42: MyMaps (ops-map.html) — lista os uploads (opcional ?country=AR) e serve o GeoJSON
    if (action === 'listMyMaps') {
      return jsonResponse({ success: true, maps: listMyMaps_(e.parameter.country || '') });
    }
    if (action === 'getMyMap') {
      return jsonResponse(getMyMap_(e.parameter.fileId));
    }

    // v5.76: quem já mandou os documentos (driver-docs.html avisa "você já enviou em ...").
    // Só nome/país/data — nunca número de documento (endpoint é público).
    if (action === 'getDriverDocsStatus') {
      return jsonResponse({ success: true, submissions: getDriverDocsStatus_() });
    }

    return jsonResponse({ success: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonResponse({ success: false, error: err.toString() });
  }
}


// ================================================================
// ENDPOINT POST (gravação de check-ins)
// ================================================================

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);

    // v5.91: cadastro global (driver-registration.html) → planilha HR Global, NUNCA a Mastersheet
    if (data.type === 'saveGlobalDriver') {
      return jsonResponse(saveGlobalDriver_(data));
    }
    // v5.92: consulta da HR Global (hr-global.html) — v5.93: sem chave
    if (data.type === 'getHrGlobal') {
      return jsonResponse(getHrGlobal_());
    }
    // v5.94: Plano 2027 (latamace.com/2027/) — planilha própria; só LÊ HR Global e VID Status
    // v5.98: era /Plan2027$/ — savePlan2027Map/Decision/Geo, get/delete/updatePlan2027Map NÃO terminam em "Plan2027"
    // e caíam no "Unknown type" (salvar mapa/decisão nunca funcionou no ar). Agora: qualquer tipo com Plan2027 no nome.
    if (/^[a-z]+Plan2027[A-Za-z]*$/.test(String(data.type || ''))) {
      return jsonResponse(plan2027Dispatch_(data));
    }
    // v6.00: solicitação de acesso ao portal (request-access.html) — PÚBLICO; planilha própria, NUNCA a Mastersheet
    if (data.type === 'requestAccess') {
      return jsonResponse(requestAccess_(data));
    }
    // v6.00: fila de solicitações no admin-users.html (#requests) — só super admin
    if (data.type === 'getAccessRequests' || data.type === 'resolveAccessRequest') {
      if (!isSuperAdminBackend_(data.actorUsername)) {
        return jsonResponse({ success: false, error: 'Permissão negada. Apenas o super admin pode ver/resolver solicitações de acesso.' });
      }
      return jsonResponse(data.type === 'getAccessRequests' ? getAccessRequests_(data) : resolveAccessRequest_(data));
    }
    // v6.08: nomes "fora da lista" das trocas (swap-review.html) — listar / adicionar à lista / trocar. Só super admin.
    if (data.type === 'getSwapOthers' || data.type === 'resolveSwapOther') {
      if (!isSuperAdminBackend_(data.actorUsername)) {
        return jsonResponse({ success: false, error: 'Permissão negada. Apenas o super admin pode revisar os nomes das trocas.' });
      }
      return jsonResponse(data.type === 'getSwapOthers' ? getSwapOthers_(data) : resolveSwapOther_(data));
    }

    // v6.01: PAUSE / RESUME do app (aba própria "Driver Pauses" + e-mail pra turma dos relatórios)
    if (data.type === 'pauseShift') {
      return jsonResponse(pauseShift_(data));
    }
    if (data.type === 'resumeShift') {
      return jsonResponse(resumeShift_(data, 'resume'));
    }

    ensureSheetsExist();

    if (data.type === 'checkin') {
      saveCheckin(data);
      return jsonResponse({ success: true, message: 'Check-in gravado' });
    }

    if (data.type === 'checkout') {
      const result = saveCheckout(data);
      // v6.01: checkout com pausa aberta (não deu RESUME) fecha a pausa — o tempo dela conta como jornada.
      // Nunca derruba o checkout: o ponto do motorista já está gravado acima.
      try { resumeShift_(data, 'checkout'); } catch (err) { Logger.log('[Pause] fechar pausa no checkout falhou: ' + err); }
      return jsonResponse({ success: true, message: result.message, mode: result.mode });
    }

    if (data.type === 'base') {
      saveBase(data);
      return jsonResponse({ success: true, message: 'Base atualizada' });
    }

    // v5.1: edição administrativa de driver (vem do painel Admin do dashboard)
    if (data.type === 'updateDriverInfo') {
      const result = updateDriverInfo(data);
      return jsonResponse({ success: true, message: result.message, mode: result.mode });
    }

    // v5.11: análise IA do driver via Claude API
    if (data.type === 'analyzeDriver') {
      if (!data.email) return jsonResponse({ success: false, error: 'email obrigatório' });
      const result = analyzeDriverWithAi_(data.email);
      return jsonResponse(result);
    }

    // v5.14: registrar/atualizar incidente de veículo (acidente/mech/tech tracking)
    // v5.23: relatório semanal de equipamentos (Assets Management form)
    // v5.88: troca de disco na câmera (botão TROCA DE DISCO no app) — fotos + aviso por e-mail
    if (data.type === 'diskSwap') {
      return jsonResponse(saveDiskSwap_(data));
    }
    // v6.02: aba "Trocas" do app — troca de disco ENTRE motoristas + VID swap (carro muda de mão)
    if (data.type === 'diskHandover') {
      return jsonResponse(saveDiskHandover_(data));
    }
    if (data.type === 'vidSwap') {
      return jsonResponse(saveVidSwap_(data));
    }

    // v5.89: motorista confirma os dias/horas da quinzena (confirmar-horas.html)
    if (data.type === 'saveWorkConfirmation') {
      return jsonResponse(saveWorkConfirmation_(data));
    }

    if (data.type === 'assetWeekly') {
      const result = saveAssetWeekly_(data);
      return jsonResponse({ success: true, message: result.message, photoUrls: result.photoUrls });
    }

    // v5.76: documentos do motorista (driver-docs.html) — CPF/DNI + CNH + fotos pro Drive
    if (data.type === 'submitDriverDocs') {
      return jsonResponse(submitDriverDocs_(data));
    }

    // v5.25: divergências de pagamento Argentina (ar-divergencias.html)
    if (data.type === 'submitArgentinaCash') {
      const result = submitArgentinaCash_(data);
      return jsonResponse(result);
    }

    // v5.24: PMO Notes — salvar note vindo do pmo.html
    if (data.type === 'savePMONote') {
      return jsonResponse(savePMONoteHandler_(data));
    }

    // v5.24: PMO Notes — editar (apenas admin)
    if (data.type === 'editPMONote') {
      if (!isPMOAdminBackend_(data.actorUsername)) {
        return jsonResponse({ success: false, error: 'Permissão negada. Apenas admins podem editar PMO notes.' });
      }
      return jsonResponse(editPMONoteHandler_(data));
    }

    // v5.24: PMO Notes — deletar (apenas admin, soft-delete)
    if (data.type === 'deletePMONote') {
      if (!isPMOAdminBackend_(data.actorUsername)) {
        return jsonResponse({ success: false, error: 'Permissão negada. Apenas admins podem deletar PMO notes.' });
      }
      return jsonResponse(deletePMONoteHandler_(data));
    }

    if (data.type === 'saveVehicleIssue') {
      const result = saveVehicleIssue_(data);
      return jsonResponse({ success: true, message: result.message, mode: result.mode });
    }

    // v5.39: salva cronograma compartilhado do lançamento AR (ar-launch-calendar.html)
    if (data.type === 'saveArLaunchSchedule') {
      return jsonResponse(saveArLaunchSchedule_(data.schedule));
    }

    // v5.42: upload de MyMaps (ops-map.html) — guarda o GeoJSON no Drive + metadados na aba
    if (data.type === 'saveMyMap') {
      return jsonResponse(saveMyMap_(data));
    }

    // v5.45: curadoria de VIDs ativos por país (ops-map admin) — persiste na aba "VID Status"
    if (data.type === 'saveVidStatus') {
      return jsonResponse(saveVidStatus_(data));
    }

    // v5.77: atribuições de áreas do country_scopes.html (upsert por id / delete por ids)
    if (data.type === 'saveScopeAssignments') {
      return jsonResponse(saveScopeAssignments_(data));
    }
    if (data.type === 'deleteScopeAssignments') {
      return jsonResponse(deleteScopeAssignments_(data));
    }

    // v5.40: payroll adjustments (timesheet.html) — só super admin (fuss) lança/remove
    if (data.type === 'savePayrollAdjustment') {
      if (!isSuperAdminBackend_(data.actorUsername)) {
        return jsonResponse({ success: false, error: 'Permissão negada. Apenas o super admin pode lançar valores.' });
      }
      return jsonResponse(savePayrollAdjustment_(data));
    }
    if (data.type === 'deletePayrollAdjustment') {
      if (!isSuperAdminBackend_(data.actorUsername)) {
        return jsonResponse({ success: false, error: 'Permissão negada. Apenas o super admin pode remover valores.' });
      }
      return jsonResponse(deletePayrollAdjustment_(data));
    }

    // v5.56: grava as horas revisadas (payroll.html) na coluna "Hrs Worked" da aba da ACE.
    // { tab, rows:[{name,hours}], confirm }. Sem confirm=1 = dry-run. So super admin.
    if (data.type === 'writeAceHoursManual') {
      if (!isSuperAdminBackend_(data.actorUsername)) {
        return jsonResponse({ success: false, error: 'Permissão negada. Apenas o super admin pode gravar na ACE.' });
      }
      return jsonResponse(writeAceHoursManual_(data));
    }

    // v5.33: super-admin only — atualiza auth.js commitando direto no GitHub via API
    if (data.type === 'updateAuthUsers') {
      if (!isSuperAdminBackend_(data.actorUsername)) {
        return jsonResponse({ success: false, error: 'Permissão negada. Apenas o super admin pode gerenciar usuários.' });
      }
      return jsonResponse(updateAuthUsersHandler_(data));
    }

    // v5.16: pedido de dinheiro (deposita pra driver) — vai pra Cash Transfer Management
    if (data.type === 'saveCashRequest') {
      const result = saveCashRequest_(data);
      return jsonResponse({ success: true, message: result.message, usdAmount: result.usdAmount });
    }

    // v5.16: subir recibo de gasto (reembolso) — vai pra Cash Receipts BR ou HC
    if (data.type === 'saveCashReceipt') {
      const result = saveCashReceipt_(data);
      return jsonResponse({ success: true, message: result.message, usdAmount: result.usdAmount, fileUrl: result.fileUrl });
    }

    // v5.22: admin endpoints (edit/delete cash transactions)
    // Valida que adminUser está na whitelist
    if (data.type === 'updateCashRequest' || data.type === 'updateCashReceipt'
        || data.type === 'deleteCashRequest' || data.type === 'deleteCashReceipt') {
      if (!isCashAdminBackend_(data.adminUser)) {
        return jsonResponse({ success: false, error: 'Permissão negada. Apenas admins podem editar.' });
      }
    }

    if (data.type === 'updateCashRequest') {
      const result = updateCashRequest_(data);
      return jsonResponse({ success: true, message: result.message });
    }
    if (data.type === 'updateCashReceipt') {
      const result = updateCashReceipt_(data);
      return jsonResponse({ success: true, message: result.message });
    }
    if (data.type === 'deleteCashRequest') {
      const result = deleteCashRequest_(data);
      return jsonResponse({ success: true, message: result.message });
    }
    if (data.type === 'deleteCashReceipt') {
      const result = deleteCashReceipt_(data);
      return jsonResponse({ success: true, message: result.message });
    }

    return jsonResponse({ success: false, error: 'Unknown type: ' + data.type });
  } catch (err) {
    return jsonResponse({ success: false, error: err.toString() });
  }
}


// ================================================================
// FUNÇÕES DE LEITURA — ORIGINAIS (portal check-in)
// ================================================================

// v5.84: Situation "Vacation" na HR (férias). Motorista de férias continua sendo
// motorista: entra no app e no check-in (pode voltar antes de a HR mudar o status),
// mas NÃO entra nas contagens de ativos (portal do cliente, metas).
function isVacationSituation_(sit) {
  return /vacation|f[eé]rias|vacaciones/i.test(String(sit || ''));
}

// v5.99: NÃO-CAMPO — gente que está na HR/folha (outro projeto, mas paga por nós) e nunca faz
// check-in. Continua na folha, timesheet, payroll, ACE, HR Global e no login do app (com
// nonField: true no objeto do motorista); sai de toda visão/alerta/lembrete de operação de
// campo (relatórios diário/semanal, discos, dashboard/ops-map, Plano 2027).
// Quem é: Script Property NON_FIELD_EMAILS (e-mails separados por vírgula, ponto e vírgula ou
// espaço) + os SHA-256 abaixo (e-mail em minúsculas, sem espaços). O repo é PÚBLICO: nunca
// escrever o e-mail nem o nome aqui — pra incluir alguém, use a Script Property.
const NON_FIELD_EMAIL_SHA256_ = ['a887078ba298d7effa47d00d526f5f3d855e70e1e8a365975b92fb0d24aaab60'];
let _nonFieldMemo = null;   // por execução: { listed: {email: true}, byEmail: {email: bool} }
function isNonFieldEmail_(email) {
  const em = String(email == null ? '' : email).trim().toLowerCase();
  if (!em) return false;
  if (!_nonFieldMemo) {
    const listed = {};
    try {
      String(PropertiesService.getScriptProperties().getProperty('NON_FIELD_EMAILS') || '')
        .split(/[\s,;]+/).forEach(function (s) { if (s) listed[s.toLowerCase()] = true; });
    } catch (e) { Logger.log('[Non-field] NON_FIELD_EMAILS ilegível: ' + e); }
    _nonFieldMemo = { listed: listed, byEmail: {} };
  }
  const m = _nonFieldMemo;
  if (m.listed[em]) return true;
  if (!(em in m.byEmail)) {
    let hex = '';
    try {
      // computeDigest devolve bytes COM sinal (-128..127) → hex de 2 dígitos por byte
      hex = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, em, Utilities.Charset.UTF_8)
        .map(function (b) { return ((b + 256) % 256).toString(16).padStart(2, '0'); }).join('');
    } catch (e) { Logger.log('[Non-field] SHA-256 falhou: ' + e); }
    m.byEmail[em] = NON_FIELD_EMAIL_SHA256_.indexOf(hex) >= 0;
  }
  return m.byEmail[em];
}

function getActiveDrivers(includeOffboarding, includeVacation) {
  const data = getHrValues_();   // v5.98: Mastersheet RH (LATAM + NA), fallback HR da Mastersheet
  const headers = data[0];

  const nameIdx = hrNameCol_(headers);
  const emailIdx = headers.indexOf('Corporate E-mail');
  const countryIdx = headers.indexOf('Country');
  const situationIdx = headers.indexOf('Situation');
  const cityIdx = headers.indexOf('City');
  const vidIdx = headers.indexOf(PORTAL_HR.vidHeader);   // v5.98: VID fixo (NA — não tem CTS)

  const drivers = [];
  for (let i = 1; i < data.length; i++) {
    const sit = data[i][situationIdx];
    const ok = sit === 'Active' || (includeOffboarding && sit === 'Offboarding') ||
               (includeVacation && isVacationSituation_(sit));
    if (ok && data[i][emailIdx]) {
      drivers.push({
        name: String(data[i][nameIdx] || '').trim(),
        email: String(data[i][emailIdx]).trim(),
        country: String(data[i][countryIdx] || '').trim(),
        city: data[i][cityIdx] || '',
        situation: String(sit || '').trim(),   // v5.84: o app mostra "de férias"
        vid: vidIdx >= 0 ? portalVid_(data[i][vidIdx]) : '',
      });
    }
  }
  drivers.forEach(d => { if (isNonFieldEmail_(d.email)) d.nonField = true; });   // v5.99: fica (login/folha), só marcado

  // v5.77: null-safe — uma linha da HR com e-mail mas sem Country/Name derrubava getDrivers inteiro (TypeError localeCompare)
  drivers.sort((a, b) => String(a.country || '').localeCompare(String(b.country || '')) || String(a.name || '').localeCompare(String(b.name || '')));
  return drivers;
}

/**
 * v5.71: invalida o cache de base de um motorista. Chamar sempre que
 * escrever em Driver Base Location, senão o check-in calcula a distância
 * contra a base antiga.
 */
function invalidateDriverBaseCache_(email) {
  if (!email) return;
  try { CacheService.getScriptCache().remove('drvbase_' + email); } catch (e) {}
}

function getDriverBase(email) {
  if (!email) return null;

  // v5.71: essa leitura varre a aba inteira e custa ~5s — e roda DUAS vezes
  // no envio do motorista (no getBase da tela e de novo dentro do saveCheckin),
  // o que sozinho já dobrava o tempo do POST no pico da manhã.
  const cache = CacheService.getScriptCache();
  const key = 'drvbase_' + email;
  const hit = cache.get(key);
  if (hit !== null) {
    try { return JSON.parse(hit); } catch (e) { /* cache podre — relê */ }
  }

  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = ss.getSheetByName(CONFIG.baseSheet);
  if (!sheet) return null;

  let found = null;
  const data = sheet.getDataRange().getValues();
  for (let i = data.length - 1; i >= 1; i--) {
    if (data[i][1] === email) {
      found = {
        type: data[i][3],
        address: data[i][4],
        lat: data[i][5],
        lng: data[i][6],
        updatedAt: data[i][0],
      };
      break;
    }
  }

  // Guarda inclusive o null: motorista sem base cadastrada não precisa
  // pagar a varredura de novo a cada request.
  try { cache.put(key, JSON.stringify(found), 1800); } catch (e) {}
  return found;
}

function getDriverLastArea(email) {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = ss.getSheetByName(CONFIG.checkinSheet);
  if (!sheet) return null;

  const data = sheet.getDataRange().getValues();
  for (let i = data.length - 1; i >= 1; i--) {
    if (isTestCheckinTs_(data[i][0])) continue;   // v6.06: check-in de teste não conta
    if (data[i][3] === email && data[i][9] && data[i][10]) {
      return {
        lat: data[i][9],
        lng: data[i][10],
        address: data[i][11],
        radius: data[i][12] || 10,
      };
    }
  }
  return null;
}


// ================================================================
// FUNÇÕES DE LEITURA — v2 (dashboard)
// ================================================================

function getDriversWithAddress(includeVacation) {
  const data = getHrValues_();   // v5.98: Mastersheet RH (LATAM + NA), fallback HR da Mastersheet
  const headers = data[0];
  const vidIdx = headers.indexOf(PORTAL_HR.vidHeader);   // v5.98

  const nameIdx = hrNameCol_(headers);
  const emailIdx = headers.indexOf('Corporate E-mail');
  const countryIdx = headers.indexOf('Country');
  const situationIdx = headers.indexOf('Situation');
  const cityIdx = headers.indexOf('City');
  const zipIdx = headers.indexOf('Zip Code');
  const addressIdx = headers.indexOf('Full Adress');
  const homeLatIdx = headers.indexOf('Home Lat');
  const homeLngIdx = headers.indexOf('Home Lng');

  const drivers = [];
  for (let i = 1; i < data.length; i++) {
    const sit = data[i][situationIdx];
    const ok = sit === 'Active' || (includeVacation && isVacationSituation_(sit));
    if (ok && data[i][emailIdx]) {
      drivers.push({
        name: data[i][nameIdx],
        email: data[i][emailIdx],
        country: data[i][countryIdx],
        city: data[i][cityIdx] || '',
        situation: String(sit || '').trim(),   // v5.84: dashboard separa "de férias"
        zipCode: zipIdx >= 0 ? String(data[i][zipIdx] || '').trim() : '',
        fullAddress: addressIdx >= 0 ? (data[i][addressIdx] || '') : '',
        homeLat: homeLatIdx >= 0 ? (data[i][homeLatIdx] || null) : null,
        homeLng: homeLngIdx >= 0 ? (data[i][homeLngIdx] || null) : null,
        vid: vidIdx >= 0 ? portalVid_(data[i][vidIdx]) : '',   // v5.98: VID fixo (NA)
      });
    }
  }

  // v5.77: null-safe — uma linha da HR com e-mail mas sem Country/Name derrubava getDrivers inteiro (TypeError localeCompare)
  drivers.sort((a, b) => String(a.country || '').localeCompare(String(b.country || '')) || String(a.name || '').localeCompare(String(b.name || '')));
  return drivers;
}

function getDashboardData(days) {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const checkinSheet = ss.getSheetByName(CONFIG.checkinSheet);
  const baseSheet = ss.getSheetByName(CONFIG.baseSheet);

  const cutoff = new Date();
  cutoff.setDate(cutoff.getDate() - days);

  // v5.84: inclui quem está de férias (com situation) — o dashboard tira eles
  // das contagens e mostra à parte como "De férias".
  // v5.99: não-campo (isNonFieldEmail_) fora — só tem consumidor de operação (dashboard, ops-map,
  // country_scopes, check-in "já fez hoje?" e os relatórios); folha/timesheet não usam este endpoint.
  const drivers = getDriversWithAddress(true).filter(d => !isNonFieldEmail_(d.email));

  const bases = {};
  if (baseSheet && baseSheet.getLastRow() > 1) {
    const baseData = baseSheet.getDataRange().getValues();
    for (let i = 1; i < baseData.length; i++) {
      const email = baseData[i][1];
      const ts = baseData[i][0];
      if (!email) continue;
      if (!bases[email] || ts > bases[email].updatedAt) {
        bases[email] = {
          type: baseData[i][3],
          address: baseData[i][4],
          lat: baseData[i][5],
          lng: baseData[i][6],
          updatedAt: ts,
        };
      }
    }
  }

  const lastCheckins = {};
  if (checkinSheet && checkinSheet.getLastRow() > 1) {
    const ciData = checkinSheet.getDataRange().getValues();
    for (let i = 1; i < ciData.length; i++) {
      const email = ciData[i][3];
      const ts = ciData[i][0];
      if (!email || !(ts instanceof Date)) continue;
      if (isTestCheckinTs_(ts)) continue;   // v6.06: check-in de teste não conta
      if (!lastCheckins[email] || ts > lastCheckins[email].timestamp) {
        lastCheckins[email] = {
          timestamp: ts,
          hoursAgo: (Date.now() - ts.getTime()) / 3600000,
          originLat: ciData[i][5],
          originLng: ciData[i][6],
          originAddress: ciData[i][7],
          destLat: ciData[i][9],
          destLng: ciData[i][10],
          destAddress: ciData[i][11],
          destRadius: ciData[i][12],
          vehicleStatus: ciData[i][13],
          vehicleIssue: ciData[i][14],
          notes: ciData[i][15],
          // v5.30: DNM (Did Not Map) flags — pra country_scopes mostrar motivo
          didMap: ciData[i][32] || '',          // 'yes' | 'no'
          dnmReason: ciData[i][33] || '',       // 'weather' | 'mech' | 'tech' | 'disks' | ''
        };
      }
    }
  }

  return {
    drivers: drivers,
    bases: bases,
    lastCheckins: lastCheckins,
    generatedAt: new Date().toISOString(),
  };
}

function getDriverHistory(email, days) {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = ss.getSheetByName(CONFIG.checkinSheet);
  if (!sheet || sheet.getLastRow() <= 1) return [];

  const cutoff = new Date();
  cutoff.setDate(cutoff.getDate() - days);

  const data = sheet.getDataRange().getValues();
  const history = [];

  for (let i = 1; i < data.length; i++) {
    const ts = data[i][0];
    const rowEmail = data[i][3];
    if (rowEmail !== email || !(ts instanceof Date) || ts < cutoff) continue;
    if (isTestCheckinTs_(ts)) continue;   // v6.06: check-in de teste não conta

    // Checkout fields (cols U-AA = índices 20-26) — podem não existir em rows antigas
    const checkoutTs = data[i][20];
    const tkmMapped = data[i][23];
    const totalKmDriven = data[i][24];
    const checkoutNotes = data[i][25];
    const hasCheckin = data[i][26];

    history.push({
      timestamp: ts.toISOString(),
      date: data[i][1],
      originLat: data[i][5],
      originLng: data[i][6],
      destLat: data[i][9],
      destLng: data[i][10],
      destAddress: data[i][11],
      destRadius: data[i][12],
      vehicleStatus: data[i][13],
      vehicleIssue: data[i][14],
      notes: data[i][15],
      // v5: checkout data
      checkoutTimestamp: (checkoutTs instanceof Date) ? checkoutTs.toISOString() : null,
      tkmMapped: safeNumber(tkmMapped),
      totalKmDriven: safeNumber(totalKmDriven),
      checkoutNotes: checkoutNotes || '',
      hasCheckin: hasCheckin || 'Yes',
    });
  }

  history.sort((a, b) => new Date(b.timestamp) - new Date(a.timestamp));
  return history;
}


/**
 * Retorna todos os check-ins no range [startDate, endDate], 1 por (driver, dia).
 *
 * Pra cada driver, mantém só o ÚLTIMO check-in do dia (caso tenham feito
 * mais de um). Se driver fez check-in em múltiplos dias do range, ele
 * aparece em todas as linhas (cada uma representando um dia).
 *
 * Args:
 *   startDate: 'YYYY-MM-DD' (inclusivo)
 *   endDate:   'YYYY-MM-DD' (inclusivo)
 *
 * Retorna array de objetos com mesmo formato de lastCheckins do getDashboardData,
 * mas com 1 entrada por (email, date).
 */
function getCheckinsByPeriod(startDate, endDate) {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = ss.getSheetByName(CONFIG.checkinSheet);
  if (!sheet || sheet.getLastRow() <= 1) return [];

  const start = startDate ? new Date(startDate + 'T00:00:00-03:00') : new Date(0);
  const end = endDate ? new Date(endDate + 'T23:59:59-03:00') : new Date('9999-12-31');

  const data = sheet.getDataRange().getValues();
  // Map de "email|date" -> mais recente check-in desse par
  const latestPerDay = {};

  for (let i = 1; i < data.length; i++) {
    const ts = data[i][0];
    const email = data[i][3];
    if (!email || !(ts instanceof Date)) continue;
    if (ts < start || ts > end) continue;
    if (isTestCheckinTs_(ts)) continue;   // v6.06: check-in de teste não conta

    const dateStr = Utilities.formatDate(ts, 'America/Sao_Paulo', 'yyyy-MM-dd');
    const key = email + '|' + dateStr;

    // Mantém o mais recente do dia (último check-in)
    if (!latestPerDay[key] || ts > latestPerDay[key]._ts) {
      latestPerDay[key] = {
        _ts: ts,
        timestamp: ts.toISOString(),
        date: dateStr,
        driverEmail: email,
        driverName: data[i][2] || '',
        country: data[i][4] || '',
        originLat: data[i][5],
        originLng: data[i][6],
        originAddress: data[i][7],
        destLat: data[i][9],
        destLng: data[i][10],
        destAddress: data[i][11],
        destRadius: data[i][12],
        vehicleStatus: data[i][13],
        vehicleIssue: data[i][14],
        notes: data[i][15],
        // v5.38: DNM flags pro dashboard colorir marcador de vermelho em filtro de período
        didMap: data[i][32] || '',          // 'yes' | 'no'
        dnmReason: data[i][33] || '',       // 'weather' | 'mech' | 'tech' | 'disks' | ''
      };
    }
  }

  // Remove o _ts (campo interno) e retorna array
  return Object.values(latestPerDay).map(c => {
    delete c._ts;
    return c;
  });
}


/**
 * v5.39: cronograma compartilhado do lançamento na Argentina.
 * Doc único (locations + events) guardado como JSON no ScriptProperties —
 * sem aba na Mastersheet. Last-write-wins (uso interno, baixo volume).
 */
const AR_LAUNCH_KEY = 'AR_LAUNCH_SCHEDULE';

function getArLaunchSchedule_() {
  const raw = PropertiesService.getScriptProperties().getProperty(AR_LAUNCH_KEY);
  if (!raw) return null;
  try { return JSON.parse(raw); } catch (e) { return null; }
}

function saveArLaunchSchedule_(schedule) {
  if (!schedule || typeof schedule !== 'object') {
    return { success: false, error: 'schedule inválido' };
  }
  const json = JSON.stringify(schedule);
  // ScriptProperties tem limite de ~9KB por valor
  if (json.length > 9000) {
    return { success: false, error: 'schedule grande demais pro storage (>9KB)' };
  }
  PropertiesService.getScriptProperties().setProperty(AR_LAUNCH_KEY, json);
  return { success: true };
}


/**
 * Retorna transações Ramp do período (com match opcional pra coordenadas via check-ins).
 *
 * Args:
 *   startDate: 'YYYY-MM-DD' (inclusivo)
 *   endDate:   'YYYY-MM-DD' (inclusivo)
 *
 * Retorna:
 *   {
 *     transactions: [{date, user, country, category, merchant, amount,
 *                     lat, lng, locationMatchStatus}, ...],
 *     totalCount, totalAmount, locatedCount,
 *     periodStart, periodEnd
 *   }
 *
 * locationMatchStatus:
 *   'exact'    → check-in no MESMO dia da transação
 *   'nearby'   → check-in até ±2 dias antes/depois
 *   'no_match' → driver fez check-in mas em outra data
 *   'no_driver' → não conseguiu identificar driver pelo nome
 *   'no_checkin' → driver identificado mas sem check-in no período
 */
// v5.99: Ramp DATABASE mais robusta e mais rápida (out–nov/2026 voltavam 0 transações; ~40 s por chamada).
//   • colunas pelo NOME do cabeçalho; se o cabeçalho não bater, vale o layout de sempre
//     (A=Month, B=Card Last 4, C=Date, D=User, E=Merchant, F=Amount, G=Category, H=Department).
//     Colaram um export novo COM o cabeçalho dele no meio da aba → as linhas de baixo usam esse cabeçalho.
//   • data em TEXTO também vale (antes só Date era aceito e o resto sumia calado): yyyy-MM-dd (com ou
//     sem hora), MM/dd/yyyy (export da Ramp), dd/MM/yyyy quando não é ambíguo (ou quando a aba inteira é
//     dd/MM), "Sep 15, 2026" e número de série do Sheets. Valor em texto ("$1,234.56", "R$ 1.234,56") também.
//   • resposta ganha lastTxDate ('yyyy-MM-dd' da transação mais nova da aba inteira, ou null),
//     skippedRows (linhas com conteúdo mas sem data legível — não entram) e parseInfo (por aba: colunas
//     usadas, datas em texto, transações por mês 'yyyy-MM'; abas com "ramp" no nome quando falta dado).
//   • rapidez: lê primeiro só a coluna de data (+ valor); período sem transação nem lê check-ins/RH;
//     com transação, lê só o bloco de linhas do período. Resultado cacheado: período fechado 30 min,
//     período que inclui os 2 últimos dias 2 min. Colar linhas novas muda a assinatura da aba → recalcula.
//   • Script Property RAMP_EXTRA_SHEETS (opcional, nomes separados por vírgula): outras abas no mesmo
//     formato pra somar (linha idêntica nas duas abas conta 1 vez).
function getRampData(startDate, endDate) {
  let key = null;
  try { key = 'ramp|' + (startDate || '') + '|' + (endDate || '') + '|' + rampSignature_(); } catch (e) { key = null; }
  if (key) {
    const hit = portalCacheGet_(key);
    if (hit && Array.isArray(hit.transactions)) return hit;
  }
  const res = getRampDataLive_(startDate, endDate);
  if (key && rampCacheable_(res)) portalCachePut_(key, res, rampTtlFor_(endDate));
  return res;
}

function getRampDataLive_(startDate, endDate) {
  const ss = masterSs_();
  const sheets = rampSheetsToRead_(ss);

  const start = startDate ? new Date(startDate + 'T00:00:00-03:00') : new Date(0);
  const end = endDate ? new Date(endDate + 'T23:59:59-03:00') : new Date('9999-12-31');

  // 1) Linhas do período (todas as abas lidas) + diagnóstico da aba inteira
  const scan = rampScan_(ss, sheets, start, end);
  const out = {
    transactions: [],
    totalCount: 0,
    totalAmount: 0,
    locatedCount: 0,
    matchStats: { byCard: 0, byName: 0, none: 0 },
    periodStart: startDate,
    periodEnd: endDate,
    lastTxDate: scan.lastTxDate,     // v5.99: transação mais nova da aba inteira ('yyyy-MM-dd') ou null
    skippedRows: scan.skippedRows,   // v5.99: linhas com conteúdo mas data ilegível
    parseInfo: scan.info,            // v5.99: diagnóstico (colunas, datas em texto, transações por mês)
  };
  if (!scan.rows.length) return out;   // nada no período → nem lê check-ins nem RH

  // 2) Carrega check-ins do período expandido (±2 dias pra cobrir matches "nearby")
  const expandedStart = new Date(start);
  expandedStart.setDate(expandedStart.getDate() - 2);
  const expandedEnd = new Date(end);
  expandedEnd.setDate(expandedEnd.getDate() + 2);

  const checkinsByKey = buildCheckinIndex_(
    Utilities.formatDate(expandedStart, 'America/Sao_Paulo', 'yyyy-MM-dd'),
    Utilities.formatDate(expandedEnd, 'America/Sao_Paulo', 'yyyy-MM-dd')
  );

  // 3) Índice de drivers (TODOS da HR, ativos e inativos) com match por
  //    cartão (físico + virtual) e por nome normalizado.
  //    Cartão é match preferencial (94% das transações batem assim).
  //    Nome é fallback (cartão não cadastrado, virtual sem mapeamento).
  //    v5.99: cacheado 15 min (só texto; o RH muda pouco).
  const hrIndex = portalCached_('hrIdx', PORTAL_CACHE_.listTtl, buildHrIndex_, function (x) {
    return !!x && !!x.byName && Object.keys(x.byName).length > 0;
  });

  // 4) Loop nas transações do período (na ordem da aba)
  let totalAmount = 0;
  for (let i = 0; i < scan.rows.length; i++) {
    const r = scan.rows[i];
    const txDate = r.date;
    const cardLast4 = r.card;
    const userName = r.user || '';
    const merchant = r.merchant || '';
    const amount = r.amount;
    const category = r.category || 'Other';
    const department = r.department || '';

    // Extrai país do department: 'SVDO_Brazil_Ace' → 'Brazil'
    const country = parseCountryFromDept_(department);

    // Match em camadas: cartão → nome → nada
    let matchedDriver = null;
    let matchSource = 'none';  // 'card' | 'name' | 'none'

    // Camada 1: cartão
    if (cardLast4) {
      let cardKey = String(cardLast4).trim().replace(/^'/, '').replace(/\.0$/, '');
      // v5.99: export novo pode trazer "•••• 1234" / "Visa 1234" → tenta os 4 últimos dígitos
      if (!hrIndex.byCard[cardKey] && /\D/.test(cardKey)) {
        const last4 = cardKey.match(/(\d{4})\D*$/);
        if (last4) cardKey = last4[1];
      }
      if (hrIndex.byCard[cardKey]) {
        matchedDriver = hrIndex.byCard[cardKey];
        matchSource = 'card';
        out.matchStats.byCard++;
      }
    }

    // Camada 2: nome (só se cartão falhou)
    if (!matchedDriver && userName) {
      const nKey = nameKey_(userName);
      if (hrIndex.byName[nKey]) {
        matchedDriver = hrIndex.byName[nKey];
        matchSource = 'name';
        out.matchStats.byName++;
      }
    }

    if (!matchedDriver) out.matchStats.none++;

    // Tenta achar coordenadas do check-in: usa email do driver matched
    let matchResult = { lat: null, lng: null, status: 'no_driver', email: '', checkinDate: null };
    if (matchedDriver && matchedDriver.email) {
      matchResult = findCheckinByEmail_(matchedDriver.email, txDate, checkinsByKey);
      matchResult.email = matchedDriver.email;
    }

    out.transactions.push({
      date: spYmd_(txDate),
      user: userName,
      // Nome correto da HR (em vez do nome bruto da Ramp)
      driverName: matchedDriver ? matchedDriver.fullName : userName,
      driverEmail: matchedDriver ? matchedDriver.email : '',
      driverActive: matchedDriver ? matchedDriver.active : false,
      cardLast4: cardLast4 ? String(cardLast4).replace(/\.0$/, '') : '',
      country: country,
      department: department,
      category: category,
      merchant: merchant,
      amount: amount,
      lat: matchResult.lat,
      lng: matchResult.lng,
      locationMatchStatus: matchResult.status,
      locationDate: matchResult.checkinDate || null,
      // Origem do match: ajuda a debugar e permite UI mostrar confiança
      matchSource: matchSource,  // 'card' | 'name' | 'none'
    });

    totalAmount += amount;
    if (matchResult.lat && matchResult.lng) out.locatedCount++;
  }

  out.totalCount = out.transactions.length;
  out.totalAmount = Math.round(totalAmount * 100) / 100;
  return out;
}

// ---------- v5.99: leitura da Ramp DATABASE ----------

// Cabeçalho normalizado (minúsculas, "_" vira espaço) → campo. Âncoras ^$: "Card Holder" não vira cartão.
const RAMP_COLS_ = {
  month: /^(month|m[eê]s)$/,
  card: /^(card last ?4( digits)?|card last four|last ?4( digits)?|last four|card|card number|card #|cart[aã]o|final do cart[aã]o)$/,
  date: /^(date|data|fecha|transaction date|transaction time|user transaction time|txn date|clearing date|settlement date|settled date|posted date|post date|purchase date|data da transa[cç][aã]o)$/,
  user: /^(user|user name|cardholder|card holder|cardholder name|card holder name|employee|employee name|spent by|spender|usu[aá]rio|name|full name)$/,
  merchant: /^(merchant|merchant name|vendor|vendor name|merchant descriptor|estabelecimento|comerciante)$/,
  amount: /^(amount|amount usd|amount \(usd\)|usd amount|amount in usd|total|total amount|transaction amount|valor|valor usd|monto)$/,
  category: /^(category|ramp category|merchant category|sk category|sk category name|accounting category|expense category|categoria)$/,
  department: /^(department|department name|dept|departamento)$/,
};
const RAMP_POS_ = { month: 0, card: 1, date: 2, user: 3, merchant: 4, amount: 5, category: 6, department: 7 };
const RAMP_MONTHS_ = { jan: 1, ene: 1, feb: 2, fev: 2, mar: 3, apr: 4, abr: 4, may: 5, mai: 5, jun: 6, jul: 7,
  aug: 8, ago: 8, sep: 9, set: 9, oct: 10, out: 10, nov: 11, dec: 12, dez: 12, dic: 12 };

function rampHeaderKey_(h) {
  return String(h == null ? '' : h).toLowerCase().replace(/[_\s]+/g, ' ').trim();
}

/** { cols: {campo: índice 0-based | -1}, byHeader, found }. Sem data+valor+(usuário|cartão) no cabeçalho → layout fixo. */
function rampColumnMap_(headerRow) {
  const H = (headerRow || []).map(rampHeaderKey_);
  const cols = {};
  let found = 0;
  Object.keys(RAMP_COLS_).forEach(function (f) {
    cols[f] = -1;
    for (let i = 0; i < H.length; i++) {
      if (H[i] && RAMP_COLS_[f].test(H[i])) { cols[f] = i; found++; break; }
    }
  });
  if (cols.date >= 0 && cols.amount >= 0 && (cols.user >= 0 || cols.card >= 0)) return { cols: cols, byHeader: true, found: found };
  return { cols: Object.assign({}, RAMP_POS_), byHeader: false, found: found };
}

/** Linha que é um cabeçalho repetido (export colado com o cabeçalho dele)? Devolve o mapa ou null. */
function rampHeaderRowMap_(row) {
  const m = rampColumnMap_(row);
  return m.byHeader && m.found >= 3 ? m : null;
}

/** Texto de uma célula da coluna de data que parece nome de coluna ("Date", "User", "Amount"...). */
function rampLooksHeader_(v) {
  const k = rampHeaderKey_(v);
  if (!k || /\d/.test(k)) return false;
  return Object.keys(RAMP_COLS_).some(function (f) { return RAMP_COLS_[f].test(k); });
}

function rampColLetter_(i) {
  let n = i + 1, s = '';
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

/** Date às 12h de SP (o dia não escorrega com fuso nem no ±1 dia do match). null se inválida. */
function rampYmdNoon_(y, mo, d) {
  if (y < 100) y += 2000;
  if (!(y >= 2000 && y <= 2100 && mo >= 1 && mo <= 12 && d >= 1 && d <= 31)) return null;
  const dt = new Date(Date.UTC(y, mo - 1, d, 15));
  return dt.getUTCDate() === d ? dt : null;
}

/**
 * Data de uma célula da Ramp: Date (como sempre), número de série do Sheets ou texto.
 * dmy=true → "05/09/2026" ambíguo é dd/MM (decidido pela aba inteira em rampDmyVote_); senão MM/dd (export da Ramp).
 */
function rampDate_(v, dmy) {
  if (v instanceof Date) return isNaN(v.getTime()) ? null : v;
  if (typeof v === 'number') {
    if (!(v > 36526 && v < 73051)) return null;   // 2000–2100
    const x = new Date(Math.round((Math.floor(v) - 25569) * 86400000));
    return rampYmdNoon_(x.getUTCFullYear(), x.getUTCMonth() + 1, x.getUTCDate());
  }
  const s = String(v == null ? '' : v).trim();
  if (!s) return null;
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T ](\d{1,2}):(\d{2})(?::\d{2}(?:\.\d+)?)?\s*(Z|[+-]\d{2}:?\d{2})?)?/i);
  if (m) {
    if (m[6]) {   // hora com fuso explícito → o instante real (o dia sai em SP)
      const z = new Date(m[0].replace(' ', 'T').replace(/([+-]\d{2})(\d{2})$/, '$1:$2'));
      if (!isNaN(z.getTime())) return z;
    }
    return rampYmdNoon_(+m[1], +m[2], +m[3]);
  }
  m = s.match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{4}|\d{2})(?!\d)/);
  if (m) {
    const a = +m[1], b = +m[2], y = +m[3];
    if (a > 12) return rampYmdNoon_(y, b, a);
    if (b > 12) return rampYmdNoon_(y, a, b);
    return dmy ? rampYmdNoon_(y, b, a) : rampYmdNoon_(y, a, b);
  }
  m = s.match(/^([A-Za-zÀ-ÿ]{3,})\.?\s+(\d{1,2}),?\s+(\d{4})/);   // Sep 15, 2026
  if (m && RAMP_MONTHS_[m[1].slice(0, 3).toLowerCase()]) return rampYmdNoon_(+m[3], RAMP_MONTHS_[m[1].slice(0, 3).toLowerCase()], +m[2]);
  m = s.match(/^(\d{1,2})[\s\-\/]+(?:de\s+)?([A-Za-zÀ-ÿ]{3,})\.?[\s\-\/,]+(?:de\s+)?(\d{4})/i);   // 15-Sep-2026 · 15 de set. de 2026
  if (m && RAMP_MONTHS_[m[2].slice(0, 3).toLowerCase()]) return rampYmdNoon_(+m[3], RAMP_MONTHS_[m[2].slice(0, 3).toLowerCase()], +m[1]);
  return null;
}

/** A aba usa dd/MM? Vota nas datas em texto que não são ambíguas (dia > 12). Empate/sem voto → MM/dd. */
function rampDmyVote_(vals) {
  let dmy = 0, mdy = 0;
  for (let i = 0; i < vals.length; i++) {
    const v = vals[i];
    if (typeof v !== 'string') continue;
    const m = v.trim().match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-]\d{2,4}/);
    if (!m) continue;
    const a = +m[1], b = +m[2];
    if (a > 12 && b <= 12) dmy++;
    else if (b > 12 && a <= 12) mdy++;
  }
  return dmy > mdy;
}

/** Valor: número como sempre; texto com moeda/milhar ("$1,234.56", "(12.34)", "R$ 1.234,56") também. */
function rampAmount_(v) {
  if (typeof v === 'number') return v;
  const s = String(v == null ? '' : v).trim();
  if (!s) return 0;
  const plain = safeNumber(s);
  if (plain !== 0 || !/\d/.test(s)) return plain;
  const neg = /^\(.*\)$/.test(s) || /^[^\d]*-/.test(s);
  let t = s.replace(/[^\d.,]/g, '');
  if (/^\d{1,3}(,\d{3})+(\.\d+)?$/.test(t)) t = t.replace(/,/g, '');
  const n = safeNumber(t);
  return neg ? -n : n;
}

function rampRowObj_(row, c, date) {
  const at = function (i) { return i >= 0 && i < row.length ? row[i] : ''; };
  return {
    date: date, card: at(c.card), user: at(c.user), merchant: at(c.merchant),
    amount: rampAmount_(at(c.amount)), category: at(c.category), department: at(c.department),
  };
}

let _spYmdMemo = {};
/** 'yyyy-MM-dd' em SP, memoizado pelo instante (transações do mesmo dia repetem a mesma Date). */
function spYmd_(d) {
  const k = d.getTime();
  return _spYmdMemo[k] || (_spYmdMemo[k] = Utilities.formatDate(d, 'America/Sao_Paulo', 'yyyy-MM-dd'));
}

let _rampSheetsMemo = null;
/** Aba principal (CONFIG.rampSheet) + as da Script Property RAMP_EXTRA_SHEETS (opcional). */
function rampSheetsToRead_(ss) {
  if (_rampSheetsMemo) return _rampSheetsMemo;
  const list = [];
  const main = getSheetWithFallback_(ss, CONFIG.rampSheet, ['Ramp Database', 'Ramp DB']);
  if (main) list.push(main);
  let extra = '';
  try { extra = String(PropertiesService.getScriptProperties().getProperty('RAMP_EXTRA_SHEETS') || ''); } catch (e) { extra = ''; }
  extra.split(/[,;\n]+/).map(function (s) { return s.trim(); }).filter(Boolean).forEach(function (name) {
    const sh = ss.getSheetByName(name);
    if (sh && !list.some(function (x) { return x.getName() === sh.getName(); })) list.push(sh);
  });
  _rampSheetsMemo = list;
  return list;
}

/** Assinatura barata das abas lidas (linhas×colunas): colou linha nova → muda → o cache do período vence. */
function rampSignature_() {
  const sig = rampSheetsToRead_(masterSs_()).map(function (sh) { return sh.getLastRow() + 'x' + sh.getLastColumn(); }).join(',');
  return sig || 'none';
}

/** Só cacheia resultado bom que cabe: nenhuma aba com erro de layout e ≤ rampMaxTx transações. */
function rampCacheable_(res) {
  if (!res || !Array.isArray(res.transactions) || res.transactions.length > PORTAL_CACHE_.rampMaxTx) return false;
  const tabs = (res.parseInfo && res.parseInfo.tabs) || [];
  return !tabs.some(function (t) { return t && t.error; });
}

/** TTL do resultado: período que inclui os 2 últimos dias depende de check-in recente → 2 min; fechado → 30 min. */
function rampTtlFor_(endDate) {
  const lim = Utilities.formatDate(new Date(Date.now() - 2 * 86400000), 'America/Sao_Paulo', 'yyyy-MM-dd');
  return (!endDate || String(endDate) >= lim) ? PORTAL_CACHE_.checkinTtl : PORTAL_CACHE_.rampTtl;
}

/**
 * Varre as abas: { rows: [{date, card, user, merchant, amount, category, department}] do período (ordem
 * da aba), lastTxDate, skippedRows, info }. Linha idêntica em duas abas (RAMP_EXTRA_SHEETS) conta 1 vez.
 */
function rampScan_(ss, sheets, start, end) {
  const res = { rows: [], lastTxDate: null, skippedRows: 0, info: { tabs: [] } };
  let lastMs = 0;
  const seen = {};
  sheets.forEach(function (sheet, si) {
    const t = rampScanSheet_(sheet, start, end);
    const mc = t.info.monthCounts, sorted = {};
    Object.keys(mc).sort().forEach(function (k) { sorted[k] = mc[k]; });
    t.info.monthCounts = sorted;   // 'yyyy-MM' em ordem
    res.info.tabs.push(t.info);
    res.skippedRows += t.info.skippedRows;
    if (t.lastMs > lastMs) lastMs = t.lastMs;
    t.rows.forEach(function (r) {
      if (sheets.length > 1) {
        const k = r.date.getTime() + '|' + r.card + '|' + r.user + '|' + r.merchant + '|' + r.amount;
        if (si === 0) seen[k] = (seen[k] || 0) + 1;
        else if (seen[k]) { seen[k]--; return; }
      }
      res.rows.push(r);
    });
  });
  if (lastMs) res.lastTxDate = Utilities.formatDate(new Date(lastMs), 'America/Sao_Paulo', 'yyyy-MM-dd');
  // Base parada (> 20 dias) ou linha ilegível → lista as abas com "ramp" no nome (só nomes) pra achar o dado
  const stale = !res.lastTxDate || res.lastTxDate < Utilities.formatDate(new Date(Date.now() - 20 * 86400000), 'America/Sao_Paulo', 'yyyy-MM-dd');
  if (stale || res.skippedRows > 0) {
    try { res.info.rampTabs = ss.getSheets().map(function (s) { return s.getName(); }).filter(function (n) { return /ramp/i.test(n); }); } catch (e) { /* só diagnóstico */ }
  }
  return res;
}

function rampScanSheet_(sheet, start, end) {
  const lastRow = sheet.getLastRow(), lastCol = sheet.getLastColumn();
  const info = { sheet: sheet.getName(), rows: Math.max(0, lastRow - 1), byHeader: false, columns: {},
                 textDateRows: 0, skippedRows: 0, dateOrder: 'MM/dd', monthCounts: {} };
  const out = { rows: [], lastMs: 0, info: info };
  if (lastRow < 2 || lastCol < 1) return out;

  const map = rampColumnMap_(sheet.getRange(1, 1, 1, lastCol).getValues()[0]);
  info.byHeader = map.byHeader;
  Object.keys(map.cols).forEach(function (f) { if (map.cols[f] >= 0) info.columns[f] = rampColLetter_(map.cols[f]); });
  const n = lastRow - 1;
  const dCol = map.cols.date, aCol = map.cols.amount;
  if (dCol < 0 || dCol >= lastCol) { info.error = 'sem coluna de data'; return out; }

  // Passo 1 (barato): só a coluna de data + a de valor
  const dv = sheet.getRange(2, dCol + 1, n, 1).getValues();
  const av = (aCol >= 0 && aCol < lastCol) ? sheet.getRange(2, aCol + 1, n, 1).getValues() : null;
  for (let i = 0; i < n; i++) {
    const v = dv[i][0];
    if (typeof v === 'string' && rampLooksHeader_(v)) return rampScanSheetFull_(sheet, lastRow, lastCol, start, end, out);
  }

  const dmy = rampDmyVote_(dv.map(function (r) { return r[0]; }));
  info.dateOrder = dmy ? 'dd/MM' : 'MM/dd';
  const dates = {};
  const want = [];
  for (let i = 0; i < n; i++) {
    const raw = dv[i][0];
    const d = rampDate_(raw, dmy);
    if (!d) {
      if (rampHasContent_(raw) || (av && rampHasContent_(av[i][0]))) info.skippedRows++;
      continue;
    }
    if (!(raw instanceof Date)) info.textDateRows++;
    rampTally_(out, d);
    if (d < start || d > end) continue;
    dates[i] = d;
    want.push(i);
  }

  // Passo 2: só os blocos de linhas do período, com todas as colunas
  rampBlocks_(want, 300).forEach(function (b) {
    const vals = sheet.getRange(2 + b[0], 1, b[1] - b[0] + 1, lastCol).getValues();
    for (let k = b[0]; k <= b[1]; k++) {
      if (dates[k]) out.rows.push(rampRowObj_(vals[k - b[0]], map.cols, dates[k]));
    }
  });
  return out;
}

/** Caminho completo (aba com cabeçalho repetido no meio): lê tudo e troca o mapa a cada cabeçalho. */
function rampScanSheetFull_(sheet, lastRow, lastCol, start, end, out) {
  const info = out.info;
  const all = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  let map = rampColumnMap_(all[0]);
  const maps = new Array(all.length);
  const texts = [];
  info.headerRows = 0;
  for (let i = 1; i < all.length; i++) {
    const cur = map.cols.date >= 0 ? all[i][map.cols.date] : '';
    if (!(cur instanceof Date)) {
      const hm = rampHeaderRowMap_(all[i]);
      if (hm) { map = hm; info.headerRows++; continue; }
    }
    maps[i] = map;
    const v = map.cols.date >= 0 ? all[i][map.cols.date] : '';
    if (typeof v === 'string') texts.push(v);
  }
  const dmy = rampDmyVote_(texts);
  info.dateOrder = dmy ? 'dd/MM' : 'MM/dd';
  info.columnsLast = {};
  Object.keys(map.cols).forEach(function (f) { if (map.cols[f] >= 0) info.columnsLast[f] = rampColLetter_(map.cols[f]); });
  for (let i = 1; i < all.length; i++) {
    const m = maps[i];
    if (!m) continue;
    const row = all[i];
    const raw = m.cols.date >= 0 ? row[m.cols.date] : '';
    const d = rampDate_(raw, dmy);
    if (!d) {
      if (rampHasContent_(raw) || (m.cols.amount >= 0 && rampHasContent_(row[m.cols.amount]))) info.skippedRows++;
      continue;
    }
    if (!(raw instanceof Date)) info.textDateRows++;
    rampTally_(out, d);
    if (d < start || d > end) continue;
    out.rows.push(rampRowObj_(row, m.cols, d));
  }
  return out;
}

function rampHasContent_(v) { return v !== '' && v !== null && v !== undefined; }

/** Conta a transação no mês ('yyyy-MM' em SP, UTC-3 fixo desde 2019) e guarda a mais nova (futuro não conta). */
function rampTally_(out, d) {
  const ms = d.getTime();
  if (ms <= Date.now() + 2 * 86400000 && ms > out.lastMs) out.lastMs = ms;
  const mk = new Date(ms - 3 * 3600000).toISOString().slice(0, 7);
  out.info.monthCounts[mk] = (out.info.monthCounts[mk] || 0) + 1;
}

/** Índices ordenados → blocos contíguos [de, até], juntando buracos de até `gap` linhas. */
function rampBlocks_(idx, gap) {
  const blocks = [];
  for (let i = 0; i < idx.length; i++) {
    const last = blocks[blocks.length - 1];
    if (last && idx[i] - last[1] <= gap) last[1] = idx[i];
    else blocks.push([idx[i], idx[i]]);
  }
  return blocks;
}

// =====================================================================
// DRIVER PROFILE (v5.7) — usando RAW CTS DATA pra cálculos precisos
// =====================================================================
//
// Fonte de verdade: aba RAW CTS DATA (~6000 linhas — 1 linha por dia/driver).
// Tem TKM real, KM dirigido, Status (Mapping/Mech/Tech/Personal/Weather/etc),
// e Billable Hours. Permite calcular eficiência, idle days e histórico
// completo de forma precisa, em vez de depender da VID CALENDAR.

/**
 * Mês atual no formato 'M.YYYY' usado pela aba RAW CTS DATA (ex: '5.2026').
 */
function getCurrentMonthKey_() {
  const now = new Date();
  return (now.getMonth() + 1) + '.' + now.getFullYear();
}

/**
 * v5.74: o export novo da RAW CTS marca o status com seta e às vezes
 * asterisco/minúsculas ('⬆Mapping', '⬆*mech.', '⬇Tech.'). Se o dia mapeou,
 * quem decide é isCtsMappingDay_ (a seta manda). Este helper só normaliza o
 * texto pro bucket canônico de idle ('Mech.', 'Tech.', ...) das contagens.
 */
function normalizeRawCtsStatus_(raw) {
  const s = String(raw || '').replace(/^[^A-Za-z]+/, '').replace(/[.\s]+$/, '').toLowerCase();
  const MAP = {
    mapping: 'Mapping', personal: 'Personal', mech: 'Mech.', tech: 'Tech.',
    weather: 'Weather', disks: 'Disks', disk: 'Disks',
    travelling: 'Travelling', traveling: 'Travelling', holiday: 'Holiday',
  };
  return MAP[s] || 'Other';
}

/**
 * Lê toda a aba RAW CTS DATA e retorna um índice agregado.
 *
 * Estrutura retornada:
 *   {
 *     'email@x.com': {
 *       'M.YYYY': {                          // por mês
 *         tkm, km, mappingDays,
 *         idleDays: { Personal, Mech, Tech, Weather, Disks, Travelling, Holiday, total },
 *         billableHours,
 *         days: [{ date, tkm, km, status, billableHours }, ...],  // raw
 *       }
 *     }
 *   }
 *
 * Note: cache em memória do request — chamadas múltiplas no mesmo request
 * reutilizam. (Apps Script não persiste entre requests, mas dentro de um
 * mesmo doGet() não relê 6k linhas várias vezes.)
 */
/** Data da RAW CTS: aceita Date ou texto ISO 'yyyy-MM-dd' (export novo manda string). */
function parseRawCtsDate_(v) {
  if (v instanceof Date) return v;
  if (!v) return null;
  const m = String(v).trim().match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (!m) return null;
  return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
}

// =====================================================================
// v5.81: CTS MIRROR — fonte preferida de tudo que vem da CTS
// =====================================================================
//
// O "CTS Mirror" é a cópia de hora em hora da planilha da CTS (abas KMS,
// Targets, QC...). A aba KMS é o mesmo dado da RAW CTS DATA da Mastersheet
// (1 linha por VID-dia), só que direto da fonte. Diferenças que o adaptador
// abaixo resolve, pra todo leitor da RAW CTS continuar funcionando igual:
//   • país vem como código (MX/BR) → vira nome (Mexico/Brazil)
//   • não tem 'Month' ('M.YYYY') nem 'Billable CTS Hours' → calculados
//   • data é lida pelo TEXTO exibido (yyyy-mm-dd): o Date cru do espelho
//     já voltou com o dia anterior (fuso da planilha da CTS)
// Regra do Lucas: na dúvida, vale o número da CTS.

let _rawCtsValues = null;
let _rawCtsSourceUsed = null;   // 'mirror' | 'mastersheet' (aparece no ping)

/**
 * Valores no formato da RAW CTS DATA ([cabeçalho, ...linhas]). Lê o KMS do
 * CTS Mirror; se falhar, a aba RAW CTS DATA da Mastersheet. Memoizado por
 * requisição. [] se nada der.
 */
function getRawCtsValues_() {
  if (_rawCtsValues) return _rawCtsValues;
  try {
    _rawCtsValues = readMirrorKmsAsRawCts_();
    _rawCtsSourceUsed = 'mirror';
  } catch (e) {
    Logger.log('[CTS Mirror] KMS falhou, usando RAW CTS DATA da Mastersheet: ' + e);
    const sheet = SpreadsheetApp.openById(CONFIG.spreadsheetId).getSheetByName(CONFIG.rawCtsSheet);
    _rawCtsValues = (sheet && sheet.getLastRow() >= 2) ? sheet.getDataRange().getValues() : [];
    _rawCtsSourceUsed = 'mastersheet';
  }
  return _rawCtsValues;
}

/** Texto de data do espelho → 'yyyy-MM-dd' (aceita M/D/YYYY também). '' se não for data. */
function mirrorYmd_(s) {
  s = String(s == null ? '' : s).trim();
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return m[3] + '-' + ('0' + m[1]).slice(-2) + '-' + ('0' + m[2]).slice(-2);
  return '';
}

/** Coluna como texto exibido (1 chamada). idx 0-based. */
function mirrorDisplayCol_(sheet, idx, n) {
  return sheet.getRange(1, idx + 1, n, 1).getDisplayValues().map(function (r) { return r[0]; });
}

function readMirrorKmsAsRawCts_() {
  const ss = SpreadsheetApp.openById(CONFIG.ctsMirrorId);
  const sheet = ss.getSheetByName(CONFIG.ctsMirrorKmsSheet);
  if (!sheet || sheet.getLastRow() < 2) throw new Error('aba KMS do espelho vazia');
  const data = sheet.getDataRange().getValues();
  const n = data.length;
  const headers = data[0].map(function (h) { return String(h || '').trim(); });
  const ix = {
    country: findHeader_(headers, ['country_code', 'country']),
    date: findHeader_(headers, ['drive_date']),
    email: findHeader_(headers, ['email']),
    status: findHeader_(headers, ['status']),
    tkm: findHeader_(headers, ['TKM']),
  };
  if (ix.date < 0 || ix.email < 0 || ix.tkm < 0) throw new Error('KMS do espelho sem drive_date/email/TKM — schema mudou?');

  // Todas as colunas de data (drive_date, drive_week, drive_month) pelo texto exibido
  const dateCols = {};
  headers.forEach(function (h, i) {
    if (/^drive_(date|week|month)$/i.test(h)) dateCols[i] = mirrorDisplayCol_(sheet, i, n);
  });

  const out = [headers.concat(['Month', 'Billable CTS Hours'])];
  for (let i = 1; i < n; i++) {
    const row = data[i].slice();
    for (const c in dateCols) row[c] = mirrorYmd_(dateCols[c][i]);
    const ymd = row[ix.date];
    if (!ymd || ymd < '2020-01-01') continue;   // linha-lixo do export (data 1900)
    if (ix.country >= 0) row[ix.country] = clientCountryName_(row[ix.country]);
    const monthKey = parseInt(ymd.slice(5, 7), 10) + '.' + ymd.slice(0, 4);
    // Mesma regra da coluna da Mastersheet: 8h só em dia parado cobrável (⬇Mech./⬇Tech.)
    const st = ix.status >= 0 ? String(row[ix.status] || '') : '';
    const billable = /^⬇\s*(mech|tech)/i.test(st) ? 8 : 0;
    out.push(row.concat([monthKey, billable]));
  }
  return out;
}

let _mirrorTargets = null;
/**
 * Metas mensais da aba Targets do espelho:
 * { 'M.YYYY|normCountry': { overall, swarm, churn } }.
 * Meses com detalhe diário têm 1 linha por dia; antigos, 1 linha com o total —
 * somar dá certo nos dois. {} se não ler.
 */
function getMirrorCtsTargets_() {
  if (_mirrorTargets) return _mirrorTargets;
  const out = {};
  try {
    const sheet = SpreadsheetApp.openById(CONFIG.ctsMirrorId).getSheetByName(CONFIG.ctsMirrorTargetsSheet);
    if (sheet && sheet.getLastRow() > 1) {
      const rng = sheet.getRange(1, 1, sheet.getLastRow(), 9);
      const v = rng.getValues(), vd = rng.getDisplayValues();
      // Só as colunas A–I (a tabela à direita é um resumo que repete os nomes)
      const ix = {
        country: findHeader_(v[0], ['Country']),
        month: findHeader_(v[0], ['Month']),
        date: findHeader_(v[0], ['Date']),
        overall: findHeader_(v[0], ['Overall']),
        swarm: findHeader_(v[0], ['Swarm']),
        churn: findHeader_(v[0], ['Churn']),
      };
      if (ix.country >= 0 && ix.month >= 0 && ix.overall >= 0) {
        for (let i = 1; i < v.length; i++) {
          const ymd = mirrorYmd_(vd[i][ix.month]);
          const cname = clientCountryName_(v[i][ix.country]);
          if (!ymd || !cname) continue;
          const k = parseInt(ymd.slice(5, 7), 10) + '.' + ymd.slice(0, 4) + '|' + normCountry_(cname);
          const t = out[k] || (out[k] = { overall: 0, swarm: 0, churn: 0, workdays: [] });
          const ov = safeNumber(v[i][ix.overall]);
          t.overall += ov;
          // v5.82: dia com meta = dia útil (mesma regra do /cts-data pros dias restantes)
          const day = ix.date >= 0 ? mirrorYmd_(vd[i][ix.date]) : '';
          if (day && ov > 0) t.workdays.push(day);
          if (ix.swarm >= 0) t.swarm += safeNumber(v[i][ix.swarm]);
          if (ix.churn >= 0) t.churn += safeNumber(v[i][ix.churn]);
        }
      }
    }
  } catch (e) { Logger.log('[CTS Mirror] Targets falhou: ' + e); }
  _mirrorTargets = out;
  return out;
}

let _mirrorQc = null;
/**
 * QC da CTS por motorista e mês: { 'M.YYYY|email': { acc, rej } }. {} se não ler.
 */
function getMirrorQc_() {
  if (_mirrorQc) return _mirrorQc;
  const out = {};
  try {
    const sheet = SpreadsheetApp.openById(CONFIG.ctsMirrorId).getSheetByName(CONFIG.ctsMirrorQcSheet);
    if (sheet && sheet.getLastRow() > 1) {
      const v = sheet.getDataRange().getValues();
      const h = v[0];
      const ix = {
        date: findHeader_(h, ['date']), email: findHeader_(h, ['user_email']),
        acc: findHeader_(h, ['Accepted_Count']), rej: findHeader_(h, ['Rejected_Count']),
      };
      if (ix.date >= 0 && ix.email >= 0 && ix.acc >= 0 && ix.rej >= 0) {
        const dates = mirrorDisplayCol_(sheet, ix.date, v.length);
        for (let i = 1; i < v.length; i++) {
          const ymd = mirrorYmd_(dates[i]);
          const em = String(v[i][ix.email] || '').trim().toLowerCase();
          if (!ymd || !em) continue;
          const k = parseInt(ymd.slice(5, 7), 10) + '.' + ymd.slice(0, 4) + '|' + em;
          const q = out[k] || (out[k] = { acc: 0, rej: 0 });
          q.acc += safeNumber(v[i][ix.acc]);
          q.rej += safeNumber(v[i][ix.rej]);
        }
      }
    }
  } catch (e) { Logger.log('[CTS Mirror] QC falhou: ' + e); }
  _mirrorQc = out;
  return out;
}

/** QC score (0–1) do motorista no mês, da CTS. null se não houver fotos avaliadas. */
function getMirrorQcScore_(email, monthKey) {
  const q = getMirrorQc_()[monthKey + '|' + String(email || '').trim().toLowerCase()];
  return q && (q.acc + q.rej) > 0 ? q.acc / (q.acc + q.rej) : null;
}

let _rawCtsCache = null;
function buildRawCtsIndex_() {
  if (_rawCtsCache) return _rawCtsCache;

  // v5.81: CTS Mirror (KMS) primeiro, RAW CTS DATA da Mastersheet de fallback
  const data = getRawCtsValues_();
  if (data.length < 2) {
    _rawCtsCache = {};
    return _rawCtsCache;
  }

  // v5.47: o export trocou o schema (VID→vehicle_id, country→country_code,
  // total_km→total_kms, Status→status, Billable Hours→Billable CTS Hours).
  // findHeader_ aceita nome antigo E novo, case-insensitive.
  const headers = data[0];
  const monthIdx = findHeader_(headers, ['Month']);
  const countryIdx = findHeader_(headers, ['country', 'country_code']);
  const vidIdx = findHeader_(headers, ['VID', 'vehicle_id']);
  const dateIdx = findHeader_(headers, ['drive_date']);
  const emailIdx = findHeader_(headers, ['email']);
  const tkmIdx = findHeader_(headers, ['TKM']);
  const kmIdx = findHeader_(headers, ['total_km', 'total_kms']);
  const statusIdx = findHeader_(headers, ['Status']);
  const hoursIdx = findHeader_(headers, ['Billable Hours', 'Billable CTS Hours']);
  const seasonIdx = findHeader_(headers, ['season_name']);   // v5.81: '2026 Swarm' / '2026 Churn'

  const index = {};

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const email = row[emailIdx];
    if (!email || typeof email !== 'string') continue;
    const emailKey = email.toLowerCase();
    const month = String(row[monthIdx] || '');
    if (!month) continue;

    if (!index[emailKey]) index[emailKey] = {};
    if (!index[emailKey][month]) {
      index[emailKey][month] = {
        country: row[countryIdx] || '',
        vid: row[vidIdx] || null,
        vids: [],                 // v5.52: todos os VIDs distintos rodados no mês
        tkm: 0, km: 0,
        mappingDays: 0,
        idleDays: { Personal: 0, 'Mech.': 0, 'Tech.': 0, Weather: 0, Disks: 0, Travelling: 0, Holiday: 0, Other: 0, total: 0 },
        billableHours: 0,
        // v5.81: swarm e churn (tipos de mapa com meta própria) pelo season_name
        tkmSwarm: 0, kmSwarm: 0, swarmDays: 0,
        tkmChurn: 0, kmChurn: 0, churnDays: 0,
        days: [],
        _dayAgg: {},   // v5.74: agregação por dia (fechada no fim do build)
      };
    }

    const tkm = safeNumber(row[tkmIdx]);
    const km = safeNumber(row[kmIdx]);
    const status = row[statusIdx] || 'Other';
    const hours = safeNumber(row[hoursIdx]);
    const dateObj = parseRawCtsDate_(row[dateIdx]);
    const date = dateObj
      ? Utilities.formatDate(dateObj, 'America/Sao_Paulo', 'yyyy-MM-dd')
      : null;

    const monthData = index[emailKey][month];
    monthData.tkm += tkm;
    monthData.km += km;
    monthData.billableHours += hours;

    // v5.52: acumula VIDs distintos (pro relatório TKM mostrar os números de quem usou >1)
    const vidVal = row[vidIdx];
    if (vidVal != null && vidVal !== '') {
      const vidStr = String(vidVal).trim();
      if (vidStr && monthData.vids.indexOf(vidStr) < 0) monthData.vids.push(vidStr);
    }

    // v5.74: o export novo tem mais de uma linha por dia (swarm e churn
    // separados) e o status vem com seta — contar LINHA inflava mappingDays
    // (Jailson: 22 "dias" no dia 19 do mês). Agrega por DIA e fecha no fim.
    const dayKey = date || ('row-' + i);
    if (!monthData._dayAgg[dayKey]) monthData._dayAgg[dayKey] = { mapped: false, idleBucket: null, swarm: false, churn: false };
    const dayAgg = monthData._dayAgg[dayKey];
    const isMapped = isCtsMappingDay_(status, hours, tkm);
    if (isMapped) dayAgg.mapped = true;
    const season = seasonIdx >= 0 ? String(row[seasonIdx] || '') : '';
    const mapType = /churns*$/i.test(season) ? 'churn' : (/swarms*$/i.test(season) ? 'swarm' : '');
    if (mapType === 'swarm') { monthData.tkmSwarm += tkm; monthData.kmSwarm += km; if (isMapped) dayAgg.swarm = true; }
    if (mapType === 'churn') { monthData.tkmChurn += tkm; monthData.kmChurn += km; if (isMapped) dayAgg.churn = true; }
    if (!dayAgg.idleBucket) {
      const bucket = normalizeRawCtsStatus_(status);
      if (bucket !== 'Mapping' && bucket !== 'Other') dayAgg.idleBucket = bucket;
    }

    monthData.days.push({ date, tkm, km, status, billableHours: hours });
  }

  // v5.74: fecha a contagem por dia — mappingDays = dias distintos em que
  // alguma linha contou como mapeada (isCtsMappingDay_); dia sem nada vira
  // idle no bucket do status normalizado.
  for (const em in index) {
    for (const mo in index[em]) {
      const md = index[em][mo];
      for (const dk in md._dayAgg) {
        const day = md._dayAgg[dk];
        if (day.swarm) md.swarmDays++;
        if (day.churn) md.churnDays++;
        if (day.mapped) {
          md.mappingDays++;
        } else {
          md.idleDays[day.idleBucket || 'Other']++;
          md.idleDays.total++;
        }
      }
      delete md._dayAgg;
    }
  }

  _rawCtsCache = index;
  return index;
}

// =====================================================================
// v5.99: CACHE DO PORTAL — velocidade (perfil ~45 s, lista ~22 s, Ramp ~40 s)
// =====================================================================
//
// Onde ia o tempo: todo request relia do zero a aba KMS inteira do CTS Mirror (dezenas de
// milhares de linhas + 3 colunas de data como texto exibido), a aba QC do espelho e a
// VID CALENDAR — e o driver-profile ainda chama o ping (que monta a lista de motoristas
// inteira) antes da lista e do perfil. Agora:
//   • resumo da CTS por motorista/mês (o índice SEM os dias): CacheService, 30 min;
//   • dias do mês corrente e do anterior (gráfico do perfil): 30 min — mês mais antigo, ao vivo;
//   • índice da VID CALENDAR (+ QC): 30 min · lista de motoristas (getDriversList e o ping): 15 min;
//   • último check-in de cada motorista: só 2 min (check-in feito agora aparece logo);
//   • warmPortalCaches() (gatilho de 10 min, 06h–22h SP) recalcula antes de expirar — ninguém
//     paga a leitura pesada no clique.
// CacheService guarda no máx. 100 KB por chave: valor grande vai em pedaços de ≤ 90 KB (JSON
// escapado pra ASCII → 1 caractere = 1 byte). Cache falhou/expirou/pedaço sumiu → lê ao vivo,
// igual antes. Resultado vazio ou com erro NUNCA é cacheado.
// ▶ Mudou o FORMATO de algo cacheado? Troque PORTAL_CACHE_.ver (ninguém lê o cache velho).
// ▶ clearPortalCaches() no editor apaga tudo na hora (ex.: corrigiu a planilha e quer ver já).
const PORTAL_CACHE_ = {
  ver: 'pc599a',
  chunk: 90 * 1024,       // caracteres por pedaço (≤ 90 KB)
  maxChunks: 40,          // > ~3,6 MB nem tenta (o CacheService guarda no máx. ~1000 chaves no total)
  ctsTtl: 1800,           // resumo + dias da CTS (o espelho atualiza de hora em hora)
  vidTtl: 1800,           // VID CALENDAR + QC
  listTtl: 900,           // lista de motoristas / índice do RH da Ramp
  checkinTtl: 120,        // o que depende de check-in recente
  rampTtl: 1800,          // Ramp de período fechado
  rampMaxTx: 6000,        // acima disso (~2,5 MB) nem serializa pro cache (período longo / histórico inteiro)
  warmEveryMin: 10,
  warmFromHour: 6, warmToHour: 22,   // America/Sao_Paulo
  warmRebuildMin: 17,     // no gatilho, CTS/VID/Ramp só são remontados se o cache tiver mais que isso
};
let _portalCacheMemo = {};

function portalCacheKey_(key) { return PORTAL_CACHE_.ver + '|' + key; }

/** JSON só com ASCII (acento, seta ⬆ etc. viram \uXXXX): tamanho em caracteres = bytes. */
function portalCacheJson_(value) {
  return JSON.stringify(value).replace(/[\u007f-\uffff]/g, function (c) {
    return '\\u' + ('0000' + c.charCodeAt(0).toString(16)).slice(-4);
  });
}

/** Valor do cache (memo da execução primeiro) ou null se não tem / falhou. */
function portalCacheGet_(key) {
  if (Object.prototype.hasOwnProperty.call(_portalCacheMemo, key)) return _portalCacheMemo[key];
  try {
    const cache = CacheService.getScriptCache();
    const k = portalCacheKey_(key);
    const headStr = cache.get(k);
    if (!headStr) return null;
    const head = JSON.parse(headStr);
    const n = Number(head.n) || 0;
    if (n < 1 || n > PORTAL_CACHE_.maxChunks || !head.t) return null;
    const keys = [];
    for (let i = 0; i < n; i++) keys.push(k + '|' + head.t + '|' + i);
    const got = cache.getAll(keys) || {};
    let s = '';
    for (let i = 0; i < n; i++) {
      const part = got[keys[i]];
      if (part === null || part === undefined) return null;   // pedaço expirou/foi despejado → "não tem"
      s += part;
    }
    const value = JSON.parse(s);
    _portalCacheMemo[key] = value;
    return value;
  } catch (e) {
    Logger.log('[Portal Cache] leitura de "' + key + '" falhou — lendo ao vivo: ' + e);
    return null;
  }
}

/** Guarda em pedaços (os pedaços primeiro, o cabeçalho por último). true se guardou. */
function portalCachePut_(key, value, ttlSec) {
  if (value === null || value === undefined) return false;
  _portalCacheMemo[key] = value;
  try {
    const s = portalCacheJson_(value);
    const size = PORTAL_CACHE_.chunk;
    const n = Math.max(1, Math.ceil(s.length / size));
    if (n > PORTAL_CACHE_.maxChunks) {
      Logger.log('[Portal Cache] "' + key + '" tem ' + s.length + ' caracteres — grande demais, não cacheado');
      return false;
    }
    const k = portalCacheKey_(key);
    const t = Date.now().toString(36) + Math.floor(Math.random() * 46656).toString(36);
    const parts = {};
    for (let i = 0; i < n; i++) parts[k + '|' + t + '|' + i] = s.substr(i * size, size);
    const ttl = Math.max(1, Math.min(21600, Math.round(Number(ttlSec)) || 600));
    const cache = CacheService.getScriptCache();
    cache.putAll(parts, ttl);
    cache.put(k, JSON.stringify({ n: n, t: t, at: Date.now(), len: s.length }), ttl);
    return true;
  } catch (e) {
    Logger.log('[Portal Cache] gravar "' + key + '" falhou (segue sem cache): ' + e);
    return false;
  }
}

/** Idade (ms) do que está no cache pra essa chave; Infinity se não tem. */
function portalCacheAge_(key) {
  try {
    const h = CacheService.getScriptCache().get(portalCacheKey_(key));
    const at = h ? Number(JSON.parse(h).at) || 0 : 0;
    return at ? Date.now() - at : Infinity;
  } catch (e) { return Infinity; }
}

function portalCacheRemove_(key) {
  delete _portalCacheMemo[key];
  try { CacheService.getScriptCache().remove(portalCacheKey_(key)); } catch (e) { /* expira sozinho */ }
}

/** Valor do cache ou monta ao vivo com build() e guarda se ok(valor). Erro do build propaga (não cacheia). */
function portalCached_(key, ttlSec, build, ok) {
  const hit = portalCacheGet_(key);
  if (hit !== null) return hit;
  const value = build();
  if (value !== null && value !== undefined && (!ok || ok(value))) portalCachePut_(key, value, ttlSec);
  return value;
}

let _masterSsMemo = null;
/** Mastersheet aberta 1× por execução (cada openById é uma ida ao Sheets). */
function masterSs_() {
  if (!_masterSsMemo) _masterSsMemo = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  return _masterSsMemo;
}

// ---------- CTS: resumo por motorista/mês (sem os dias) + dias por mês ----------
const CTS_IDLE_KEYS_ = ['Personal', 'Mech.', 'Tech.', 'Weather', 'Disks', 'Travelling', 'Holiday', 'Other', 'total'];

/** Índice completo → resumo compacto { n, at, src, e: { email: { 'M.YYYY': [..] } } }. */
function packCtsSummary_(index) {
  const e = {};
  let n = 0;
  for (const em in index) {
    const months = index[em], pm = {};
    for (const mo in months) {
      const m = months[mo];
      pm[mo] = [m.country, m.vid, m.vids, m.tkm, m.km, m.mappingDays,
        CTS_IDLE_KEYS_.map(function (k) { return m.idleDays[k] || 0; }),
        m.billableHours, m.tkmSwarm, m.kmSwarm, m.swarmDays, m.tkmChurn, m.kmChurn, m.churnDays];
    }
    e[em] = pm;
    n++;
  }
  return { n: n, at: Date.now(), src: _rawCtsSourceUsed, e: e };
}

/** Resumo compacto → mesmo formato do buildRawCtsIndex_ (todos os campos, menos `days`). */
function unpackCtsSummary_(p) {
  const out = {};
  for (const em in p.e) {
    const months = p.e[em], o = {};
    for (const mo in months) {
      const a = months[mo], idle = {};
      CTS_IDLE_KEYS_.forEach(function (k, i) { idle[k] = a[6][i]; });
      o[mo] = {
        country: a[0], vid: a[1], vids: a[2], tkm: a[3], km: a[4], mappingDays: a[5], idleDays: idle,
        billableHours: a[7], tkmSwarm: a[8], kmSwarm: a[9], swarmDays: a[10], tkmChurn: a[11], kmChurn: a[12], churnDays: a[13],
      };
    }
    out[em] = o;
  }
  return out;
}

function packCtsDays_(index, month) {
  const e = {};
  for (const em in index) {
    const m = index[em][month];
    if (m) e[em] = m.days.map(function (d) { return [d.date, d.tkm, d.km, d.status, d.billableHours]; });
  }
  return { month: month, e: e };
}

/** Mês corrente e o anterior ('M.YYYY', mesmo formato do getCurrentMonthKey_). */
function ctsRecentMonths_() {
  const now = new Date();
  const prev = new Date(now.getFullYear(), now.getMonth() - 1, 1);
  return [getCurrentMonthKey_(), (prev.getMonth() + 1) + '.' + prev.getFullYear()];
}

/** Guarda resumo + dias dos 2 meses recentes. Índice vazio (leitura falhou) não é guardado. */
function storeCtsCaches_(index) {
  if (!index || !Object.keys(index).length) return false;
  // espelho falhou e veio da aba da Mastersheet → guarda pouco (5 min), pra voltar pro espelho logo
  const ttl = _rawCtsSourceUsed === 'mastersheet' ? 300 : PORTAL_CACHE_.ctsTtl;
  // dias ANTES do resumo: quem acha o resumo novo acha os dias também
  ctsRecentMonths_().forEach(function (mo) { portalCachePut_('ctsDays|' + mo, packCtsDays_(index, mo), ttl); });
  portalCachePut_('ctsSum', packCtsSummary_(index), ttl);
  return true;
}

let _ctsSummaryMemo = null;
/**
 * Índice da CTS por e-mail/mês SEM os dias (getDriversList_ e perfil). Se o completo já foi montado
 * nesta execução, usa ele (é um superconjunto). Senão, cache; senão monta ao vivo e guarda.
 */
function getCtsSummaryIndex_() {
  if (_rawCtsCache) return _rawCtsCache;
  if (_ctsSummaryMemo) return _ctsSummaryMemo;
  const p = portalCacheGet_('ctsSum');
  if (p && p.e && p.n > 0) {
    if (!_rawCtsSourceUsed && p.src) _rawCtsSourceUsed = p.src;
    _ctsSummaryMemo = unpackCtsSummary_(p);
    return _ctsSummaryMemo;
  }
  const full = buildRawCtsIndex_();
  storeCtsCaches_(full);
  return full;
}

/** Dias (raw) do motorista no mês — cache dos 2 meses recentes; mês antigo ou faltando → índice ao vivo. */
function getCtsDaysFor_(emailKey, month) {
  if (!_rawCtsCache) {
    const p = portalCacheGet_('ctsDays|' + month);
    if (p && p.e && p.e[emailKey]) {
      return p.e[emailKey].map(function (r) { return { date: r[0], tkm: r[1], km: r[2], status: r[3], billableHours: r[4] }; });
    }
    storeCtsCaches_(buildRawCtsIndex_());
  }
  const m = _rawCtsCache && _rawCtsCache[emailKey] && _rawCtsCache[emailKey][month];
  return m ? m.days : [];
}

/**
 * v5.99: lista de motoristas com eficiência (getDriversList e o ping) — cacheada 15 min.
 * A montagem de verdade é getDriversListLive_ (abaixo).
 */
function getDriversList_() {
  const hit = portalCacheGet_('drvList');
  if (hit && Array.isArray(hit.d) && hit.d.length) {
    if (!_rawCtsSourceUsed && hit.src) _rawCtsSourceUsed = hit.src;
    return hit.d;
  }
  const list = getDriversListLive_();
  const ttl = drvListTtl_();
  if (ttl && Array.isArray(list) && list.length) portalCachePut_('drvList', { d: list, src: _rawCtsSourceUsed }, ttl);
  return list;
}

/** TTL da lista recém-montada: 0 (não cacheia) se o índice da CTS veio vazio; 5 min se veio do fallback da Mastersheet. */
function drvListTtl_() {
  const idx = _rawCtsCache || _ctsSummaryMemo;
  if (!idx || !Object.keys(idx).length) return 0;
  return _rawCtsSourceUsed === 'mastersheet' ? 300 : PORTAL_CACHE_.listTtl;
}

/**
 * v5.99: último check-in de cada motorista { email: [ts(ms), vehicleStatus, notes] } — cache de 2 min.
 * Lê só A–P da aba de check-in (não as ~35 colunas). Mesma regra do perfil: maior timestamp por e-mail.
 */
function getLastCheckinIndex_() {
  return portalCached_('lastCk', PORTAL_CACHE_.checkinTtl, function () {
    const out = {};
    const sheet = masterSs_().getSheetByName(CONFIG.checkinSheet);
    if (!sheet || sheet.getLastRow() < 2) return out;
    const v = sheet.getRange(2, 1, sheet.getLastRow() - 1, Math.min(16, sheet.getLastColumn())).getValues();
    for (let i = 0; i < v.length; i++) {
      const ts = v[i][0], em = v[i][3];
      if (!em || !(ts instanceof Date)) continue;
      if (isTestCheckinTs_(ts)) continue;   // v6.06: check-in de teste não conta
      const k = String(em).toLowerCase();
      const t = ts.getTime();
      if (!out[k] || t > out[k][0]) out[k] = [t, v[i][13] || null, v[i][15] || null];
    }
    return out;
  }, function (o) { return Object.keys(o).length > 0; });
}

/**
 * ▶ Gatilho de 10 min (installWarmCachesTrigger): recalcula o que é pesado ANTES de expirar —
 * resumo + dias da CTS, VID CALENDAR, lista de motoristas e a Ramp dos 2 meses fechados anteriores.
 * Fora de 06h–22h (SP) sai na hora. Cada parte tem try/catch: uma falha não derruba as outras.
 * CTS/VID/Ramp só são remontados se o cache tiver > 17 min (economiza cota de gatilho);
 * warmPortalCaches(true) no editor força tudo.
 */
function warmPortalCaches(force) {
  const forced = force === true;
  const hour = Number(Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'H'));
  if (!forced && (hour < PORTAL_CACHE_.warmFromHour || hour >= PORTAL_CACHE_.warmToHour)) {
    return { skipped: 'fora do horário (' + hour + 'h SP)' };
  }
  const t0 = Date.now();
  const out = { at: new Date().toISOString() };
  const stale = function (key) { return forced || portalCacheAge_(key) > PORTAL_CACHE_.warmRebuildMin * 60000; };
  const step = function (name, fn) {
    const t = Date.now();
    try { out[name] = fn(); } catch (e) { out[name] = 'ERRO: ' + e; Logger.log('[Portal Cache] warm ' + name + ' falhou: ' + e); }
    out[name + 'Ms'] = Date.now() - t;
  };
  step('cts', function () {
    if (!stale('ctsSum')) return 'cache novo';
    return storeCtsCaches_(buildRawCtsIndex_()) ? 'remontado (' + _rawCtsSourceUsed + ')' : 'vazio — não cacheado';
  });
  step('vid', function () {
    if (!stale('vidIdx')) return 'cache novo';
    const v = buildVidIndexByEmailLive_();
    const n = Object.keys(v).length;
    if (n) portalCachePut_('vidIdx', v, PORTAL_CACHE_.vidTtl);
    return n ? n + ' motoristas' : 'vazio — não cacheado';
  });
  step('drivers', function () {
    const list = getDriversListLive_();
    const ttl = drvListTtl_();
    if (!list.length || !ttl) return 'vazio/sem CTS — não cacheado';
    portalCachePut_('drvList', { d: list, src: _rawCtsSourceUsed }, ttl);
    return list.length + ' motoristas';
  });
  step('ramp', function () { return warmRampCaches_(forced); });
  out.totalMs = Date.now() - t0;
  Logger.log('[Portal Cache] warm: ' + JSON.stringify(out));
  return out;
}

/** Ramp dos 2 meses fechados anteriores (o mês atual inclui hoje → cache de 2 min, não compensa aquecer). */
function warmRampCaches_(forced) {
  const pad = function (x) { return ('0' + x).slice(-2); };
  const now = new Date();
  const done = [];
  for (let k = 1; k <= 2; k++) {
    let y = now.getFullYear(), m = now.getMonth() + 1 - k;
    while (m < 1) { m += 12; y--; }
    const last = new Date(Date.UTC(y, m, 0)).getUTCDate();
    const s = y + '-' + pad(m) + '-01', e = y + '-' + pad(m) + '-' + pad(last);
    const key = 'ramp|' + s + '|' + e + '|' + rampSignature_();
    if (!forced && portalCacheAge_(key) < PORTAL_CACHE_.warmRebuildMin * 60000) { done.push(s.slice(0, 7) + ' cache novo'); continue; }
    const r = getRampDataLive_(s, e);
    if (rampCacheable_(r)) portalCachePut_(key, r, PORTAL_CACHE_.rampTtl);
    done.push(s.slice(0, 7) + ': ' + r.totalCount + ' tx (base até ' + r.lastTxDate + ')');
  }
  return done.join(' · ');
}

/** ▶ Rodar 1× no editor: instala o gatilho de 10 min do warmPortalCaches e já aquece agora. */
function installWarmCachesTrigger() {
  removeWarmCachesTrigger();
  ScriptApp.newTrigger('warmPortalCaches').timeBased().everyMinutes(PORTAL_CACHE_.warmEveryMin).create();
  const r = warmPortalCaches(true);
  Logger.log('[Portal Cache] gatilho de ' + PORTAL_CACHE_.warmEveryMin + ' min instalado (roda das ' +
    PORTAL_CACHE_.warmFromHour + 'h às ' + PORTAL_CACHE_.warmToHour + 'h SP). Primeiro aquecimento: ' + JSON.stringify(r));
  return r;
}

/** ▶ Desliga o aquecimento (o cache continua funcionando, só esfria quando expira). */
function removeWarmCachesTrigger() {
  let n = 0;
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'warmPortalCaches') { ScriptApp.deleteTrigger(t); n++; }
  });
  Logger.log('[Portal Cache] gatilhos do warmPortalCaches removidos: ' + n);
  return n;
}

/** ▶ Apaga o cache do portal na hora (resumo da CTS, VID, lista, RH da Ramp, último check-in). */
function clearPortalCaches() {
  const keys = ['ctsSum', 'vidIdx', 'drvList', 'hrIdx', 'lastCk'].concat(ctsRecentMonths_().map(function (m) { return 'ctsDays|' + m; }));
  keys.forEach(portalCacheRemove_);
  _ctsSummaryMemo = null;
  Logger.log('[Portal Cache] apagado: ' + keys.join(', ') + ' (Ramp por período vence sozinha em ≤ 30 min ou ao colar linhas)');
  return keys;
}

/**
 * Lista de drivers ativos com eficiência calculada do mês corrente
 * (via RAW CTS DATA). Usado pelo seletor + ranking top/bottom 5.
 *
 * Retorna: [{ name, email, country, vid, efficiency, qcScore, status,
 *             idleTotal, tkm, kmDriven, mappingDays }]
 */
function getDriversListLive_() {   // v5.99: montagem ao vivo — o getDriversList_ (cache de 15 min) fica no bloco CACHE DO PORTAL
  const drivers = getActiveDrivers();
  const vidIndex = buildVidIndexByEmail_();
  const ctsIndex = getCtsSummaryIndex_();   // v5.99: resumo da CTS cacheado (a lista não usa os dias)
  const currentMonth = getCurrentMonthKey_();

  // Se mês atual não tem dados ainda (começo do mês), tenta o anterior
  let useMonth = currentMonth;
  let monthHasData = false;
  for (const email in ctsIndex) {
    if (ctsIndex[email][currentMonth]) { monthHasData = true; break; }
  }
  if (!monthHasData) {
    // Fallback: pega o mês mais recente que tem dados
    const allMonths = new Set();
    for (const email in ctsIndex) {
      for (const m in ctsIndex[email]) allMonths.add(m);
    }
    const sortedMonths = Array.from(allMonths).sort((a, b) => {
      const [ma, ya] = a.split('.').map(Number);
      const [mb, yb] = b.split('.').map(Number);
      return (yb - ya) || (mb - ma);
    });
    if (sortedMonths.length > 0) useMonth = sortedMonths[0];
  }

  return drivers.map(d => {
    const emailKey = d.email.toLowerCase();
    const ctsMonth = ctsIndex[emailKey] && ctsIndex[emailKey][useMonth];
    const vid = vidIndex[emailKey];

    // Eficiência: prioritariamente do RAW CTS (mais confiável)
    let efficiency = null;
    let tkm = null, kmDriven = null, mappingDays = 0, idleTotal = 0;
    if (ctsMonth && ctsMonth.km > 0) {
      efficiency = ctsMonth.tkm / ctsMonth.km;
      tkm = ctsMonth.tkm;
      kmDriven = ctsMonth.km;
      mappingDays = ctsMonth.mappingDays;
      idleTotal = ctsMonth.idleDays.total;
    } else if (vid && vid.efficiency) {
      // Fallback pra VID CALENDAR
      efficiency = safeNumber(vid.efficiency);
    }

    return {
      name: d.name,
      email: d.email,
      country: d.country,
      // v5.98: NA não tem CTS nem VID Calendar → VID fixo da Mastersheet RH ("Assigned VID")
      vid: ctsMonth && ctsMonth.vid ? ctsMonth.vid : (vid ? vid.vid : (d.vid || null)),
      efficiency: efficiency,
      qcScore: vid && vid.qcScore !== null ? safeNumber(vid.qcScore) : null,
      status: vid ? vid.statusPerGoogle : null,
      idleTotal: idleTotal,
      tkm: tkm,
      kmDriven: kmDriven,
      mappingDays: mappingDays,
      nonField: d.nonField,   // v5.99: só vem quando true (não-campo, ver isNonFieldEmail_) — ops-map/rankings filtram
      monthUsed: useMonth,  // pra debug
    };
  });
}

function isFiniteNum_(x) { return typeof x === 'number' && isFinite(x); }

/**
 * v5.44: Frota inteira por VID — última localização conhecida de CADA VID
 * (inclusive parados), independente de ser o VID atual do motorista. Usado no ops-map.
 *
 * Posição é DATE-AWARE: pro VID, pega o check-in do último motorista que o rodou
 * MAIS PRÓXIMO da data em que rodou — assim um carro parado fica onde estava no
 * último dia que rodou, não onde o motorista está hoje (que pode estar com outro
 * VID em outra cidade). Fallback: casa/base do motorista. Sem nada → lat/lng null.
 *
 * Retorna: [{ vid, email, driverName, driverActive, country, lastDate, daysAgo,
 *             lat, lng, posSource('checkin'|'home'|'none') }]
 */
function getFleetVids_() {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);

  // 1) RAW CTS → por VID, a linha mais recente {email, data, country}
  const vidLast = {};
  const data = getRawCtsValues_();   // v5.81: CTS Mirror, fallback RAW CTS DATA
  if (data.length >= 2) {
    const h = data[0];
    const vIdx = findHeader_(h, ['VID', 'vehicle_id']), eIdx = findHeader_(h, ['email']),
          dIdx = findHeader_(h, ['drive_date']), cIdx = findHeader_(h, ['country', 'country_code']);
    if (vIdx >= 0 && dIdx >= 0) {
      for (let i = 1; i < data.length; i++) {
        const vidRaw = data[i][vIdx];
        if (!vidRaw) continue;
        const vid = String(vidRaw).trim();
        if (!vid) continue;
        const dObj = parseRawCtsDate_(data[i][dIdx]);
        const tm = dObj ? dObj.getTime() : 0;
        const cur = vidLast[vid];
        if (!cur || tm > cur.time) {
          vidLast[vid] = {
            vid: vid,
            email: (eIdx >= 0 && data[i][eIdx]) ? String(data[i][eIdx]).trim().toLowerCase() : '',
            time: tm,
            dateStr: dObj ? Utilities.formatDate(dObj, 'America/Sao_Paulo', 'yyyy-MM-dd') : null,
            country: cIdx >= 0 ? String(data[i][cIdx] || '').trim() : '',
          };
        }
      }
    }
  }

  // 2) Check-ins por email → [{time, lat, lng}]
  const ciByEmail = {};
  const ciSheet = ss.getSheetByName(CONFIG.checkinSheet);
  if (ciSheet && ciSheet.getLastRow() > 1) {
    const ci = ciSheet.getDataRange().getValues();
    for (let i = 1; i < ci.length; i++) {
      const ts = ci[i][0], email = ci[i][3], lat = ci[i][9], lng = ci[i][10];
      if (!email || !(ts instanceof Date) || !isFiniteNum_(lat) || !isFiniteNum_(lng)) continue;
      if (isTestCheckinTs_(ts)) continue;   // v6.06: check-in de teste não conta
      const key = String(email).trim().toLowerCase();
      (ciByEmail[key] = ciByEmail[key] || []).push({ time: ts.getTime(), lat: lat, lng: lng });
    }
  }

  // 3) Casa/base por email (fallback de posição)
  const baseByEmail = {};
  const baseSheet = ss.getSheetByName(CONFIG.baseSheet);
  if (baseSheet && baseSheet.getLastRow() > 1) {
    const bd = baseSheet.getDataRange().getValues();
    for (let i = 1; i < bd.length; i++) {
      const email = bd[i][1], ts = bd[i][0];
      if (!email) continue;
      const key = String(email).trim().toLowerCase();
      if (!baseByEmail[key] || ts > baseByEmail[key].ts) {
        baseByEmail[key] = { lat: bd[i][5], lng: bd[i][6], ts: ts };
      }
    }
  }

  // 4) email → nome + ativo (HR Database, todos — inclusive inativos)
  const nameByEmail = {}, activeByEmail = {};
  const hrVidByEmail = {};   // v5.98: VID fixo (NA) → { vid, country }
  const hrAll = getHrValues_();   // v5.98: Mastersheet RH (LATAM + NA), fallback HR da Mastersheet
  if (hrAll.length > 1) {
    const headers = hrAll[0];
    const findCol = function () {
      const names = Array.prototype.slice.call(arguments);
      for (let i = 0; i < headers.length; i++) {
        const hh = String(headers[i] || '').trim().toLowerCase();
        for (let j = 0; j < names.length; j++) if (hh === names[j].toLowerCase()) return i;
      }
      return -1;
    };
    const iName = hrNameCol_(headers);
    const iEmail = findCol('Corporate E-mail', 'Email', 'Driver Email');
    const iSit = findCol('Situation', 'Status', 'Driver Status');
    const iVid = findCol(PORTAL_HR.vidHeader), iCountry = findCol('Country');
    if (iEmail >= 0) {
      const hd = hrAll.slice(1);
      for (let i = 0; i < hd.length; i++) {
        const key = String(hd[i][iEmail] || '').trim().toLowerCase();
        if (!key) continue;
        if (iName >= 0) nameByEmail[key] = String(hd[i][iName] || '').trim();
        const sit = iSit >= 0 ? String(hd[i][iSit] || '').trim().toLowerCase() : 'active';
        activeByEmail[key] = (sit === 'active' || sit === 'ativo' || sit === 'activo' || sit === '');
        const hv = iVid >= 0 ? portalVid_(hd[i][iVid]) : '';
        if (hv && activeByEmail[key]) hrVidByEmail[key] = { vid: hv, country: iCountry >= 0 ? String(hd[i][iCountry] || '').trim() : '' };
      }
    }
  }

  // 4b) v5.98: VID fixo da Mastersheet RH que NÃO aparece na CTS (América do Norte):
  // entra na frota com a data/posição do último check-in do motorista (ou a casa/base).
  for (const em in hrVidByEmail) {
    const hv = hrVidByEmail[em];
    if (vidLast[hv.vid]) continue;   // já veio da CTS → a CTS manda
    const cis = ciByEmail[em] || [];
    let lastT = 0;
    for (let k = 0; k < cis.length; k++) if (cis[k].time > lastT) lastT = cis[k].time;
    vidLast[hv.vid] = {
      vid: hv.vid, email: em, time: lastT,
      dateStr: lastT ? Utilities.formatDate(new Date(lastT), 'America/Sao_Paulo', 'yyyy-MM-dd') : null,
      country: hv.country,
    };
  }

  // 5) Monta saída com posição date-aware
  const now = Date.now();
  const out = [];
  for (const vid in vidLast) {
    const v = vidLast[vid];
    let lat = null, lng = null, posSource = 'none';
    const cis = v.email ? ciByEmail[v.email] : null;
    if (cis && cis.length) {
      let best = null, bestDiff = Infinity;
      const target = v.time || now;
      for (let k = 0; k < cis.length; k++) {
        const diff = Math.abs(cis[k].time - target);
        if (diff < bestDiff) { bestDiff = diff; best = cis[k]; }
      }
      if (best) { lat = best.lat; lng = best.lng; posSource = 'checkin'; }
    }
    if ((lat === null || lng === null) && v.email && baseByEmail[v.email] &&
        isFiniteNum_(baseByEmail[v.email].lat) && isFiniteNum_(baseByEmail[v.email].lng)) {
      lat = baseByEmail[v.email].lat; lng = baseByEmail[v.email].lng; posSource = 'home';
    }
    out.push({
      vid: v.vid,
      email: v.email,
      driverName: nameByEmail[v.email] || '',
      driverActive: !!activeByEmail[v.email],
      country: v.country,
      lastDate: v.dateStr,
      daysAgo: v.time ? Math.floor((now - v.time) / 86400000) : null,
      lat: lat, lng: lng, posSource: posSource,
    });
  }
  out.sort(function (a, b) {
    return String(a.country).localeCompare(String(b.country)) || ((a.daysAgo || 0) - (b.daysAgo || 0));
  });
  return out;
}

/**
 * v5.99: índice email→info da VID CALENDAR (+ QC da CTS) — cacheado 30 min (perfil, lista, SSDs do check-in).
 */
function buildVidIndexByEmail_() {
  return portalCached_('vidIdx', PORTAL_CACHE_.vidTtl, buildVidIndexByEmailLive_, function (v) { return !!v && Object.keys(v).length > 0; });
}

/**
 * Constrói índice email→info da VID CALENDAR (ao vivo — v5.99: use buildVidIndexByEmail_, que é cacheado).
 */
function buildVidIndexByEmailLive_() {
  const ss = masterSs_();
  const sheet = getSheetWithFallback_(ss, CONFIG.vidCalendarSheet, ['VID CALENDAR', 'VID Calendar', 'VID Monthly Calendar']);
  if (!sheet || sheet.getLastRow() < 14) return {};

  // ⚠ A ordem das colunas dessa aba MUDA ao longo do tempo (já trocaram E/F).
  // Fazemos lookup dinâmico por header pra ser resiliente a reordenações.
  // Headers ficam na linha 13.
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(13, 1, 1, lastCol).getValues()[0];

  // Helper: procura coluna por nome — case-insensitive, aceita variações
  const findCol = (...names) => {
    for (let i = 0; i < headers.length; i++) {
      const h = String(headers[i] || '').trim().toLowerCase();
      for (const n of names) {
        if (h === n.toLowerCase()) return i;
      }
    }
    return -1;
  };

  // Mapeia colunas por header. Inclui variações conhecidas (ex: "Efficiancy"
  // com erro de digitação que aparece na planilha hoje).
  const idx = {
    vid: findCol('VID'),
    country: findCol('Country'),
    floating: findCol('Floating Car?', 'Floating'),
    tkm: findCol('TKM'),
    kmDriven: findCol('KM Driven', 'KM'),
    efficiency: findCol('Efficiency', 'Efficiancy'),  // ⚠ typo na planilha
    mappingDays: findCol('Mapping Days'),
    avgTkmPerDay: findCol('Average TKM Per Mapping Day', 'Avg TKM Per Day'),
    email: findCol('Current/Last Driver', 'Driver Email', 'Email'),
    baselinePct: findCol('Baseline %', 'Baseline'),
    qcScore: findCol('QC Score'),
    status: findCol('Status Per Google', 'Status'),
    personal: findCol('Personal'),
    disks: findCol('Disks'),
    mech: findCol('Mech.', 'Mech'),
    tech: findCol('Tech.', 'Tech'),
    weather: findCol('Weather'),
  };

  if (idx.email < 0 || idx.vid < 0) {
    Logger.log('⚠ buildVidIndexByEmail_: colunas essenciais não encontradas. Headers: ' + headers.join(' | '));
    return {};
  }

  const data = sheet.getRange(14, 1, lastRow - 13, lastCol).getValues();

  const safeGet = (row, i) => i >= 0 ? row[i] : null;

  // v5.81: QC Score vem da aba QC da CTS (espelho), mês corrente; sem foto
  // avaliada no mês, cai no QC da VID CALENDAR.
  const qcMonth = getCurrentMonthKey_();

  const index = {};
  data.forEach(row => {
    const email = safeGet(row, idx.email);
    if (!email || typeof email !== 'string') return;
    if (email.toLowerCase() === 'no driver') return;
    const ctsQc = getMirrorQcScore_(email, qcMonth);

    index[email.toLowerCase()] = {
      vid: safeGet(row, idx.vid),
      country: safeGet(row, idx.country),
      isFloating: safeGet(row, idx.floating),
      tkm: safeGet(row, idx.tkm),
      kmDriven: safeGet(row, idx.kmDriven),
      efficiency: safeGet(row, idx.efficiency),
      mappingDays: safeGet(row, idx.mappingDays),
      avgTkmPerDay: safeGet(row, idx.avgTkmPerDay),
      baselinePct: safeGet(row, idx.baselinePct),
      qcScore: ctsQc !== null ? ctsQc : safeGet(row, idx.qcScore),
      statusPerGoogle: safeGet(row, idx.status),
      personal: safeGet(row, idx.personal),
      disks: safeGet(row, idx.disks),
      mech: safeGet(row, idx.mech),
      tech: safeGet(row, idx.tech),
      weather: safeGet(row, idx.weather),
    };
  });

  return index;
}

/**
 * Payload completo de um driver. Combina HR + VID CALENDAR + RAW CTS DATA
 * (mês corrente + histórico de meses) + base atual + último check-in.
 *
 * Estrutura retornada (resumida):
 * {
 *   driver: { name, email, country, status, hireDate, cardLast4 },
 *   vid: { vid, isFloating, tkm, kmDriven, efficiency, mappingDays,
 *          qcScore, statusPerGoogle, ... },
 *   currentMonth: 'M.YYYY',  // mês usado pros cálculos principais
 *   metrics: {                // do RAW CTS DATA (fonte primária)
 *     tkm, km, efficiency, mappingDays, billableHours,
 *     idleDays: { Personal, Mech, Tech, Weather, Disks, ..., total },
 *     days: [{ date, tkm, km, status, billableHours }, ...],
 *   },
 *   monthlyHistory: [          // últimos N meses
 *     { month, tkm, km, efficiency, mappingDays, idleTotal, billableHours }
 *   ],
 *   baseline: { countryAvgEfficiency, countryAvgQc, countryDriversCount },
 *   currentBase: { type, address, lat, lng, radius },
 *   lastCheckin: { date, hoursAgo, vehicleStatus, notes },
 * }
 */
function getDriverProfile_(email) {
  const emailLower = email.toLowerCase();
  const ss = masterSs_();   // v5.99: 1 openById por execução

  // ---- 1) Info da HR ----
  const hrData = getHrValues_();   // v5.98: Mastersheet RH (LATAM + NA), fallback HR da Mastersheet
  const hrHeaders = hrData[0];
  const hrVidIdx = hrHeaders.indexOf(PORTAL_HR.vidHeader);   // v5.98: VID fixo (NA)
  const hrEmailIdx = hrHeaders.indexOf('Corporate E-mail');
  const hrNameIdx = hrNameCol_(hrHeaders);
  const hrCountryIdx = hrHeaders.indexOf('Country');
  const hrSituationIdx = hrHeaders.indexOf('Situation');
  const hrHireDateIdx = hrHeaders.indexOf('Hire Date');
  const hrCardPhysIdx = hrHeaders.indexOf('Ramp Card Last 4');

  let driverInfo = null;
  for (let i = 1; i < hrData.length; i++) {
    const rowEmail = hrData[i][hrEmailIdx];
    if (rowEmail && String(rowEmail).toLowerCase() === emailLower) {
      driverInfo = {
        name: hrData[i][hrNameIdx],
        email: rowEmail,
        country: hrData[i][hrCountryIdx],
        status: hrData[i][hrSituationIdx],
        hireDate: hrData[i][hrHireDateIdx]
          ? Utilities.formatDate(new Date(hrData[i][hrHireDateIdx]), 'America/Sao_Paulo', 'yyyy-MM-dd')
          : null,
        cardLast4: hrData[i][hrCardPhysIdx] || null,
        assignedVid: hrVidIdx >= 0 ? portalVid_(hrData[i][hrVidIdx]) : '',   // v5.98
        nonField: isNonFieldEmail_(rowEmail) || undefined,   // v5.99: só vem quando true (não-campo)
      };
      break;
    }
  }
  if (!driverInfo) return null;

  // ---- 2) VID Calendar (info estática + QC + status) ----
  const vidIndex = buildVidIndexByEmail_();
  // v5.98: NA não tem VID Calendar → VID fixo da Mastersheet RH (sem QC/status/TKM, que vêm da CTS)
  const vidInfo = vidIndex[emailLower] || (driverInfo.assignedVid ? {
    vid: driverInfo.assignedVid, isFloating: false, qcScore: null, statusPerGoogle: null,
    tkm: null, kmDriven: null, efficiency: null, country: driverInfo.country,
  } : null);

  // ---- 3) RAW CTS DATA — mês corrente + histórico ----
  const ctsIndex = getCtsSummaryIndex_();   // v5.99: resumo cacheado; os dias do mês vêm de getCtsDaysFor_
  const driverCts = ctsIndex[emailLower] || {};

  // Mês mais recente que o driver tem dados (geralmente o atual)
  const driverMonths = Object.keys(driverCts);
  let currentMonth = getCurrentMonthKey_();
  if (!driverCts[currentMonth] && driverMonths.length > 0) {
    // Fallback: usa o mês mais recente do driver
    currentMonth = driverMonths.sort((a, b) => {
      const [ma, ya] = a.split('.').map(Number);
      const [mb, yb] = b.split('.').map(Number);
      return (yb - ya) || (mb - ma);
    })[0];
  }

  let metrics = null;
  if (driverCts[currentMonth]) {
    const m = driverCts[currentMonth];
    metrics = {
      vid: m.vid,  // VID que ele tá dirigindo este mês (do RAW CTS)
      tkm: Math.round(m.tkm * 100) / 100,
      km: Math.round(m.km * 100) / 100,
      efficiency: m.km > 0 ? m.tkm / m.km : null,
      mappingDays: m.mappingDays,
      idleDays: m.idleDays,
      billableHours: Math.round(m.billableHours * 100) / 100,
      days: (m.days || getCtsDaysFor_(emailLower, currentMonth)).sort((a, b) => (a.date || '').localeCompare(b.date || '')),   // v5.99
    };
  }

  // Histórico mensal (todos os meses que o driver tem dados)
  const monthlyHistory = driverMonths
    .sort((a, b) => {
      const [ma, ya] = a.split('.').map(Number);
      const [mb, yb] = b.split('.').map(Number);
      return (ya - yb) || (ma - mb);
    })
    .map(month => {
      const m = driverCts[month];
      return {
        month: month,
        tkm: Math.round(m.tkm * 100) / 100,
        km: Math.round(m.km * 100) / 100,
        efficiency: m.km > 0 ? m.tkm / m.km : null,
        mappingDays: m.mappingDays,
        idleTotal: m.idleDays.total,
        billableHours: Math.round(m.billableHours * 100) / 100,
      };
    });

  // ---- 4) Baseline do país (avg eficiência via RAW CTS — mês corrente) ----
  let countryAvgEff = null, countryAvgQc = null, countryDriversCount = 0;
  if (driverInfo.country) {
    const countryStats = [];
    for (const otherEmail in ctsIndex) {
      const monthData = ctsIndex[otherEmail][currentMonth];
      // v5.81: matchCountry_ — o espelho manda 'Mexico' e a HR pode ter 'México'
      if (monthData && monthData.km > 0 && matchCountry_(monthData.country, driverInfo.country)) {
        countryStats.push(monthData.tkm / monthData.km);
      }
    }
    if (countryStats.length > 0) {
      countryAvgEff = countryStats.reduce((s, v) => s + v, 0) / countryStats.length;
      countryDriversCount = countryStats.length;
    }
    // QC vem da VID CALENDAR (não tem na RAW CTS)
    const sameCountryDrivers = Object.values(vidIndex).filter(v => v.country === driverInfo.country);
    const validQc = sameCountryDrivers.filter(v => safeNumber(v.qcScore) > 0);
    if (validQc.length > 0) {
      countryAvgQc = validQc.reduce((s, v) => s + safeNumber(v.qcScore), 0) / validQc.length;
    }
  }

  // ---- 5) Current base + último check-in + casa do driver ----
  let currentBase = null;
  let lastCheckin = null;
  let driverHome = null;  // homeLat/homeLng da HR (casa cadastrada)

  // 5a) Casa cadastrada na HR
  const hrHomeLatIdx = hrHeaders.indexOf('Home Lat');
  const hrHomeLngIdx = hrHeaders.indexOf('Home Lng');
  const hrAddressIdx = hrHeaders.indexOf('Full Adress');
  if (hrHomeLatIdx >= 0 && hrHomeLngIdx >= 0) {
    for (let i = 1; i < hrData.length; i++) {
      if (hrData[i][hrEmailIdx] && String(hrData[i][hrEmailIdx]).toLowerCase() === emailLower) {
        const lat = hrData[i][hrHomeLatIdx];
        const lng = hrData[i][hrHomeLngIdx];
        if (lat && lng && typeof lat === 'number' && typeof lng === 'number') {
          driverHome = {
            lat: lat,
            lng: lng,
            address: hrAddressIdx >= 0 ? (hrData[i][hrAddressIdx] || '') : '',
          };
        }
        break;
      }
    }
  }

  // 5b) Base atual da aba Driver Base Location
  // Mesma lógica do getDashboardData: pega a base mais recente desse email
  try {
    const baseSheet = ss.getSheetByName(CONFIG.baseSheet);
    if (baseSheet && baseSheet.getLastRow() > 1) {
      const baseData = baseSheet.getDataRange().getValues();
      let mostRecentTs = null;
      let mostRecentBase = null;
      for (let i = 1; i < baseData.length; i++) {
        const baseEmail = baseData[i][1];
        const baseTs = baseData[i][0];
        if (!baseEmail || String(baseEmail).toLowerCase() !== emailLower) continue;
        if (!(baseTs instanceof Date)) continue;
        if (!mostRecentTs || baseTs > mostRecentTs) {
          mostRecentTs = baseTs;
          mostRecentBase = {
            type: baseData[i][3],
            address: baseData[i][4],
            lat: baseData[i][5],
            lng: baseData[i][6],
            radius: 0,  // base não tem radius (é localização pontual)
          };
        }
      }
      if (mostRecentBase && mostRecentBase.lat && mostRecentBase.lng) {
        currentBase = mostRecentBase;
      }
    }
  } catch (e) {
    Logger.log('Erro buscando base do driver: ' + e);
  }

  // 5c) Último check-in (pra info do hero — não pro mapa, que usa getDriverHistory)
  // v5.99: índice compacto { email: [ts, vehicleStatus, notes] } com cache de 2 min — lê A–P da aba,
  // não as ~35 colunas; mesma regra (maior timestamp do e-mail).
  try {
    const ck = getLastCheckinIndex_()[emailLower];
    if (ck) {
      lastCheckin = {
        date: new Date(ck[0]).toISOString(),
        hoursAgo: (Date.now() - ck[0]) / 3600000,
        vehicleStatus: ck[1],
        notes: ck[2],
      };
    }
  } catch (e) {
    Logger.log('Erro buscando último check-in: ' + e);
  }

  // ---- 6) Assets (discos, celular) — busca por VID ----
  let assets = null;
  try {
    // Pega VID do CTS atual (mais confiável); fallback pra VID Calendar
    const lookupVid = (metrics && metrics.vid) || (vidInfo && vidInfo.vid) || null;
    if (lookupVid) {
      assets = getDriverAssets_(lookupVid, email);
    } else if (email) {
      assets = getDriverAssets_(null, email);   // v5.84
    }
  } catch (e) {
    Logger.log('Erro buscando assets: ' + e);
  }

  // ---- 7) Multas (Fines LATAM) — busca pelo nome ----
  let fines = [];
  try {
    fines = getDriverFines_(driverInfo.name);
  } catch (e) {
    Logger.log('Erro buscando multas: ' + e);
  }

  // ---- 8) Vehicle Issues (acidentes, mech, tech tracking) ----
  let vehicleIssues = [];
  try {
    vehicleIssues = getDriverVehicleIssues_(emailLower);
  } catch (e) {
    Logger.log('Erro buscando vehicle issues: ' + e);
  }

  return {
    driver: driverInfo,
    vid: vidInfo ? {
      vid: vidInfo.vid,
      isFloating: vidInfo.isFloating,
      qcScore: vidInfo.qcScore !== null ? safeNumber(vidInfo.qcScore) : null,
      statusPerGoogle: vidInfo.statusPerGoogle,
      // VID CALENDAR também tem TKM/KM/eff mas usamos o do RAW CTS
      vidCalendarTkm: safeNumber(vidInfo.tkm),
      vidCalendarKm: safeNumber(vidInfo.kmDriven),
      vidCalendarEfficiency: safeNumber(vidInfo.efficiency),
    } : null,
    currentMonth: currentMonth,
    metrics: metrics,
    monthlyHistory: monthlyHistory,
    baseline: {
      countryAvgEfficiency: countryAvgEff,
      countryAvgQc: countryAvgQc,
      countryDriversCount: countryDriversCount,
    },
    currentBase: currentBase,
    driverHome: driverHome,  // {lat, lng, address} ou null se não cadastrada na HR
    lastCheckin: lastCheckin,
    assets: assets,           // {discCount, discInUse, otherDiscs[], ...} ou null
    fines: fines,             // array (vazio se não tem)
    vehicleIssues: vehicleIssues,  // array (vazio se não tem)
  };
}


/**
 * Carrega índice de drivers da HR DATABASE com 2 modos de lookup:
 *   - byCard['1234']  → driver info (cartão físico OU virtual)
 *   - byName['joaodasilva'] → driver info (nome normalizado)
 *
 * Inclui TODOS os drivers (ativos e inativos) porque transações Ramp podem
 * referenciar drivers que já saíram da empresa.
 *
 * Driver info: { fullName, email, country, active }
 */
function buildHrIndex_() {
  const data = getHrValues_();   // v5.98: Mastersheet RH (LATAM + NA), fallback HR da Mastersheet
  if (data.length <= 1) {
    return { byCard: {}, byName: {} };
  }
  const headers = data[0];

  const nameIdx = hrNameCol_(headers);
  const cardPhysIdx = headers.indexOf('Ramp Card Last 4');
  const cardVirtIdx = headers.indexOf('Virtual Ramp Card Last 4');
  const emailIdx = headers.indexOf('Corporate E-mail');
  const countryIdx = headers.indexOf('Country');
  const situationIdx = headers.indexOf('Situation');

  const byCard = {};
  const byName = {};

  for (let i = 1; i < data.length; i++) {
    const name = data[i][nameIdx];
    if (!name) continue;
    const info = {
      fullName: String(name).trim(),
      email: String(data[i][emailIdx] || '').trim(),
      country: String(data[i][countryIdx] || '').trim(),
      active: data[i][situationIdx] === 'Active',
    };

    // Indexa por nome (normalizado)
    const nKey = nameKey_(info.fullName);
    if (nKey) byName[nKey] = info;

    // Indexa por cartão físico
    if (cardPhysIdx >= 0) {
      const cardP = data[i][cardPhysIdx];
      if (cardP) {
        const key = String(cardP).trim().replace(/^'/, '').replace(/\.0$/, '');
        if (key) byCard[key] = info;
      }
    }

    // Indexa por cartão virtual
    if (cardVirtIdx >= 0) {
      const cardV = data[i][cardVirtIdx];
      if (cardV) {
        const key = String(cardV).trim().replace(/^'/, '').replace(/\.0$/, '');
        if (key) byCard[key] = info;
      }
    }
  }

  return { byCard: byCard, byName: byName };
}


/**
 * Acha check-in mais próximo do driver (por email) na data da transação.
 * Versão da findCheckinForTransaction_ original, mas usando email direto
 * em vez de nome (eliminando uma camada de incerteza).
 */
function findCheckinByEmail_(email, txDate, checkinsByKey) {
  if (!email) return { lat: null, lng: null, status: 'no_driver', checkinDate: null };

  const txDateStr = spYmd_(txDate);   // v5.99: memoizado

  // Tenta dia exato primeiro
  let key = email.toLowerCase() + '|' + txDateStr;
  if (checkinsByKey[key]) {
    return {
      lat: checkinsByKey[key].lat,
      lng: checkinsByKey[key].lng,
      status: 'exact',
      checkinDate: txDateStr,
    };
  }

  // Tenta ±1 dia, ±2 dias
  for (let offset of [-1, 1, -2, 2]) {
    const d = new Date(txDate);
    d.setDate(d.getDate() + offset);
    const dStr = spYmd_(d);   // v5.99: memoizado
    key = email.toLowerCase() + '|' + dStr;
    if (checkinsByKey[key]) {
      return {
        lat: checkinsByKey[key].lat,
        lng: checkinsByKey[key].lng,
        status: 'nearby_' + (offset > 0 ? 'after' : 'before'),
        checkinDate: dStr,
      };
    }
  }

  return { lat: null, lng: null, status: 'no_checkin', checkinDate: null };
}

/**
 * Helper: normaliza nome pra match (lowercase, sem acentos, sem espaços extras).
 */
function nameKey_(name) {
  if (!name) return '';
  return String(name)
    .toLowerCase()
    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')  // remove acentos
    .replace(/[^a-z\s]/g, '')  // só letras e espaços
    .replace(/\s+/g, ' ')
    .trim();
}

/**
 * Helper: parseia país do nome do department.
 * 'SVDO_Brazil_Ace' → 'Brazil'
 * 'SVDO_Mexico_Ace' → 'México' (com acento, igual ao usado no resto do sistema)
 * 'ACE_Admin' / 'LATAM' → 'LATAM'
 */
function parseCountryFromDept_(dept) {
  if (!dept) return 'LATAM';
  const m = String(dept).match(/SVDO_(\w+)_Ace/);
  if (m) {
    const c = m[1];
    if (c === 'Mexico') return 'México';
    return c;
  }
  return 'LATAM';
}

let _checkinAkMemo = null;   // v5.99: colunas A–K da aba de check-in, 1 leitura por execução
/**
 * Constrói índice de check-ins do período: { 'nameKey|date': {lat, lng, email, name} }
 * v5.99: e também { 'email|date': ... } (é por e-mail que findCheckinByEmail_ procura).
 */
function buildCheckinIndex_(startDate, endDate) {
  const ss = masterSs_();   // v5.99
  const sheet = ss.getSheetByName(CONFIG.checkinSheet);
  const index = {};
  if (!sheet || sheet.getLastRow() <= 1) return index;

  const start = new Date(startDate + 'T00:00:00-03:00');
  const end = new Date(endDate + 'T23:59:59-03:00');

  // v5.99: só A–K (as colunas que o índice usa), não as ~35; memo por execução (o aquecimento faz 2 meses)
  const data = _checkinAkMemo || (_checkinAkMemo = sheet.getRange(1, 1, sheet.getLastRow(), Math.min(11, sheet.getLastColumn())).getValues());
  for (let i = 1; i < data.length; i++) {
    const ts = data[i][0];
    if (!(ts instanceof Date) || ts < start || ts > end) continue;
    if (isTestCheckinTs_(ts)) continue;   // v6.06: check-in de teste não conta

    const name = data[i][2];
    const email = data[i][3];
    const destLat = data[i][9];
    const destLng = data[i][10];
    if (!name || (!destLat && !destLng)) continue;

    const dateStr = Utilities.formatDate(ts, 'America/Sao_Paulo', 'yyyy-MM-dd');
    const key = nameKey_(name) + '|' + dateStr;
    // Mantém o mais recente do dia (caso tenha múltiplos check-ins)
    if (!index[key] || ts > index[key]._ts) {
      index[key] = {
        _ts: ts,
        lat: destLat,
        lng: destLng,
        email: email,
        name: name,
        dateStr: dateStr,
      };
    }
    // v5.99: findCheckinByEmail_ procura por "email|data", mas o índice só tinha "nome|data" — nenhuma
    // transação da Ramp achava o check-in (locatedCount sempre 0). Indexa pelo e-mail também.
    const emailKey = email ? String(email).trim().toLowerCase() + '|' + dateStr : '';
    if (emailKey && (!index[emailKey] || ts > index[emailKey]._ts)) {
      index[emailKey] = { _ts: ts, lat: destLat, lng: destLng, email: email, name: name, dateStr: dateStr };
    }
  }

  return index;
}

/**
 * Tenta achar check-in que corresponda a uma transação.
 *
 * Estratégia:
 * 1) Match exato por (nameKey + data da tx)
 * 2) Se não achar, tenta ±1 dia, ±2 dias (nearby)
 * 3) Se driver não tá em drivers ativos, retorna 'no_driver'
 */
function findCheckinForTransaction_(userName, txDate, driversByNameKey, checkinsByKey) {
  const userKey = nameKey_(userName);
  if (!userKey) {
    return { lat: null, lng: null, status: 'no_driver', email: null };
  }

  // Match driver pelo nome (tenta exato, depois primeiro+último nome só, depois substrings)
  let matchedDriver = driversByNameKey[userKey];
  let matchedKey = userKey;

  if (!matchedDriver) {
    // Tenta match parcial (primeiro nome + último nome do user)
    const parts = userKey.split(' ');
    if (parts.length >= 2) {
      const shortKey = parts[0] + ' ' + parts[parts.length - 1];
      matchedDriver = driversByNameKey[shortKey];
      if (matchedDriver) matchedKey = shortKey;
    }
  }

  if (!matchedDriver) {
    // Match por substring: primeiro nome do Ramp ⊂ algum driver
    const firstName = userKey.split(' ')[0];
    if (firstName && firstName.length >= 4) {
      for (const dKey in driversByNameKey) {
        if (dKey.includes(firstName) || firstName.includes(dKey.split(' ')[0])) {
          matchedDriver = driversByNameKey[dKey];
          matchedKey = dKey;
          break;
        }
      }
    }
  }

  if (!matchedDriver) {
    return { lat: null, lng: null, status: 'no_driver', email: null };
  }

  // Tenta match com check-in no mesmo dia
  const txDateStr = Utilities.formatDate(txDate, 'America/Sao_Paulo', 'yyyy-MM-dd');
  const exactKey = matchedKey + '|' + txDateStr;

  if (checkinsByKey[exactKey]) {
    const c = checkinsByKey[exactKey];
    return { lat: c.lat, lng: c.lng, status: 'exact', email: matchedDriver.email, checkinDate: c.dateStr };
  }

  // ±1, ±2 dias
  for (const offset of [-1, 1, -2, 2]) {
    const altDate = new Date(txDate);
    altDate.setDate(altDate.getDate() + offset);
    const altKey = matchedKey + '|' + Utilities.formatDate(altDate, 'America/Sao_Paulo', 'yyyy-MM-dd');
    if (checkinsByKey[altKey]) {
      const c = checkinsByKey[altKey];
      return { lat: c.lat, lng: c.lng, status: 'nearby', email: matchedDriver.email, checkinDate: c.dateStr };
    }
  }

  return { lat: null, lng: null, status: 'no_checkin', email: matchedDriver.email };
}


// ================================================================
// FUNÇÕES DE LEITURA — v3 (dados já calculados na mastersheet)
// ================================================================

/**
 * Lê Hotel Mode% por país da aba DASHBOARD (HM) — hoje só existe "DASHBOARD" (o fallback).
 *
 * v5.97: acha as colunas pelo NOME no cabeçalho, não por posição. A aba mudou de layout e
 * a leitura fixa (N = "Hotel Mode%") passou a pegar "Active Drivers" do bloco do mês:
 * o relatório semanal mostrava Brasil 31 → 3.100%, México 16 → 1.600%.
 *
 * Layout atual (nov/2026):
 *   Linha 1: rótulos dos blocos + "Month" (J1) e "Year" (L1); linha 2: os valores (J2=9, L2=2026)
 *   Linha 3: cabeçalho — Country | | Active Drivers (hoje) | … | HM % | Driver SUM | Salary SUM |
 *            Credit Card Transactions | Deposits | Billable to CTS | Total Cost | Active Drivers (mês) |
 *            Total TKM | Total Driven | Efficiancy | Goal Achievement | Hotel Mode% | Monthly Floating Drivers
 *   Linhas 4…: países até a linha SUM
 *
 * "Hotel Mode%" e o "Active Drivers" mais perto à esquerda dele são do bloco "Analysis per
 * Month" (mês/ano do topo da aba, que é escolhido à mão na planilha) — não da semana.
 * Valor de Hotel Mode% fora de 0–100% vira null (mostra "—" em vez de número errado).
 */
function getHotelModeByCountry() {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = getSheetWithFallback_(ss, CONFIG.dashboardHmSheet, ['DASHBOARD', 'Dashboard', 'Dashboard (HM)']);
  if (!sheet) return [];
  const nRows = Math.min(sheet.getLastRow(), 30), nCols = Math.min(sheet.getLastColumn(), 40);
  if (nRows < 2 || nCols < 2) return [];
  return parseHotelModeByCountry_(sheet.getRange(1, 1, nRows, nCols).getValues());
}

/** Parte pura de getHotelModeByCountry (testável fora do Apps Script): grade da aba → linhas por país. */
function parseHotelModeByCountry_(grid) {
  const key = v => String(v == null ? '' : v).replace(/\s+/g, ' ').trim().toLowerCase();
  const num = v => {
    if (typeof v === 'number') return isFinite(v) ? v : null;
    const s = String(v == null ? '' : v).trim();
    if (!s) return null;
    const pct = /%$/.test(s);
    let t = s.replace(/[^\d,.\-]/g, '');
    if (t.indexOf(',') >= 0 && t.indexOf('.') >= 0) t = t.lastIndexOf(',') > t.lastIndexOf('.') ? t.replace(/\./g, '').replace(',', '.') : t.replace(/,/g, '');
    else t = t.replace(',', '.');
    const n = parseFloat(t);
    return isFinite(n) ? (pct ? n / 100 : n) : null;
  };

  // cabeçalho = 1ª linha (até a 6ª) com "Country" na coluna A e alguma coluna "Hotel Mode"
  let hr = -1;
  for (let r = 0; r < Math.min(grid.length, 6); r++) {
    if (key(grid[r][0]) === 'country' && grid[r].some(h => key(h).indexOf('hotel mode') >= 0)) { hr = r; break; }
  }
  if (hr < 0) { Logger.log('[Weekly HM] cabeçalho com "Country" + "Hotel Mode" não encontrado na aba DASHBOARD'); return []; }
  const H = grid[hr].map(key);
  const first = re => H.findIndex(h => re.test(h));
  const iHm = first(/hotel mode/);
  let iDrvMonth = -1;
  for (let j = iHm - 1; j >= 0; j--) if (H[j] === 'active drivers') { iDrvMonth = j; break; }
  const iDrvToday = first(/^active drivers$/);
  const iDrvSum = first(/^driver sum$|^total drivers$/), iSalary = first(/^salary sum$/);
  const iRamp = first(/credit card|ramp/), iCost = first(/^total (direct )?cost$/);

  // mês/ano do bloco "Analysis per Month": rótulo "Month"/"Year" acima do cabeçalho, valor embaixo ou ao lado
  const labelValue = (re, ok) => {
    for (let r = 0; r < hr; r++) for (let j = 0; j < grid[r].length; j++) {
      if (!re.test(key(grid[r][j]))) continue;
      const cand = [];
      for (let rr = r + 1; rr < hr; rr++) cand.push(grid[rr][j]);
      cand.push(grid[r][j + 1], grid[r][j + 2]);
      for (let k = 0; k < cand.length; k++) { const n = num(cand[k]); if (n != null && ok(n)) return n; }
    }
    return null;
  };
  const month = labelValue(/^month$/, n => n >= 1 && n <= 12 && n === Math.round(n));
  const year = labelValue(/^year$/, n => n >= 2020 && n <= 2100 && n === Math.round(n));

  const at = (row, j) => (j < 0 ? null : num(row[j]));
  const out = [];
  for (let r = hr + 1; r < grid.length; r++) {
    const row = grid[r];
    const country = String(row[0] == null ? '' : row[0]).trim();
    if (!country) break;
    let hm = at(row, iHm);
    if (hm != null && (hm < 0 || hm > 1.0001)) {
      Logger.log('[Weekly HM] ' + country + ': Hotel Mode% fora de 0–100% (' + hm + ') — ignorado');
      hm = null;
    }
    out.push({
      country: country,
      activeDrivers: at(row, iDrvMonth >= 0 ? iDrvMonth : iDrvToday),   // motoristas do mês (mesmo bloco do Hotel Mode%)
      activeDriversToday: at(row, iDrvToday),
      totalDrivers: at(row, iDrvSum),
      salarySum: at(row, iSalary),
      rampTransactions: at(row, iRamp),
      totalDirectCost: at(row, iCost),
      hotelModePct: hm,                                                  // fração 0–1 ou null
      month: month, year: year,
    });
    if (key(country) === 'sum') break;
  }
  return out;
}

/**
 * Lê Monthly Hotel Mode Yes/No + TKM/Efficiency por driver da aba DASHBOARD (HM).
 *
 * Estrutura esperada:
 *   Linha 11: headers da tabela por driver
 *   Linha 12+: um driver por linha, até acabar
 *
 * Colunas (0-indexed):
 *   A(0) = Driver Full Name
 *   B(1) = Country
 *   C(2) = City
 *   E(4) = Email
 *   F(5) = Situation
 *   G(6) = Type
 *   H(7) = Paid Salary
 *   I(8) = Ramp Transactions
 *   L(11) = Total Direct Cost
 *   M(12) = BREAKEVEN TKM%
 *   N(13) = Monthly Hotel Mode (Yes/No)    [antigo]
 *   -- Colunas novas adicionadas à aba DASHBOARD (HM): --
 *   N(13) = TKM                             [novo: era Monthly Hotel Mode]
 *   O(14) = KM Driven                       [novo]
 *   P(15) = Efficiency (TKM / KM Driven)    [novo]
 *   Q(16) = Mapping Days                    [novo]
 *
 * IMPORTANTE: a coluna N "Monthly Hotel Mode" mudou de posição se o colega
 * adicionou TKM/Efficiency no meio. O código tenta detectar automaticamente
 * lendo os headers na linha 11 pra achar cada coluna pelo nome.
 */
function getHotelModeByDriver() {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = getSheetWithFallback_(ss, CONFIG.dashboardHmSheet, ['DASHBOARD', 'Dashboard', 'Dashboard (HM)']);
  if (!sheet) return [];

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 12) return [];

  // Lê headers da linha 11 pra detectar posições dinamicamente
  const headers = sheet.getRange(11, 1, 1, lastCol).getValues()[0];
  const findCol = (name) => headers.findIndex(h => String(h || '').trim().toLowerCase() === name.toLowerCase());

  const nameIdx = findCol('Driver Full Name');
  const countryIdx = findCol('Country');
  const cityIdx = findCol('City');
  const emailIdx = findCol('Email');
  const situationIdx = findCol('Situation');
  const typeIdx = findCol('Type');
  const salaryIdx = findCol('Paid Salary');
  const rampIdx = findCol('Ramp Transactions');
  const costIdx = findCol('Total Direct Cost');
  const breakevenIdx = findCol('BREAKEVEN TKM%');
  // Hotel Mode pode ter vários nomes na planilha, tenta vários
  let hmMonthlyIdx = findCol('Monthly Hotel Mode');
  if (hmMonthlyIdx < 0) hmMonthlyIdx = findCol('Hotel Mode NOW');
  if (hmMonthlyIdx < 0) hmMonthlyIdx = findCol('HOTEL MODE THEN');
  if (hmMonthlyIdx < 0) hmMonthlyIdx = findCol('Hotel Mode');
  const tkmIdx = findCol('TKM');
  const kmDrivenIdx = findCol('KM Driven');
  const efficiencyIdx = findCol('Efficiency');
  const mappingDaysIdx = findCol('Mapping Days');

  // Lê da linha 12 até o fim, todas as colunas até lastCol
  const data = sheet.getRange(12, 1, lastRow - 11, lastCol).getValues();
  const drivers = [];

  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    const name = nameIdx >= 0 ? row[nameIdx] : null;
    const email = emailIdx >= 0 ? row[emailIdx] : null;
    if (!name || !email) continue;

    drivers.push({
      name: name,
      country: countryIdx >= 0 ? row[countryIdx] : '',
      city: cityIdx >= 0 ? row[cityIdx] : '',
      email: email,
      situation: situationIdx >= 0 ? row[situationIdx] : '',
      type: typeIdx >= 0 ? row[typeIdx] : '',
      paidSalary: salaryIdx >= 0 ? safeNumber(row[salaryIdx]) : 0,
      rampTransactions: rampIdx >= 0 ? safeNumber(row[rampIdx]) : 0,
      totalDirectCost: costIdx >= 0 ? safeNumber(row[costIdx]) : 0,
      breakevenTkmPct: breakevenIdx >= 0 ? safeNumber(row[breakevenIdx]) : 0,
      hotelMode: hmMonthlyIdx >= 0 ? (row[hmMonthlyIdx] || 'No') : 'No',
      // Novos campos (colunas N, O, P, Q — se existirem)
      tkm: tkmIdx >= 0 ? safeNumber(row[tkmIdx]) : null,
      kmDriven: kmDrivenIdx >= 0 ? safeNumber(row[kmDrivenIdx]) : null,
      efficiency: efficiencyIdx >= 0 ? safeNumber(row[efficiencyIdx]) : null,
      mappingDays: mappingDaysIdx >= 0 ? safeNumber(row[mappingDaysIdx]) : null,
    });
  }

  // v5.81: TKM/KM/eficiência/dias mapeados do mês corrente vêm da CTS
  // (espelho), não das colunas da aba. Sem linha da CTS no mês → fica a aba.
  try {
    const idx = buildRawCtsIndex_();
    const mk = getCurrentMonthKey_();
    drivers.forEach(function (d) {
      const m = idx[String(d.email).trim().toLowerCase()];
      const cur = m && m[mk];
      if (!cur) return;
      d.tkm = cur.tkm;
      d.kmDriven = cur.km;
      d.efficiency = cur.km > 0 ? cur.tkm / cur.km : null;
      d.mappingDays = cur.mappingDays;
    });
  } catch (e) { Logger.log('[CTS Mirror] getHotelModeByDriver: overlay falhou: ' + e); }

  return drivers;
}

/**
 * Lê CTS Goal vs Achieved mensal por país da aba CTS Goal Management.
 *
 * Colunas (0-indexed):
 *   A(0) = Period (ex: "1.2026" = Jan/2026)
 *   B(1) = Country
 *   C(2) = CTS Goal
 *   D(3) = Achived
 *   E(4) = Baseline
 *   F(5) = VID Required
 *   G(6) = Active Drivers
 *   H(7) = TKM Pending
 *   I(8) = Achived Percentage
 *   J(9) = Days Left
 *   K(10) = Average Required
 *   L(11) = Last Mapping Day Average (pode ser #DIV/0!)
 *   M(12) = Month Average
 *   N(13) = Last Mapping Day Drivers Active
 */
function getCtsGoals() {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = ss.getSheetByName(CONFIG.ctsGoalSheet);
  if (!sheet || sheet.getLastRow() <= 1) return [];

  const data = sheet.getDataRange().getValues();
  const goals = [];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const period = row[0];
    const country = row[1];
    if (!period || !country) continue;

    goals.push({
      period: String(period),
      country: country,
      ctsGoal: safeNumber(row[2]),
      achieved: safeNumber(row[3]),
      baseline: safeNumber(row[4]),
      vidRequired: safeNumber(row[5]),
      activeDrivers: safeNumber(row[6]),
      tkmPending: safeNumber(row[7]),
      achievedPct: safeNumber(row[8]),
      daysLeft: safeNumber(row[9]),
      averageRequired: safeNumber(row[10]),
      lastMappingDayAverage: safeNumber(row[11]),
      monthAverage: safeNumber(row[12]),
      lastMappingDayDriversActive: safeNumber(row[13]),
    });
  }

  return applyMirrorGoals_(goals);
}

/**
 * v5.81: meta e realizado vêm da CTS (espelho), não da CTS Goal Management:
 *   ctsGoal  ← aba Targets (Σ Overall do mês/país)
 *   achieved ← Σ TKM do KMS no mês/país
 * e o que deriva deles (pendente, %, média exigida) é recalculado. O resto
 * (baseline, VIDs, motoristas ativos, dias restantes, médias) continua da
 * aba. Mês/país que só existe na CTS entra como linha nova. Falhou → as
 * linhas da aba como estavam.
 */
function applyMirrorGoals_(goals) {
  try {
    const targets = getMirrorCtsTargets_();
    if (!Object.keys(targets).length) return goals;

    const done = {};   // 'M.YYYY|normCountry' → Σ TKM
    const idx = buildRawCtsIndex_();
    for (const em in idx) {
      for (const mo in idx[em]) {
        const k = mo + '|' + normCountry_(clientCountryName_(idx[em][mo].country));
        done[k] = (done[k] || 0) + safeNumber(idx[em][mo].tkm);
      }
    }

    // v5.82: ritmo também da CTS. As colunas Days Left/médias da CTS Goal
    // Management vinham deslocadas (Days Left = % atingido → média exigida absurda).
    const pace = mirrorGoalPace_();

    const seen = {};
    const fill = function (g, key) {
      if (key in targets) g.ctsGoal = targets[key].overall;
      if (key in done) g.achieved = done[key];
      g.tkmPending = g.ctsGoal - g.achieved;
      g.achievedPct = g.ctsGoal > 0 ? g.achieved / g.ctsGoal : 0;
      if (pace) {
        const work = (targets[key] && targets[key].workdays) || [];
        g.daysLeft = work.filter(function (d) { return d > pace.lastDate; }).length;
        const pk = pace.byKey[key];
        g.monthAverage = pk && pk.driverDays > 0 ? pk.tkm / pk.driverDays : 0;
        g.lastMappingDayDriversActive = pk ? pk.lastDayDrivers : 0;
        g.lastMappingDayAverage = pk && pk.lastDayDrivers > 0 ? pk.lastDayTkm / pk.lastDayDrivers : 0;
      }
      g.averageRequired = g.daysLeft > 0 ? Math.max(0, g.tkmPending) / g.daysLeft : 0;
      g.source = 'cts';
    };
    goals.forEach(function (g) {
      const p = String(g.period).split('.');
      if (p.length < 2) return;
      const key = parseInt(p[0], 10) + '.' + parseInt(p[1], 10) + '|' + normCountry_(clientCountryName_(g.country));
      seen[key] = true;
      fill(g, key);
    });
    // Linha nova só até o mês corrente (a Targets pode já ter meta de mês futuro,
    // que viraria o "período mais recente" com 0 feito no dashboard/email).
    const now = new Date();
    const nowNum = now.getFullYear() * 100 + now.getMonth() + 1;
    Object.keys(targets).forEach(function (key) {
      if (seen[key]) return;
      const parts = key.split('|');
      const mp = parts[0].split('.');
      if (Number(mp[1]) * 100 + Number(mp[0]) > nowNum) return;
      if (['argentina', 'brazil', 'chile', 'colombia', 'mexico', 'peru'].indexOf(parts[1]) < 0) return;
      const g = {
        period: parts[0], country: clientCountryName_(parts[1]),
        ctsGoal: 0, achieved: 0, baseline: 0, vidRequired: 0, activeDrivers: 0,
        tkmPending: 0, achievedPct: 0, daysLeft: 0, averageRequired: 0,
        lastMappingDayAverage: 0, monthAverage: 0, lastMappingDayDriversActive: 0,
      };
      fill(g, key);
      goals.push(g);
    });
  } catch (e) {
    Logger.log('[CTS Mirror] metas da CTS falharam, ficando com a CTS Goal Management: ' + e);
  }
  return goals;
}


/**
 * v5.82: ritmo por mês/país direto do KMS do espelho (null se a fonte não for o
 * espelho). lastDate = último dia da CTS inteira (país que não rodou aparece
 * atrasado). driverDays = pares motorista×dia com TKM > 0.
 */
function mirrorGoalPace_() {
  const v = getRawCtsValues_();
  if (_rawCtsSourceUsed !== 'mirror' || v.length < 2) return null;
  const h = v[0];
  const iDate = findHeader_(h, ['drive_date']), iEmail = findHeader_(h, ['email']);
  const iTkm = findHeader_(h, ['TKM']), iCountry = findHeader_(h, ['country_code', 'country']);
  if (iDate < 0 || iEmail < 0 || iTkm < 0 || iCountry < 0) return null;
  let lastDate = '';
  const dd = {};   // key → { 'email|date': tkm }
  for (let i = 1; i < v.length; i++) {
    const ymd = String(v[i][iDate] || '');
    if (ymd > lastDate) lastDate = ymd;
    const tkm = safeNumber(v[i][iTkm]);
    const em = String(v[i][iEmail] || '').trim().toLowerCase();
    if (!em || tkm <= 0) continue;
    const key = parseInt(ymd.slice(5, 7), 10) + '.' + ymd.slice(0, 4) + '|' + normCountry_(clientCountryName_(v[i][iCountry]));
    const m = dd[key] || (dd[key] = {});
    m[em + '|' + ymd] = (m[em + '|' + ymd] || 0) + tkm;
  }
  const byKey = {};
  Object.keys(dd).forEach(function (key) {
    const m = dd[key];
    const ks = Object.keys(m);
    let tkm = 0, last = '';
    ks.forEach(function (k) { tkm += m[k]; const d = k.split('|')[1]; if (d > last) last = d; });
    let lastDayTkm = 0, lastDayDrivers = 0;
    ks.forEach(function (k) { if (k.split('|')[1] === last) { lastDayTkm += m[k]; lastDayDrivers++; } });
    byKey[key] = { tkm: tkm, driverDays: ks.length, lastDayTkm: lastDayTkm, lastDayDrivers: lastDayDrivers };
  });
  return { lastDate: lastDate, byKey: byKey };
}

/**
 * Lê resumo da aba DRIVER CALENDAR.
 *
 * Estrutura:
 *   Linha 3: headers do resumo por país
 *   Linhas 4-9: 6 países (Argentina, Brazil, Chile, Colombia, México, Peru)
 *   Linha 13: headers da tabela por driver
 *   Linhas 14+: drivers com TKM, KM, idle counts
 *
 * Retorna:
 *   {
 *     month, year,
 *     countries: [{country, tkmPrice, baseline, threshold, maximum, fleet}, ...],
 *     drivers:   [{name, country, email, tkm, kmDriven, mappingDays,
 *                  idlePersonal, idleDisks, idleMech, idleTech, idleWeather,
 *                  totalIdle}, ...]
 *   }
 */
function getDriverCalendar() {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = getSheetWithFallback_(ss, CONFIG.driverCalendarSheet, ['DRIVER CALENDAR', 'Driver Calendar', 'Driver Monthly CALENDAR']);
  if (!sheet) return { countries: [], drivers: [], month: null, year: null };

  // Mês e ano do contexto (linha 2 col B, C)
  const month = safeNumber(sheet.getRange(2, 2).getValue());
  const year = safeNumber(sheet.getRange(2, 3).getValue());

  // v5.81: motoristas do mês vêm da CTS (espelho) — mesma montagem do
  // getDriverCalendarByMonth_. A tabela da aba só fica de fallback.
  try {
    if (month && year) {
      const fromCts = getDriverCalendarByMonth_(month + '.' + year);
      if (fromCts.drivers.length) return fromCts;
    }
  } catch (e) { Logger.log('[CTS Mirror] getDriverCalendar: CTS falhou, usando a aba: ' + e); }

  // Resumo por país (linhas 4-9)
  const countryData = sheet.getRange(4, 1, 6, 7).getValues();
  const countries = countryData
    .filter(row => row[0])
    .map(row => ({
      country: String(row[0]).trim(),
      tkmPrice: safeNumber(row[1]),
      baseline: safeNumber(row[2]),
      threshold: safeNumber(row[3]),
      maximum: safeNumber(row[4]),
      fleet: safeNumber(row[5]),
    }));

  // Tabela por driver (linhas 14+)
  const lastRow = sheet.getLastRow();
  if (lastRow < 14) return { countries, drivers: [], month, year };

  const driverData = sheet.getRange(14, 1, lastRow - 13, 11).getValues();
  const drivers = [];

  for (let i = 0; i < driverData.length; i++) {
    const row = driverData[i];
    if (!row[0]) continue;  // sem nome → ignora

    const idlePersonal = safeNumber(row[6]);
    const idleDisks = safeNumber(row[7]);
    const idleMech = safeNumber(row[8]);
    const idleTech = safeNumber(row[9]);
    const idleWeather = safeNumber(row[10]);

    drivers.push({
      name: String(row[0]).trim(),
      country: String(row[1] || '').trim(),
      email: String(row[2] || '').trim(),
      tkm: safeNumber(row[3]),
      kmDriven: safeNumber(row[4]),
      mappingDays: safeNumber(row[5]),
      idlePersonal: idlePersonal,
      idleDisks: idleDisks,
      idleMech: idleMech,
      idleTech: idleTech,
      idleWeather: idleWeather,
      totalIdle: idlePersonal + idleDisks + idleMech + idleTech + idleWeather,
    });
  }

  return { countries, drivers, month, year };
}


/**
 * Versão multi-mês de getDriverCalendar — agrega da aba RAW CTS DATA.
 * Permite gerar PDFs de meses passados (a aba DRIVER CALENDAR tem só o mês
 * corrente — ela é sobrescrita todo mês).
 *
 * @param {string} monthYear - formato 'M.YYYY' (ex: '4.2026' ou '11.2025')
 * @return mesma estrutura de getDriverCalendar()
 */
function getDriverCalendarByMonth_(monthYear) {
  const ctsIndex = buildRawCtsIndex_();

  // Reaproveita os meta-dados de countries da DRIVER CALENDAR (TKM Price,
  // Baseline, Threshold, Maximum, Fleet) — esses são "configuração" e não
  // mudam por mês. Vão na linhas 4-9.
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const dcSheet = getSheetWithFallback_(ss, CONFIG.driverCalendarSheet, ['DRIVER CALENDAR', 'Driver Calendar', 'Driver Monthly CALENDAR']);
  let countries = [];
  if (dcSheet) {
    const countryData = dcSheet.getRange(4, 1, 6, 7).getValues();
    countries = countryData
      .filter(row => row[0])
      .map(row => ({
        country: String(row[0]).trim(),
        tkmPrice: safeNumber(row[1]),
        baseline: safeNumber(row[2]),
        threshold: safeNumber(row[3]),
        maximum: safeNumber(row[4]),
        fleet: safeNumber(row[5]),
      }));
  }

  // Drivers: agrega RAW CTS pelo mês solicitado
  const drivers = [];
  for (const emailKey in ctsIndex) {
    const monthData = ctsIndex[emailKey][monthYear];
    if (!monthData) continue;

    const idle = monthData.idleDays;
    drivers.push({
      name: '',  // será preenchido abaixo via HR lookup
      country: monthData.country || '',
      email: emailKey,
      tkm: Math.round(monthData.tkm * 100) / 100,
      kmDriven: Math.round(monthData.km * 100) / 100,
      mappingDays: monthData.mappingDays,
      idlePersonal: idle.Personal || 0,
      idleDisks: idle.Disks || 0,
      idleMech: idle['Mech.'] || 0,
      idleTech: idle['Tech.'] || 0,
      idleWeather: idle.Weather || 0,
      totalIdle: idle.total || 0,
    });
  }

  // Preenche nomes a partir da HR DATABASE
  const hrData = getHrValues_();   // v5.98: Mastersheet RH (LATAM + NA), fallback HR da Mastersheet
  if (hrData.length) {
    const hrHeaders = hrData[0];
    const emailIdx = hrHeaders.indexOf('Corporate E-mail');
    const nameIdx = hrNameCol_(hrHeaders);
    const nameByEmail = {};
    for (let i = 1; i < hrData.length; i++) {
      const em = hrData[i][emailIdx];
      if (em) nameByEmail[String(em).toLowerCase()] = hrData[i][nameIdx];
    }
    drivers.forEach(d => {
      if (nameByEmail[d.email]) d.name = nameByEmail[d.email];
      else d.name = d.email;  // fallback: email como nome
    });
  }

  // Sort por TKM desc (mesmo padrão da função original)
  drivers.sort((a, b) => b.tkm - a.tkm);

  // Quebra month/year do formato 'M.YYYY'
  const [m, y] = monthYear.split('.').map(Number);

  return { countries, drivers, month: m, year: y };
}


/**
 * Retorna lista de meses disponíveis na RAW CTS DATA, em ordem decrescente
 * (mais recente primeiro). Usado pra popular o dropdown no PDF export.
 *
 * Retorna: ['5.2026', '4.2026', '3.2026', '2.2026', '1.2026']
 */
function getAvailableMonths_() {
  const ctsIndex = buildRawCtsIndex_();
  const months = new Set();
  for (const email in ctsIndex) {
    for (const m in ctsIndex[email]) {
      months.add(m);
    }
  }
  return Array.from(months).sort((a, b) => {
    const [ma, ya] = a.split('.').map(Number);
    const [mb, yb] = b.split('.').map(Number);
    return (yb - ya) || (mb - ma);
  });
}


/**
 * Lê resumo da aba VID CALENDAR.
 *
 * Estrutura:
 *   Linha 3: headers do resumo por país
 *   Linhas 4-9: 6 países com Fleet, Active VIDs, Non Active, Floating, QC Score
 *   Linha 13: headers da tabela por VID
 *   Linhas 14+: VIDs com Floating Car? Yes/No, Driver assigned, QC Score
 *
 * Retorna:
 *   {
 *     month, year,
 *     countries: [{country, fleet, activeVids, nonActiveVids, floatingCars,
 *                  notActivePerGoogle, avgTkm, avgKm, avgEfficiency, avgQcScore}, ...],
 *     vids:      [{vid, country, isFloating, tkm, kmDriven, efficiency,
 *                  mappingDays, currentDriver, qcScore, statusPerGoogle}, ...]
 *   }
 */
function getVidCalendar() {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = getSheetWithFallback_(ss, CONFIG.vidCalendarSheet, ['VID CALENDAR', 'VID Calendar']);
  if (!sheet) return { countries: [], vids: [], month: null, year: null };

  const month = safeNumber(sheet.getRange(2, 2).getValue());
  const year = safeNumber(sheet.getRange(2, 3).getValue());

  // Resumo por país (linhas 4-9) — esses headers ficam fixos por enquanto
  const countryData = sheet.getRange(4, 1, 6, 11).getValues();
  const countries = countryData
    .filter(row => row[0])
    .map(row => ({
      country: String(row[0]).trim(),
      fleet: safeNumber(row[1]),
      baseline: safeNumber(row[2]),
      activeVids: safeNumber(row[3]),
      nonActiveVids: safeNumber(row[4]),
      floatingCars: safeNumber(row[5]),
      notActivePerGoogle: safeNumber(row[6]),
      avgTkm: safeNumber(row[7]),
      avgKm: safeNumber(row[8]),
      avgEfficiency: safeNumber(row[9]),
      avgQcScore: safeNumber(row[10]),
    }));

  // Tabela por VID (linhas 14+) — lookup dinâmico de colunas
  // (a ordem das colunas dessa tabela MUDA — já trocaram E/F)
  const lastRow = sheet.getLastRow();
  if (lastRow < 14) return { countries, vids: [], month, year };

  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(13, 1, 1, lastCol).getValues()[0];
  const findCol = (...names) => {
    for (let i = 0; i < headers.length; i++) {
      const h = String(headers[i] || '').trim().toLowerCase();
      for (const n of names) {
        if (h === n.toLowerCase()) return i;
      }
    }
    return -1;
  };

  const idx = {
    vid: findCol('VID'),
    country: findCol('Country'),
    floating: findCol('Floating Car?', 'Floating'),
    tkm: findCol('TKM'),
    kmDriven: findCol('KM Driven', 'KM'),
    efficiency: findCol('Efficiency', 'Efficiancy'),  // ⚠ typo na planilha
    mappingDays: findCol('Mapping Days'),
    avgTkmPerDay: findCol('Average TKM Per Mapping Day', 'Avg TKM Per Day'),
    email: findCol('Current/Last Driver', 'Driver Email'),
    baselinePct: findCol('Baseline %', 'Baseline'),
    qcScore: findCol('QC Score'),
    status: findCol('Status Per Google', 'Status'),
  };

  const vidData = sheet.getRange(14, 1, lastRow - 13, lastCol).getValues();
  const safeGet = (row, i) => i >= 0 ? row[i] : null;
  const vids = [];

  for (let i = 0; i < vidData.length; i++) {
    const row = vidData[i];
    const vid = safeGet(row, idx.vid);
    if (!vid && vid !== 0) continue;

    vids.push({
      vid: vid,
      country: String(safeGet(row, idx.country) || '').trim(),
      isFloating: String(safeGet(row, idx.floating) || '').trim(),
      tkm: safeNumber(safeGet(row, idx.tkm)),
      kmDriven: safeNumber(safeGet(row, idx.kmDriven)),
      efficiency: safeNumber(safeGet(row, idx.efficiency)),
      mappingDays: safeNumber(safeGet(row, idx.mappingDays)),
      avgTkmPerDay: safeNumber(safeGet(row, idx.avgTkmPerDay)),
      currentDriver: String(safeGet(row, idx.email) || '').trim(),
      baselinePct: safeNumber(safeGet(row, idx.baselinePct)),
      qcScore: safeNumber(safeGet(row, idx.qcScore)),
      statusPerGoogle: String(safeGet(row, idx.status) || '').trim(),
    });
  }

  // v5.81: TKM/KM/eficiência/dias por VID e QC do motorista vêm da CTS
  // (espelho), no mês que a aba representa. Status per Google e Floating
  // continuam da aba (não existem na CTS).
  try {
    if (month && year) {
      const mk = month + '.' + year;
      const byVid = getRawCtsByVid_(mk);
      vids.forEach(function (v) {
        const c = byVid[String(v.vid).trim()];
        if (c) {
          v.tkm = c.tkm;
          v.kmDriven = c.km;
          v.efficiency = c.km > 0 ? c.tkm / c.km : 0;
          v.mappingDays = c.mappingDays;
          v.avgTkmPerDay = c.mappingDays > 0 ? c.tkm / c.mappingDays : 0;
        }
        const qc = v.currentDriver ? getMirrorQcScore_(v.currentDriver, mk) : null;
        if (qc !== null) v.qcScore = qc;
      });
    }
  } catch (e) { Logger.log('[CTS Mirror] getVidCalendar: overlay falhou: ' + e); }

  return { countries, vids, month, year };
}

/**
 * v5.81: agregado por VID no mês ('M.YYYY') a partir da RAW CTS (espelho):
 * { vid: { tkm, km, mappingDays } }. Dia com várias linhas (swarm+churn) conta 1x.
 */
function getRawCtsByVid_(monthKey) {
  const out = {};
  const data = getRawCtsValues_();
  if (data.length < 2) return out;
  const h = data[0];
  const ix = {
    month: findHeader_(h, ['Month']), vid: findHeader_(h, ['VID', 'vehicle_id']),
    date: findHeader_(h, ['drive_date']), status: findHeader_(h, ['Status']),
    tkm: findHeader_(h, ['TKM']), km: findHeader_(h, ['total_km', 'total_kms']),
    hours: findHeader_(h, ['Billable Hours', 'Billable CTS Hours']),
  };
  if (ix.month < 0 || ix.vid < 0) return out;
  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (String(r[ix.month] || '') !== monthKey) continue;
    const vid = String(r[ix.vid] == null ? '' : r[ix.vid]).trim();
    if (!vid) continue;
    const o = out[vid] || (out[vid] = { tkm: 0, km: 0, mappingDays: 0, _d: {} });
    const tkm = safeNumber(r[ix.tkm]);
    o.tkm += tkm;
    o.km += safeNumber(r[ix.km]);
    const dk = ix.date >= 0 ? String(r[ix.date] || ('row-' + i)) : ('row-' + i);
    if (!o._d[dk] && isCtsMappingDay_(r[ix.status], ix.hours >= 0 ? r[ix.hours] : 0, tkm)) {
      o._d[dk] = true;
      o.mappingDays++;
    }
  }
  for (const v in out) delete out[v]._d;
  return out;
}


/**
 * Converte valor numérico ou retorna 0 se for inválido (ex: #DIV/0!, null, texto).
 */
/**
 * Retorna lista agregada por dia+driver no range solicitado.
 * Pra cada linha de check-in/checkout, agrupa em uma única entrada
 * com horas trabalhadas + TKM + KM.
 *
 * Args:
 *   startDate: 'YYYY-MM-DD' (inclusive)
 *   endDate:   'YYYY-MM-DD' (inclusive)
 *
 * Retorna:
 *   [
 *     {date, driverName, driverEmail, country,
 *      checkinTime, checkoutTime, hoursWorked,
 *      tkmMapped, totalKmDriven, hasCheckin, notes},
 *     ...
 *   ]
 */
function getTimesheet(startDate, endDate) {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = ss.getSheetByName(CONFIG.checkinSheet);
  if (!sheet || sheet.getLastRow() <= 1) return [];

  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return [];

  // Parse dates pra Date objects (em SP timezone)
  const start = startDate ? new Date(startDate + 'T00:00:00-03:00') : new Date(0);
  const end = endDate ? new Date(endDate + 'T23:59:59-03:00') : new Date('9999-12-31');

  const rows = [];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const ts = row[0];                  // A: Timestamp
    const dateStr = row[1];             // B: Date
    const driverName = row[2];          // C: Driver Name
    const driverEmail = row[3];         // D: Driver Email
    const country = row[4];             // E: Country
    const notes = row[15];              // P: Notes (do check-in)

    // Colunas v5 (checkout): U=20, V=21, W=22, X=23, Y=24, Z=25, AA=26
    const checkoutTs = row[20];         // U: Checkout Timestamp
    const tkmMapped = row[23];          // X: TKM Mapped
    const totalKmDriven = row[24];      // Y: Total KM Driven
    const checkoutNotes = row[25];      // Z: Checkout Notes
    const hasCheckin = row[26];         // AA: Has Checkin

    // Filtra só linhas no range
    if (!(ts instanceof Date)) continue;
    if (ts < start || ts > end) continue;
    if (isTestCheckinTs_(ts)) continue;   // v6.06: check-in de teste não conta

    // Calcula horas trabalhadas
    let hoursWorked = '';
    let checkinTimeStr = '';
    let checkoutTimeStr = '';

    // v5.98: EUA/Canadá em horário LOCAL (fuso pela longitude da área do check-in, col K) + sigla.
    // LATAM continua em horário de Brasília, como sempre. Horas trabalhadas não dependem do fuso.
    const tzi = isNaCountry_(country) ? naTimeZone_(country, row[9], row[10]) : null;
    const hm = function (d) { return tzi ? Utilities.formatDate(d, tzi.tz, 'HH:mm') + ' ' + tzi.abbr : Utilities.formatDate(d, 'America/Sao_Paulo', 'HH:mm'); };
    if (ts instanceof Date) {
      checkinTimeStr = hm(ts);
    }
    if (checkoutTs instanceof Date) {
      checkoutTimeStr = hm(checkoutTs);
      const diffMs = checkoutTs.getTime() - ts.getTime();
      if (diffMs > 0) {
        hoursWorked = Math.round((diffMs / 3600000) * 100) / 100; // 2 casas decimais
      }
    }

    // Combina notes (check-in + checkout) se ambos existirem
    let combinedNotes = '';
    if (notes) combinedNotes += String(notes);
    if (checkoutNotes) {
      if (combinedNotes) combinedNotes += ' | ';
      combinedNotes += 'Checkout: ' + String(checkoutNotes);
    }

    rows.push({
      date: String(dateStr || ''),
      driverName: String(driverName || ''),
      driverEmail: String(driverEmail || ''),
      country: String(country || ''),
      checkinTime: checkinTimeStr,
      checkoutTime: checkoutTimeStr,
      hoursWorked: hoursWorked,
      tkmMapped: safeNumber(tkmMapped),
      totalKmDriven: safeNumber(totalKmDriven),
      hasCheckin: String(hasCheckin || 'Yes'),
      notes: combinedNotes,
    });
  }

  // Ordena por data (asc), depois por nome do driver
  rows.sort((a, b) => {
    if (a.date !== b.date) return a.date.localeCompare(b.date);
    return a.driverName.localeCompare(b.driverName);
  });

  return rows;
}


// ================================================================
// v5.79: FOLHA DE PONTO da RAW CTS — horas por motorista/dia
// ----------------------------------------------------------------
// Devolve o dado CRU de cada dia (horas de sistema ligado = mapping_hours,
// status com seta, TKM, km, VIDs). A regra de crédito (≥3h = dia cheio,
// 9h na Argentina, sábado 4h...) fica no dashboard (CTS_TS_RULE), pra dar
// pra ajustar sem reimplantar.
// Várias linhas no mesmo dia (o export manda swarm/churn separados e às
// vezes repete o VID): por VID fica o MAIOR mapping_hours do dia (não soma
// duplicata) e soma entre VIDs diferentes (troca de carro no dia).
// TKM/km somam como no buildRawCtsIndex_.
// ================================================================
const CTS_TIMESHEET_MAX_DAYS_ = 120;

function getCtsTimesheet_(startParam, endParam) {
  try {
    const isYmd = s => /^\d{4}-\d{2}-\d{2}$/.test(String(s || ''));
    const q = currentQuinzena_();
    let start = isYmd(startParam) ? String(startParam) : q.start;
    let end = isYmd(endParam) ? String(endParam) : q.end;
    if (start > end) { const tmp = start; start = end; end = tmp; }
    const spanDays = Math.round((new Date(end + 'T12:00:00Z') - new Date(start + 'T12:00:00Z')) / 86400000) + 1;
    if (spanDays > CTS_TIMESHEET_MAX_DAYS_) {
      return { success: false, error: 'período grande demais (' + spanDays + ' dias, máx ' + CTS_TIMESHEET_MAX_DAYS_ + ')' };
    }

    const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
    const data = getRawCtsValues_();   // v5.81: CTS Mirror, fallback RAW CTS DATA
    if (data.length < 2) {
      return { success: false, error: 'KMS do espelho e aba "' + CONFIG.rawCtsSheet + '" vazios' };
    }
    const h = data[0];
    const ix = {
      country: findHeader_(h, ['country', 'country_code']),
      vid:     findHeader_(h, ['VID', 'vehicle_id']),
      date:    findHeader_(h, ['drive_date']),
      email:   findHeader_(h, ['email']),
      status:  findHeader_(h, ['Status']),
      tkm:     findHeader_(h, ['TKM']),
      km:      findHeader_(h, ['total_km', 'total_kms']),
      hours:   findHeader_(h, ['mapping_hours', 'system on hours', 'mapping hours']),
    };
    if (ix.date < 0 || ix.email < 0) {
      return { success: false, error: 'RAW CTS DATA sem as colunas drive_date/email' };
    }

    // email → nome/país da HR (qualquer situação: período passado pode ter quem já saiu)
    const hrByEmail = {};
    const hd = getHrValues_();   // v5.98: Mastersheet RH (LATAM + NA), fallback HR da Mastersheet
    if (hd.length > 1) {
      const iName = findHeader_(hd[0], ['Beneficiary Full Name', 'Full Name', 'Driver Name']);
      const iEmail = findHeader_(hd[0], ['Corporate E-mail', 'Corporate Email']);
      const iCountry = findHeader_(hd[0], ['Country']);
      if (iEmail >= 0) {
        for (let i = 1; i < hd.length; i++) {
          const em = String(hd[i][iEmail] || '').trim().toLowerCase();
          if (!em) continue;
          hrByEmail[em] = {
            name: iName >= 0 ? String(hd[i][iName] || '').trim() : '',
            country: iCountry >= 0 ? String(hd[i][iCountry] || '').trim() : '',
          };
        }
      }
    }

    const round2 = n => Math.round(n * 100) / 100;
    const byDriver = {};   // email → { email, country, vids[], days: { 'yyyy-MM-dd': acc } }
    let lastDataDate = '';

    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const email = String(row[ix.email] || '').trim().toLowerCase();
      if (email.indexOf('@') < 0) continue;              // 'No driver' / vazio
      const dObj = parseRawCtsDate_(row[ix.date]);
      if (!dObj) continue;
      const day = ymd_(dObj);
      if (day > lastDataDate) lastDataDate = day;       // até onde a RAW CTS já veio (qualquer motorista)
      if (day < start || day > end) continue;

      const D = byDriver[email] || (byDriver[email] = { email: email, country: '', vids: [], days: {} });
      if (!D.country && ix.country >= 0) D.country = clientCountryName_(row[ix.country]);

      const vid = ix.vid >= 0 && row[ix.vid] != null ? String(row[ix.vid]).trim() : '';
      if (vid && D.vids.indexOf(vid) < 0) D.vids.push(vid);

      const hrs = ix.hours >= 0 ? safeNumber(row[ix.hours]) : 0;
      const tkm = ix.tkm >= 0 ? safeNumber(row[ix.tkm]) : 0;
      const km = ix.km >= 0 ? safeNumber(row[ix.km]) : 0;
      const status = ix.status >= 0 && row[ix.status] != null ? String(row[ix.status]).trim() : '';

      const x = D.days[day] || (D.days[day] = { tkm: 0, km: 0, mapped: false, statuses: [], _hByVid: {} });
      x.tkm += tkm;
      x.km += km;
      const vk = vid || '_';
      if (!(vk in x._hByVid) || hrs > x._hByVid[vk]) x._hByVid[vk] = hrs;
      if (isCtsMappingDay_(status, hrs, tkm)) x.mapped = true;
      if (status && x.statuses.indexOf(status) < 0) x.statuses.push(status);
    }

    // País canônico: 'México' e 'Mexico' na mesma RAW CTS viram um só (ganha a grafia mais frequente)
    const spell = {};
    Object.keys(byDriver).forEach(em => {
      const D = byDriver[em];
      if (!D.country && hrByEmail[em]) D.country = clientCountryName_(hrByEmail[em].country);
      const k = normCountry_(D.country);
      if (!k) return;
      if (!spell[k]) spell[k] = {};
      spell[k][D.country] = (spell[k][D.country] || 0) + 1;
    });
    const canon = {};
    Object.keys(spell).forEach(k => {
      canon[k] = Object.keys(spell[k]).sort((a, b) => (spell[k][b] - spell[k][a]) || a.localeCompare(b))[0];
    });

    const drivers = Object.keys(byDriver).map(em => {
      const D = byDriver[em];
      const hr = hrByEmail[em];
      const days = {};
      Object.keys(D.days).forEach(day => {
        const x = D.days[day];
        let hSum = 0;
        for (const vk in x._hByVid) hSum += x._hByVid[vk];
        days[day] = { h: round2(hSum), tkm: round2(x.tkm), km: round2(x.km), mapped: x.mapped, status: x.statuses.join(' / ') };
      });
      return {
        name: (hr && hr.name) || nameFromEmail_(em),
        email: em,
        country: canon[normCountry_(D.country)] || D.country || '',
        inHr: !!hr,
        vids: D.vids,
        days: days,
      };
    }).sort((a, b) => String(a.country).localeCompare(String(b.country)) || String(a.name).localeCompare(String(b.name)));

    return {
      success: true,
      version: 'v5.79',
      period: { start: start, end: end },
      lastDataDate: lastDataDate || null,
      hoursColumn: ix.hours >= 0 ? String(h[ix.hours]) : null,
      drivers: drivers,
    };
  } catch (err) {
    Logger.log('getCtsTimesheet_ erro: ' + err);
    return { success: false, error: String(err) };
  }
}


// ================================================================
// v5.53: PAYROLL derivado do CHECK-IN — motor de horas "aprovadas"
// ----------------------------------------------------------------
// Deriva as horas da quinzena direto da aba Driver Daily Check-in,
// aplicando a regra tolerante combinada com o Lucas:
//   - Dia util (seg-sex; domingo conta como dia util se houver check-in):
//       target = 9h (Argentina) / 8h (demais paises)
//         * online (checkout - check-in) >= 6h              -> dia cheio (target)
//         * check-in SEM checkout (sem como medir o online) -> dia cheio (presenca)
//         * online > 0 e < 6h                               -> conta o online real
//   - Sabado com check-in -> 4h (>=3h online) / online real (<3h)
//   - Motorista ativo SEM nenhum check-in no periodo -> 0h (fica pro override manual)
// Salario base = horasAprovadas x rate (Per Hour Salary da HR).
// Constantes ajustaveis abaixo.
// ================================================================
const PAYROLL_WEEKDAY_TARGET_DEFAULT_ = 8;              // horas/dia (maioria dos paises)
const PAYROLL_WEEKDAY_9H_COUNTRIES_ = ['argentina'];   // paises com 9h/dia
const PAYROLL_WEEKDAY_MIN_ONLINE_ = 6;                 // >=6h online = dia cheio
const PAYROLL_SATURDAY_HOURS_ = 4;                     // sabado trabalhado
const PAYROLL_SATURDAY_MIN_ONLINE_ = 3;                // >=3h online no sabado = 4h

function countryWeekdayTarget_(country) {
  const c = String(country || '').trim().toLowerCase();
  return PAYROLL_WEEKDAY_9H_COUNTRIES_.indexOf(c) >= 0 ? 9 : PAYROLL_WEEKDAY_TARGET_DEFAULT_;
}

// Situacao "pagavel": exclui inativos; ativo/offboarding/vazio entram (fail-open).
function isPayableSituation_(sit) {
  const s = String(sit || '').trim().toLowerCase();
  if (!s) return true;
  return !/inactiv|inativ/.test(s);
}

// Quinzena "corrente" a partir de uma data ref (dia <=15 -> 1-15; senao 16-fim do mes).
function currentQuinzena_(ref) {
  const tz = 'America/Sao_Paulo';
  const d = ref || new Date();
  const y = Number(Utilities.formatDate(d, tz, 'yyyy'));
  const m = Number(Utilities.formatDate(d, tz, 'MM'));   // 1-12
  const day = Number(Utilities.formatDate(d, tz, 'dd'));
  const pad = n => (n < 10 ? '0' + n : '' + n);
  const startDay = day <= 15 ? 1 : 16;
  const endDay = day <= 15 ? 15 : new Date(y, m, 0).getDate();  // dia 0 do mes seguinte = ultimo dia
  return { start: y + '-' + pad(m) + '-' + pad(startDay), end: y + '-' + pad(m) + '-' + pad(endDay) };
}

// Conta dias uteis (seg-sex) no periodo [start,end] inclusive — base da "quinzena cheia".
function countWeekdays_(start, end) {
  const s = start.split('-'), e = end.split('-');
  let d = new Date(Number(s[0]), Number(s[1]) - 1, Number(s[2]), 12, 0, 0);
  const last = new Date(Number(e[0]), Number(e[1]) - 1, Number(e[2]), 12, 0, 0);
  let n = 0;
  while (d <= last) { const w = d.getDay(); if (w >= 1 && w <= 5) n++; d.setDate(d.getDate() + 1); }
  return n;
}

function getPayrollCheckin_(startParam, endParam) {
  const tz = 'America/Sao_Paulo';
  let start = startParam, end = endParam;
  if (!start || !end) { const q = currentQuinzena_(); start = start || q.start; end = end || q.end; }
  const weekdays = countWeekdays_(start, end);   // dias uteis da quinzena (p/ quem nao tem check-in)

  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const nkey = s => String(s || '').trim().toLowerCase().replace(/\s+/g, ' ');
  const round2 = n => Math.round(n * 100) / 100;

  // ---------- 1) roster HR: nome / email / pais / rate / situacao ----------
  const hrByEmail = {}, hrByName = {}, roster = [];
  const hd = getHrValues_();   // v5.98: Mastersheet RH (LATAM + NA), fallback HR da Mastersheet
  if (hd.length > 1) {
    const H = hd[0];
    const col = (...names) => {
      for (let i = 0; i < H.length; i++) {
        const h = String(H[i] || '').trim().toLowerCase();
        for (const n of names) if (h === n.toLowerCase()) return i;
      }
      return -1;
    };
    const iName = hrNameCol_(H);
    const iEmail = col('Corporate E-mail', 'Email', 'Driver Email');
    const iCountry = col('Country');
    const iSit = col('Situation', 'Status', 'Driver Status');
    const iRate = col('Per Hour Salary (USD)', 'Per Hour Salary', 'Salary');
    const iJoin = col('First Joining Date', 'Hire Date', 'Joining Date/Renovation Date');   // v5.99: entrada (só NA usa)
    for (let i = 1; i < hd.length; i++) {
      const row = hd[i];
      const name = iName >= 0 ? String(row[iName] || '').trim() : '';
      const email = iEmail >= 0 ? String(row[iEmail] || '').trim() : '';
      if (!name && !email) continue;
      const rec = {
        name: name, email: email,
        country: iCountry >= 0 ? String(row[iCountry] || '').trim() : '',
        rate: iRate >= 0 ? safeNumber(row[iRate]) : 0,
        situation: iSit >= 0 ? String(row[iSit] || '').trim() : '',
      };
      // v5.99: América do Norte — sem valor/hora na cópia dos EUA → US$/h da HR Global; e o dia útil sem check-in só é
      // preenchido a partir da entrada do motorista (nunca antes de NA_PROGRAM_START_). LATAM e quem está sem país: igual.
      if (isNaCountry_(rec.country)) {
        if (!rec.rate) { const hgRate = hrgRateFor_(email, name); if (hgRate) { rec.rate = hgRate; rec.rateSource = 'hr-global'; } }
        rec.fillFrom = naFillFrom_(iJoin >= 0 ? row[iJoin] : '');
      }
      roster.push(rec);
      if (email) hrByEmail[email.toLowerCase()] = rec;
      if (name) hrByName[nkey(name)] = rec;
    }
  }

  // ---------- 2) horas por driver a partir do check-in/checkout ----------
  const startD = new Date(start + 'T00:00:00-03:00');
  const endD = new Date(end + 'T23:59:59-03:00');
  const byDriver = {};   // key -> { name, email, country, days: { 'yyyy-MM-dd': {dow, online} } }
  const sheet = ss.getSheetByName(CONFIG.checkinSheet);
  if (sheet && sheet.getLastRow() > 1) {
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const ts = row[0];                            // A: check-in timestamp
      if (!(ts instanceof Date)) continue;
      if (ts < startD || ts > endD) continue;
      if (isTestCheckinTs_(ts)) continue;   // v6.06: check-in de teste não conta
      const name = String(row[2] || '').trim();     // C: Driver Name
      const email = String(row[3] || '').trim();    // D: Driver Email
      const country = String(row[4] || '').trim();  // E: Country
      const checkoutTs = row[20];                    // U: checkout timestamp
      let online = null;
      if (checkoutTs instanceof Date) {
        const diff = checkoutTs.getTime() - ts.getTime();
        if (diff > 0) online = diff / 3600000;
      }
      const key = email ? 'e:' + email.toLowerCase() : (name ? 'n:' + nkey(name) : '');
      if (!key) continue;
      const dayStr = Utilities.formatDate(ts, tz, 'yyyy-MM-dd');
      const p = dayStr.split('-');
      const dow = new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]), 12, 0, 0).getDay(); // 0=Dom..6=Sab
      const drv = byDriver[key] || (byDriver[key] = { name: name, email: email, country: country, days: {} });
      if (!drv.name && name) drv.name = name;
      if (!drv.email && email) drv.email = email;
      if (!drv.country && country) drv.country = country;
      const prev = drv.days[dayStr];
      if (!prev) drv.days[dayStr] = { dow: dow, online: online };
      else if (online != null && (prev.online == null || online > prev.online)) prev.online = online;
    }
  }

  // ---------- 3) dias do periodo + calculadora por motorista (com auto-fill) ----------
  // Regra final (Lucas): TODO dia util (seg-sex) e dia cheio por padrao pra qualquer
  // ativo; o check-in so serve pra (a) somar sabado/domingo trabalhado e (b) cortar dia
  // com checkout curto (<6h online). Assim ninguem fica com hora faltando.
  const pad = n => (n < 10 ? '0' + n : '' + n);
  const periodDays = [];
  {
    const s = start.split('-'), e = end.split('-');
    let dd = new Date(Number(s[0]), Number(s[1]) - 1, Number(s[2]), 12, 0, 0);
    const last = new Date(Number(e[0]), Number(e[1]) - 1, Number(e[2]), 12, 0, 0);
    while (dd <= last) {
      periodDays.push({ dayStr: dd.getFullYear() + '-' + pad(dd.getMonth() + 1) + '-' + pad(dd.getDate()), dow: dd.getDay() });
      dd.setDate(dd.getDate() + 1);
    }
  }

  const computeDriver = (country, dayMap, autofill, fillFrom) => {   // v5.99: fillFrom = 'yyyy-MM-dd' (só NA)
    const target = countryWeekdayTarget_(country);
    let approved = 0, worked = 0, filled = 0, trimmed = 0, saturday = 0, sunday = 0;
    periodDays.forEach(pd => {
      const rec = dayMap[pd.dayStr];   // {dow, online} ou undefined
      let h = 0;
      if (pd.dow === 6) {                                             // sabado: so se trabalhou
        if (rec) { h = (rec.online == null || rec.online >= PAYROLL_SATURDAY_MIN_ONLINE_) ? PAYROLL_SATURDAY_HOURS_ : round2(rec.online); saturday++; }
      } else if (pd.dow === 0) {                                      // domingo: so se trabalhou
        if (rec) { h = (rec.online == null || rec.online >= PAYROLL_WEEKDAY_MIN_ONLINE_) ? target : round2(rec.online); sunday++; }
      } else {                                                        // seg-sex
        if (rec) {
          if (rec.online == null || rec.online >= PAYROLL_WEEKDAY_MIN_ONLINE_) { h = target; worked++; }
          else { h = round2(rec.online); trimmed++; }
        } else if (autofill && (!fillFrom || pd.dayStr >= fillFrom)) { h = target; filled++; }   // dia util sem check-in -> cheio
      }
      approved += h;
    });
    return { approved: round2(approved), breakdown: { worked: worked, filled: filled, trimmed: trimmed, saturday: saturday, sunday: sunday } };
  };
  const brkDays = b => b.worked + b.filled + b.trimmed + b.saturday + b.sunday;

  // ---------- 4) motoristas: roster ativo (auto-fill) + check-in orfao (so dias reais) ----------
  const drivers = [];
  const usedKeys = {};
  roster.forEach(r => {
    if (!isPayableSituation_(r.situation)) return;
    const kE = r.email ? 'e:' + r.email.toLowerCase() : '';
    const kN = r.name ? 'n:' + nkey(r.name) : '';
    const ci = (kE && byDriver[kE]) ? { k: kE, v: byDriver[kE] } : ((kN && byDriver[kN]) ? { k: kN, v: byDriver[kN] } : null);
    if (ci) usedKeys[ci.k] = true;
    const c = computeDriver(r.country, ci ? ci.v.days : {}, true, r.fillFrom);
    const o = {
      name: r.name, email: r.email, country: r.country, rate: r.rate, situation: r.situation,
      approvedHours: c.approved, daysWorked: brkDays(c.breakdown), basePay: round2(c.approved * r.rate),
      breakdown: c.breakdown, inHr: true, hasCheckin: !!ci, autofilled: c.breakdown.filled > 0,
    };
    if (r.rateSource) o.rateSource = r.rateSource;   // v5.99: 'hr-global'
    if (r.fillFrom) o.autofillFrom = r.fillFrom;     // v5.99: NA — dia útil sem check-in só a partir daqui
    drivers.push(o);
  });
  // check-in de gente fora do roster ativo (nao-HR ou inativo) -> conta so os dias registrados
  Object.keys(byDriver).forEach(key => {
    if (usedKeys[key]) return;
    const d = byDriver[key];
    const hr = (d.email && hrByEmail[d.email.toLowerCase()]) || (d.name && hrByName[nkey(d.name)]) || null;
    const country = (hr && hr.country) || d.country || '';
    const rate = hr ? hr.rate : 0;
    const c = computeDriver(country, d.days, false);
    const o = {
      name: (hr && hr.name) || d.name || '', email: d.email || (hr && hr.email) || '',
      country: country, rate: rate, situation: hr ? hr.situation : '',
      approvedHours: c.approved, daysWorked: brkDays(c.breakdown), basePay: round2(c.approved * rate),
      breakdown: c.breakdown, inHr: !!hr, hasCheckin: true, notRosterActive: true,
    };
    if (hr && hr.rateSource) o.rateSource = hr.rateSource;   // v5.99
    drivers.push(o);
  });

  drivers.sort((a, b) => (a.country || '').localeCompare(b.country || '') || (a.name || '').localeCompare(b.name || ''));

  // ---------- 5) camada de confirmacao: horas da aba "Timesheet" da MASTERSHEET ----------
  const tsMap = getTimesheetTabHours_();
  drivers.forEach(d => {
    const th = (d.email && tsMap.byEmail[d.email.toLowerCase()] != null) ? tsMap.byEmail[d.email.toLowerCase()]
             : ((d.name && tsMap.byName[nkey(d.name)] != null) ? tsMap.byName[nkey(d.name)] : null);
    d.timesheetHours = th;                                    // horas da aba Timesheet (2a fonte)
    d.timesheetDiff = (th != null) ? round2(d.approvedHours - th) : null;
  });

  return {
    success: true,
    version: 'v5.55',
    period: { start: start, end: end, weekdays: weekdays },
    rule: {
      autofillWeekdays: true, weekday9hCountries: PAYROLL_WEEKDAY_9H_COUNTRIES_,
      weekdayDefault: PAYROLL_WEEKDAY_TARGET_DEFAULT_, weekdayMinOnline: PAYROLL_WEEKDAY_MIN_ONLINE_,
      saturdayHours: PAYROLL_SATURDAY_HOURS_,
    },
    drivers: drivers,
  };
}

const ACE_SPREADSHEET_ID_ = '1tGQ9h2oSo7JMYKBtfHJqxhKgqSS-N5Lgg88s_RYebZM';

// Camada de confirmacao: horas quinzenais por driver lidas da aba "Timesheet" da MASTERSHEET.
// Reaproveita getTimesheetTab_ (headers+rows) e replica o auto-discovery do timesheet.html:
// soma as 2 ultimas colunas "Final Hours" (semana atual + anterior).
function getTimesheetTabHours_() {
  const out = { byEmail: {}, byName: {} };
  let t;
  try { t = getTimesheetTab_(); } catch (err) { return out; }
  if (!t || !t.success || !t.headers) return out;
  const headers = t.headers.map(h => String(h || '').toLowerCase().trim());
  const finalIdx = [];
  headers.forEach((h, i) => { if (h === 'final hours') finalIdx.push(i); });
  const findFirst = (...ps) => { for (const p of ps) { for (let i = 0; i < headers.length; i++) if (headers[i].indexOf(p) >= 0) return i; } return -1; };
  const iName = findFirst('worker full name', 'beneficiary', 'full name', 'driver name', 'nome');
  const iEmail = findFirst('corporate e-mail', 'corporate email', 'email', 'e-mail');
  const nkey = s => String(s || '').trim().toLowerCase().replace(/\s+/g, ' ');
  const num = v => {
    if (typeof v === 'number') return v;
    let s = String(v || '').trim().replace(/[^0-9.,\-]/g, '');
    if (s.indexOf(',') >= 0 && s.indexOf('.') >= 0) { s = (s.lastIndexOf(',') > s.lastIndexOf('.')) ? s.replace(/\./g, '').replace(',', '.') : s.replace(/,/g, ''); }
    else if (s.indexOf(',') >= 0) s = s.replace(',', '.');
    const n = parseFloat(s); return isNaN(n) ? 0 : n;
  };
  (t.rows || []).forEach(r => {
    const name = iName >= 0 ? String(r[iName] || '').trim() : '';
    const email = iEmail >= 0 ? String(r[iEmail] || '').trim() : '';
    if (!name && !email) return;
    let hq = 0;
    if (finalIdx.length >= 3) hq = num(r[finalIdx[1]]) + num(r[finalIdx[2]]);
    else if (finalIdx.length) hq = num(r[finalIdx[finalIdx.length - 1]]);
    if (email) out.byEmail[email.toLowerCase()] = hq;
    if (name) out.byName[nkey(name)] = hq;
  });
  return out;
}

// ================================================================
// v5.55: WRITER da ACE — escreve as horas calculadas na coluna "Hrs Worked"
// da aba REAL da quinzena na planilha "LATAM Timesheet ACE" (id acima),
// casando cada pessoa por NOME (os emails da ACE sao do lado CTS != check-in).
// Escreve SO a coluna de totais "Hrs Worked" das linhas que casam — nao toca
// no resto da aba nem nas colunas diarias.
// GET ?action=writeAceHours&tab=<nome exato da aba>&start=&end=&confirm=1
//   - sem &tab   -> devolve a lista de abas da ACE pra voce escolher
//   - sem confirm=1 -> DRY-RUN (mostra o que gravaria, NAO grava)
// ================================================================
function writeAceHours_(tabName, startParam, endParam, confirm) {
  const res = getPayrollCheckin_(startParam, endParam);
  if (!res.success) return res;

  let ace;
  try { ace = SpreadsheetApp.openById(ACE_SPREADSHEET_ID_); }
  catch (err) { return { success: false, error: 'Sem acesso de edicao a ACE (' + ACE_SPREADSHEET_ID_ + '): ' + err }; }

  const tabs = ace.getSheets().map(s => s.getName());
  if (!tabName) return { success: false, needTab: true, error: 'Passe &tab=<nome exato da aba da quinzena>.', tabs: tabs };
  const sh = ace.getSheetByName(tabName);
  if (!sh) return { success: false, error: 'Aba nao encontrada: "' + tabName + '"', tabs: tabs };

  const values = sh.getDataRange().getValues();
  const nkey = s => String(s || '').trim().toLowerCase().replace(/\s+/g, ' ');
  const isWorked = h => { const x = h.replace(/[\s.]/g, ''); return x === 'hrsworked' || x === 'hoursworked'; };

  // acha o cabecalho do bloco de totais: linha com "Name/Beneficiary" + "Hrs Worked" (1a ocorrencia = totais)
  let hdrRow = -1, nameCol = -1, workedCol = -1;
  for (let i = 0; i < Math.min(values.length, 40); i++) {
    const rowL = values[i].map(c => String(c || '').trim().toLowerCase());
    const nc = rowL.findIndex(h => h === 'name' || h === 'nome' || h === 'full name' || h === 'driver name' || h.indexOf('beneficiary') >= 0);
    let wc = -1;
    for (let j = 0; j < rowL.length; j++) { if (isWorked(rowL[j])) { wc = j; break; } }
    if (nc >= 0 && wc >= 0) { hdrRow = i; nameCol = nc; workedCol = wc; break; }
  }
  if (hdrRow < 0) return { success: false, error: 'Nao achei cabecalho com "Name" + "Hrs Worked" na aba "' + tabName + '" (primeiras 40 linhas).', tabs: tabs };

  // v5.99: América do Norte (EUA/Canadá) NUNCA vai pra ACE (a folha da ACE é LATAM). Quem está SEM país continua.
  const skippedNa = res.drivers.filter(d => isNaCountry_(d.country)).map(d => ({ name: d.name, country: d.country, computed: d.approvedHours }));
  const aceDrivers = res.drivers.filter(d => !isNaCountry_(d.country));
  const byName = {};
  aceDrivers.forEach(d => { if (d.name) byName[nkey(d.name)] = d; });

  const plan = [];
  const usedNames = {};
  for (let i = hdrRow + 1; i < values.length; i++) {
    const nm = String(values[i][nameCol] || '').trim();
    if (!nm) continue;
    const d = byName[nkey(nm)];
    if (!d) { plan.push({ row: i + 1, name: nm, matched: false }); continue; }
    usedNames[nkey(nm)] = true;
    plan.push({ row: i + 1, name: nm, matched: true, oldVal: values[i][workedCol], newVal: d.approvedHours, timesheetHours: d.timesheetHours });
  }
  const matches = plan.filter(p => p.matched);
  const computedNotInTab = aceDrivers.filter(d => d.name && !usedNames[nkey(d.name)]).map(d => ({ name: d.name, country: d.country, computed: d.approvedHours }));

  let written = 0;
  const doWrite = String(confirm) === '1';
  if (doWrite) { matches.forEach(p => { sh.getRange(p.row, workedCol + 1).setValue(p.newVal); written++; }); }

  return {
    success: true, version: 'v5.55', dryRun: !doWrite,
    tab: tabName, period: res.period,
    headerRow: hdrRow + 1, nameCol: nameCol + 1, hrsWorkedCol: workedCol + 1,
    matched: matches.length, written: written,
    unmatchedInTab: plan.filter(p => !p.matched).map(p => p.name),
    computedNotInTab: computedNotInTab,
    skippedNa: skippedNa,   // v5.99: EUA/Canadá — calculados, mas fora da ACE (a página explica)
    preview: matches.slice(0, 12).map(p => ({ name: p.name, de: p.oldVal, para: p.newVal, timesheet: p.timesheetHours })),
  };
}

// ================================================================
// v5.83: horas da ARGENTINA na ACE, sozinhas, a partir da CTS (espelho).
// Mesma regra que o time aplica à mão nas abas da quinzena:
//   seg–sex  = 9h (paga cheio, mesmo sem CTS — feriado inclusive)
//   sábado   = 4h se a CTS tem >= 3h de mapping_hours no dia, senão 0
//              (só depois que a CTS chegou naquele dia; antes fica vazio)
//   domingo  = 0
// Grava "Hrs Worked" e "Hrs Approved" de cada dia (as colunas diárias). Os
// totais (D/E/J) são fórmula da própria aba e recalculam sozinhos.
// SÓ PREENCHE CÉLULA VAZIA: qualquer número que o time já digitou (inclusive
// 0 de falta) é respeitado. Pode rodar quantas vezes quiser.
// Abas: as de quinzena (linha 1 = datas, linha 2 = "Hrs Worked" a partir de K)
// que terminaram há no máximo ACE_AR_LOOKBACK_DAYS_ dias.
//   GET ?action=fillAceArgentina[&tab=<aba>]  → prévia (NUNCA grava)
//   fillAceArgentinaNow()                       → grava (Executar no editor)
//   installAceArgentinaTrigger()                → grava todo dia às 8h
// ================================================================
const ACE_AR_COUNTRY_ = 'argentina';
const ACE_AR_WEEKDAY_HOURS_ = 9;
const ACE_AR_SATURDAY_HOURS_ = 4;
const ACE_AR_SATURDAY_MIN_CTS_ = 3;
const ACE_AR_LOOKBACK_DAYS_ = 7;

function fillAceArgentina_(tabName, confirm) {
  const doWrite = confirm === true;
  let ace;
  try { ace = SpreadsheetApp.openById(ACE_SPREADSHEET_ID_); }
  catch (err) { return { success: false, error: 'Sem acesso à ACE: ' + err }; }
  const tz = ace.getSpreadsheetTimeZone() || 'America/Sao_Paulo';
  const fmt = d => Utilities.formatDate(d, tz, 'yyyy-MM-dd');
  const today = fmt(new Date());
  const cutoff = fmt(new Date(Date.now() - ACE_AR_LOOKBACK_DAYS_ * 86400000));

  // ---- abas de quinzena: linha 1 com datas, linha 2 com o trio diário ----
  const tabs = [];
  ace.getSheets().forEach(sh => {
    const name = sh.getName();
    if (tabName ? name !== tabName : /^(cts|ace |sheet|copy|hrs )/i.test(name)) return;
    if (sh.getLastColumn() < 14) return;
    const head = sh.getRange(1, 1, 2, sh.getLastColumn()).getValues();
    const days = [];
    for (let c = 0; c < head[0].length; c++) {
      const v = head[0][c];
      if (Object.prototype.toString.call(v) !== '[object Date]' || isNaN(v.getTime())) continue;
      if (String(head[1][c]).trim().toLowerCase() !== 'hrs worked') continue;
      if (String(head[1][c + 1]).trim().toLowerCase() !== 'hrs approved') continue;
      days.push({ date: fmt(v), col: c });   // col = Hrs Worked (0-based); +1 = Approved
    }
    if (!days.length) return;
    const first = days[0].date, last = days[days.length - 1].date;
    if (!tabName && (last < cutoff || first > today)) return;
    tabs.push({ sheet: sh, name: name, first: first, last: last, days: days, header: head[1] });
  });
  if (!tabs.length) {
    return { success: false, error: tabName ? 'Aba "' + tabName + '" não tem o layout da quinzena (datas na linha 1 + Hrs Worked/Hrs Approved na linha 2)'
                                            : 'Nenhuma aba de quinzena aberta (terminada há ≤ ' + ACE_AR_LOOKBACK_DAYS_ + ' dias)' };
  }

  const start = tabs.reduce((a, t) => t.first < a ? t.first : a, '9999');
  const end = tabs.reduce((a, t) => t.last > a ? t.last : a, '0000');
  const cts = getCtsTimesheet_(start, end);
  if (!cts.success) return { success: false, error: 'CTS: ' + cts.error };
  const lastData = cts.lastDataDate || '';
  const ctsByEmail = {};
  (cts.drivers || []).forEach(d => { if (d.email) ctsByEmail[String(d.email).toLowerCase()] = d; });

  const report = tabs.map(t => {
    const sh = t.sheet;
    const hdr = t.header.map(h => String(h || '').trim().toLowerCase());
    const iCountry = hdr.indexOf('country'), iEmail = hdr.indexOf('email'), iName = hdr.indexOf('name');
    if (iCountry < 0 || iEmail < 0) return { tab: t.name, error: 'sem colunas Country/Email na linha 2' };
    const values = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
    const isBlank = v => v === '' || v === null;
    const byValue = {};   // valor → ['K3', 'L3', ...]
    const drivers = [];
    for (let r = 2; r < values.length; r++) {
      if (normCountry_(values[r][iCountry]) !== ACE_AR_COUNTRY_) continue;
      const email = String(values[r][iEmail] || '').trim().toLowerCase();
      if (email.indexOf('@') < 0) continue;   // tabela-resumo do rodapé ("6 | Argentina | total")
      const c = ctsByEmail[email];
      const fills = [];
      t.days.forEach(d => {
        const dow = new Date(d.date + 'T12:00:00Z').getUTCDay();
        let h;
        if (dow === 0) h = 0;
        else if (dow === 6) {
          if (!lastData || d.date > lastData) return;   // CTS ainda não chegou nesse sábado
          const day = c && c.days && c.days[d.date];
          h = day && day.h >= ACE_AR_SATURDAY_MIN_CTS_ ? ACE_AR_SATURDAY_HOURS_ : 0;
        } else h = ACE_AR_WEEKDAY_HOURS_;
        let any = false;
        [d.col, d.col + 1].forEach(col => {
          if (!isBlank(values[r][col])) return;   // já tem número: respeita
          (byValue[h] = byValue[h] || []).push(sh.getRange(r + 1, col + 1).getA1Notation());
          any = true;
        });
        if (any) fills.push(d.date.slice(5) + '=' + h);
      });
      drivers.push({
        row: r + 1, name: String(values[r][iName >= 0 ? iName : 0] || ''), email: email,
        inCts: !!c, ctsDays: c ? Object.keys(c.days || {}).length : 0,
        toFill: fills.length, fills: fills,
      });
    }
    let cells = 0, written = 0;
    Object.keys(byValue).forEach(v => {
      const list = byValue[v];
      cells += list.length;
      if (!doWrite) return;
      for (let i = 0; i < list.length; i += 200) sh.getRangeList(list.slice(i, i + 200)).setValue(Number(v));
      written += list.length;
    });
    return { tab: t.name, first: t.first, last: t.last, drivers: drivers, cellsToFill: cells, written: written };
  });

  Logger.log('[ACE AR] ' + (doWrite ? 'gravou' : 'prévia') + ': ' +
    report.map(t => t.tab + ' ' + (t.error || ((doWrite ? t.written : t.cellsToFill) + ' células'))).join(' | '));
  return { success: true, version: 'v5.83', dryRun: !doWrite, ctsDataThrough: lastData, tabs: report };
}

/** Executar no editor (ou pelo gatilho): grava de verdade. */
function fillAceArgentinaNow() {
  const res = fillAceArgentina_('', true);
  Logger.log(JSON.stringify(res, null, 1));
  return res;
}

/** Instala o gatilho diário (8h). Rodar UMA vez no editor. */
function installAceArgentinaTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'fillAceArgentinaNow')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('fillAceArgentinaNow').timeBased().everyDays(1).atHour(8).create();
  Logger.log('[ACE AR] gatilho diário (8h) instalado');
}

// ================================================================
// v6.12: CONFIRMAÇÕES → ACE. As horas que o motorista confirmou no confirmar-horas.html
// (aba Work Confirmations, envio mais recente de cada um) vão pros dias da aba da quinzena
// na LATAM Timesheet ACE: Hrs Worked = Hrs Approved = horas declaradas (não trabalhou = 0).
// "Final" NÃO é tocado (o time preenche depois). SOBRESCREVE o que tiver lá (autofill da CTS,
// digitação antiga): a confirmação do motorista manda. Célula com fórmula é pulada (e listada).
// Casa a linha por e-mail (col Email da ACE = e-mail Xpense); senão pelo e-mail sem o número
// antes do @ (fulano.silva1@ → fulano.silva@); senão pelo nome sem acento.
// Prévia (não grava): GET ?action=fillAceFromConfirmations[&country=argentina][&start=&end=][&tab=]
// Gravar: fillAceArgentinaConfirmedNow() no editor (última quinzena fechada, Argentina).
// ================================================================
const WORK_CONFIRM_ANCHOR_ = '2026-11-07';   // = PERIOD_ANCHOR do confirmar-horas.html
const WORK_CONFIRM_DAYS_ = 14;               // = PERIOD_DAYS

/** Última quinzena do confirmar-horas que já fechou (fim < hoje em SP) — a mesma que a página abre. */
function lastClosedWorkPeriod_() {
  const today = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyy-MM-dd');
  const add = (ymd, n) => { const d = new Date(ymd + 'T12:00:00Z'); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); };
  let s = WORK_CONFIRM_ANCHOR_, best = null;
  while (add(s, WORK_CONFIRM_DAYS_ - 1) < today) {
    best = { start: s, end: add(s, WORK_CONFIRM_DAYS_ - 1) };
    s = add(s, WORK_CONFIRM_DAYS_);
  }
  return best || { start: WORK_CONFIRM_ANCHOR_, end: add(WORK_CONFIRM_ANCHOR_, WORK_CONFIRM_DAYS_ - 1) };
}

/** opts: { country='argentina', start, end (yyyy-mm-dd; padrão = última quinzena fechada), tab, confirm } */
function fillAceFromConfirmations_(opts) {
  opts = opts || {};
  const doWrite = opts.confirm === true;
  const country = normCountry_(opts.country || 'argentina');
  const per = (opts.start && opts.end) ? { start: fmtScopeDate_(opts.start), end: fmtScopeDate_(opts.end) } : lastClosedWorkPeriod_();
  if (!per.start || !per.end || per.start > per.end) return { success: false, error: 'período inválido' };
  const periodDays = [];
  for (let d = new Date(per.start + 'T12:00:00Z'); d.toISOString().slice(0, 10) <= per.end; d.setUTCDate(d.getUTCDate() + 1)) {
    periodDays.push(d.toISOString().slice(0, 10));
  }

  const wc = getWorkConfirmations_(per.start, per.end, '');
  if (!wc || !wc.success) return { success: false, error: 'Work Confirmations: ' + (wc && wc.error) };
  const subs = (wc.submissions || []).filter(s => normCountry_(s.country) === country);

  let ace;
  try { ace = SpreadsheetApp.openById(ACE_SPREADSHEET_ID_); }
  catch (err) { return { success: false, error: 'Sem acesso à ACE: ' + err }; }
  const tz = ace.getSpreadsheetTimeZone() || 'America/Sao_Paulo';
  const fmt = d => Utilities.formatDate(d, tz, 'yyyy-MM-dd');

  // ---- aba da quinzena: a que tem TODOS os dias do período (linha 1 = datas, linha 2 = trio) ----
  const readTab = sh => {
    if (sh.getLastColumn() < 14) return null;
    const head = sh.getRange(1, 1, 2, sh.getLastColumn()).getValues();
    const days = {};
    for (let c = 0; c < head[0].length; c++) {
      const v = head[0][c];
      if (Object.prototype.toString.call(v) !== '[object Date]' || isNaN(v.getTime())) continue;
      if (String(head[1][c]).trim().toLowerCase() !== 'hrs worked') continue;
      if (String(head[1][c + 1]).trim().toLowerCase() !== 'hrs approved') continue;
      days[fmt(v)] = c;   // col (0-based) do Hrs Worked; +1 = Hrs Approved; +2 = Final (não mexe)
    }
    if (!periodDays.every(d => Object.prototype.hasOwnProperty.call(days, d))) return null;
    return { sheet: sh, name: sh.getName(), days: days, header: head[1] };
  };
  const findTab = list => { for (let i = 0; i < list.length; i++) { const t = readTab(list[i]); if (t) return t; } return null; };
  const sheets = ace.getSheets();
  let tab;
  if (opts.tab) tab = findTab(sheets.filter(sh => sh.getName() === opts.tab));
  else {
    // atalho: abas com o mês no nome ("Nov 21 - Dec 04") primeiro; senão varre todas
    const MON = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
    const m1 = MON[+per.start.slice(5, 7) - 1], m2 = MON[+per.end.slice(5, 7) - 1];
    const skip = sh => /^(cts|ace |sheet|copy|hrs )/i.test(sh.getName());
    const likely = sheets.filter(sh => { const n = sh.getName().toLowerCase(); return !skip(sh) && (n.indexOf(m1) >= 0 || n.indexOf(m2) >= 0); });
    tab = findTab(likely) || findTab(sheets.filter(sh => !skip(sh) && likely.indexOf(sh) < 0));
  }
  if (!tab) {
    return { success: false, error: opts.tab ? 'A aba "' + opts.tab + '" não tem todos os dias de ' + per.start + ' a ' + per.end
                                            : 'Nenhuma aba da ACE tem todos os dias de ' + per.start + ' a ' + per.end };
  }

  const sh = tab.sheet;
  const hdr = tab.header.map(h => String(h || '').trim().toLowerCase());
  const iCountry = hdr.indexOf('country'), iEmail = hdr.indexOf('email'), iName = hdr.indexOf('name');
  if (iEmail < 0 && iName < 0) return { success: false, error: 'Aba "' + tab.name + '" sem colunas Email/Name na linha 2' };
  const rng = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn());
  const values = rng.getValues(), formulas = rng.getFormulas();

  const emKey = e => String(e || '').trim().toLowerCase();
  const emLoose = e => emKey(e).replace(/\d+@/, '@');
  const idx = { email: {}, loose: {}, name: {} };
  const countryRows = [];
  for (let r = 2; r < values.length; r++) {
    const em = iEmail >= 0 ? emKey(values[r][iEmail]) : '';
    const nk = iName >= 0 ? nameKey_(values[r][iName]) : '';
    if (iEmail >= 0 && em.indexOf('@') < 0) continue;   // tabela-resumo do rodapé ("6 | Argentina | total")
    if (em && !(em in idx.email)) idx.email[em] = r;
    if (em && !(emLoose(em) in idx.loose)) idx.loose[emLoose(em)] = r;
    if (nk && !(nk in idx.name)) idx.name[nk] = r;
    if (iCountry >= 0 && normCountry_(values[r][iCountry]) === country) countryRows.push(r);
  }

  const colA1 = c => { let s = ''; for (c = c + 1; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + (c - 1) % 26) + s; return s; };
  const show = v => (v === '' || v === null) ? '∅' : (typeof v === 'number' ? Math.round(v * 100) / 100 : String(v));
  const byValue = {};   // horas → ['K3', 'L3', ...]
  const drivers = [], unmatched = [], usedRows = {};
  subs.forEach(s => {
    let r = idx.email[emKey(s.email)], by = 'email';
    if (r == null) { r = idx.loose[emLoose(s.email)]; by = 'email~'; }
    if (r == null) { r = idx.name[nameKey_(s.name)]; by = 'nome'; }
    if (r == null) { unmatched.push({ name: s.name, email: s.email }); return; }
    usedRows[r] = true;
    const changes = [], formulaSkips = [];
    let same = 0, total = 0;
    s.days.forEach(d => {
      const col = tab.days[d.date];
      if (col == null) return;
      const h = d.worked ? Math.round((Number(d.hours) || 0) * 100) / 100 : 0;
      total += h;
      const oldW = values[r][col], oldA = values[r][col + 1];
      let changed = false;
      [col, col + 1].forEach(c => {
        if (formulas[r][c]) { formulaSkips.push(colA1(c) + (r + 1)); return; }
        const old = values[r][c];
        if (old !== '' && old !== null && Number(old) === h) return;
        (byValue[h] = byValue[h] || []).push(colA1(c) + (r + 1));
        changed = true;
      });
      if (changed) changes.push(d.date.slice(5) + ' ' + show(oldW) + '/' + show(oldA) + '→' + h + (d.worked ? '' : ' (' + (d.reason || 'não trabalhou') + ')'));
      else same++;
    });
    drivers.push({
      row: r + 1, name: String(values[r][iName >= 0 ? iName : 0] || s.name), matchedBy: by,
      aceCountry: iCountry >= 0 ? String(values[r][iCountry] || '') : '',
      submittedAt: s.submittedAt, versions: s.versions || 1, totalHours: Math.round(total * 100) / 100,
      unchangedDays: same, changes: changes, formulaSkips: formulaSkips,
    });
  });
  const noSubmission = countryRows.filter(r => !usedRows[r]).map(r => ({
    row: r + 1, name: String(values[r][iName >= 0 ? iName : 0] || ''), email: iEmail >= 0 ? String(values[r][iEmail] || '') : '',
  }));

  let cells = 0, written = 0;
  Object.keys(byValue).forEach(v => {
    const list = byValue[v];
    cells += list.length;
    if (!doWrite) return;
    for (let i = 0; i < list.length; i += 200) sh.getRangeList(list.slice(i, i + 200)).setValue(Number(v));
    written += list.length;
  });
  if (doWrite && written) SpreadsheetApp.flush();

  Logger.log('[ACE confirm] ' + (doWrite ? 'gravou ' + written : 'prévia: ' + cells) + ' células · aba "' + tab.name + '" · ' +
    drivers.length + ' motorista(s) · sem envio: ' + noSubmission.length + ' · sem linha na ACE: ' + unmatched.length);
  return {
    success: true, version: 'v6.12', dryRun: !doWrite, country: country, period: per, tab: tab.name,
    cellsToWrite: cells, written: written, drivers: drivers, unmatched: unmatched, noSubmission: noSubmission,
  };
}

/** ▶ Rodar no editor: grava na ACE as horas confirmadas da Argentina (última quinzena fechada). */
function fillAceArgentinaConfirmedNow() {
  const res = fillAceFromConfirmations_({ country: 'argentina', confirm: true });
  Logger.log(JSON.stringify(res, null, 1));
  return res;
}

// v5.56: WRITER manual — grava horas JA DECIDIDAS na pagina payroll (apos revisao/edicao
// dos outliers) na coluna "Hrs Worked" da aba da ACE. POST { tab, rows:[{name,hours}], confirm }.
// Casa por NOME; sem confirm=1 = DRY-RUN. So super admin (checado no doPost).
function writeAceHoursManual_(data) {
  const tabName = data.tab;
  const rows = Array.isArray(data.rows) ? data.rows : [];
  const doWrite = String(data.confirm) === '1';
  if (!tabName) return { success: false, error: 'Parametro "tab" obrigatorio.' };
  if (!rows.length) return { success: false, error: 'Nenhuma linha para gravar.' };

  let ace;
  try { ace = SpreadsheetApp.openById(ACE_SPREADSHEET_ID_); }
  catch (err) { return { success: false, error: 'Sem acesso de edicao a ACE: ' + err }; }
  const sh = ace.getSheetByName(tabName);
  if (!sh) return { success: false, error: 'Aba nao encontrada: "' + tabName + '"', tabs: ace.getSheets().map(s => s.getName()) };

  const values = sh.getDataRange().getValues();
  const nkey = s => String(s || '').trim().toLowerCase().replace(/\s+/g, ' ');
  const isWorked = h => { const x = h.replace(/[\s.]/g, ''); return x === 'hrsworked' || x === 'hoursworked'; };
  let hdrRow = -1, nameCol = -1, workedCol = -1;
  for (let i = 0; i < Math.min(values.length, 40); i++) {
    const rowL = values[i].map(c => String(c || '').trim().toLowerCase());
    const nc = rowL.findIndex(h => h === 'name' || h === 'nome' || h === 'full name' || h === 'driver name' || h.indexOf('beneficiary') >= 0);
    let wc = -1;
    for (let j = 0; j < rowL.length; j++) { if (isWorked(rowL[j])) { wc = j; break; } }
    if (nc >= 0 && wc >= 0) { hdrRow = i; nameCol = nc; workedCol = wc; break; }
  }
  if (hdrRow < 0) return { success: false, error: 'Cabecalho "Name" + "Hrs Worked" nao achado na aba "' + tabName + '".' };

  // v5.57: colunas Reimbursment / Deduction do bloco de totais (mesma linha de cabecalho)
  const hdr = values[hdrRow].map(c => String(c || '').trim().toLowerCase());
  let reimbCol = -1, dedCol = -1;
  for (let j = 0; j < hdr.length; j++) {
    if (reimbCol < 0 && /reimburs/.test(hdr[j])) reimbCol = j;   // "Reimbursment"/"Reimbursement"
    if (dedCol < 0 && /deduc/.test(hdr[j])) dedCol = j;          // "Deduction"/"Deduccion"
  }

  const byName = {};
  const skippedNa = [];   // v5.99: linha com country EUA/Canadá nunca vai pra ACE (a página também filtra)
  rows.forEach(r => {
    if (r && r.name != null && isNaCountry_(r.country)) { skippedNa.push(String(r.name)); return; }
    if (r && r.name != null) byName[nkey(r.name)] = { hours: Number(r.hours) || 0, reimb: Number(r.reimb) || 0, ded: Number(r.ded) || 0 };
  });

  const plan = [];
  const used = {};
  for (let i = hdrRow + 1; i < values.length; i++) {
    const nm = String(values[i][nameCol] || '').trim();
    if (!nm) continue;
    const k = nkey(nm);
    if (Object.prototype.hasOwnProperty.call(byName, k)) {
      const rr = byName[k]; used[k] = true;
      plan.push({ row: i + 1, name: nm, oldVal: values[i][workedCol], hours: rr.hours, reimb: rr.reimb, ded: rr.ded });
    }
  }
  // Grava horas sempre; reembolso/desconto SO quando ha valor no nosso sistema (nao zera
  // a coluna de quem nao tem, pra nao apagar o que o time ja pos a mao na ACE).
  let written = 0, reimbWritten = 0, dedWritten = 0;
  if (doWrite) {
    plan.forEach(p => {
      sh.getRange(p.row, workedCol + 1).setValue(p.hours); written++;
      if (reimbCol >= 0 && p.reimb) { sh.getRange(p.row, reimbCol + 1).setValue(p.reimb); reimbWritten++; }
      if (dedCol >= 0 && p.ded) { sh.getRange(p.row, dedCol + 1).setValue(p.ded); dedWritten++; }
    });
  }
  const notInTab = rows.filter(r => r && r.name && !used[nkey(r.name)] && !isNaCountry_(r.country)).map(r => r.name);

  return {
    success: true, version: 'v5.57', dryRun: !doWrite, tab: tabName,
    headerRow: hdrRow + 1, hrsWorkedCol: workedCol + 1,
    reimbCol: reimbCol >= 0 ? reimbCol + 1 : null, dedCol: dedCol >= 0 ? dedCol + 1 : null,
    matched: plan.length, written: written, reimbWritten: reimbWritten, dedWritten: dedWritten, notInTab: notInTab, skippedNa: skippedNa,
    preview: plan.slice(0, 15).map(p => ({ name: p.name, de: p.oldVal, para: p.hours, reimb: p.reimb || 0, ded: p.ded || 0 })),
  };
}


/**
 * v5.35: leitura da aba "Timesheet" (payroll page).
 * Pula linhas de metadata e identifica a linha com "Worker Full Name" como header.
 * Retorna apenas as primeiras 25 colunas (info principal por driver — sem os 1000+ cols
 * de dados diários que estouram payload).
 *
 * v5.36: extrai metadata (Next/Last Payroll Day + Week numbers) das linhas acima do header
 * pra que o frontend possa mostrar o período da quinzena.
 *
 * Formato:
 *   { success: true, headers: [...], rows: [[...], ...], sheetName: 'Timesheet',
 *     metadata: { nextPayrollDay, lastPayrollDay, currentWeek, nextPayrollWeek } }
 */
function getTimesheetTab_() {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = getSheetWithFallback_(ss, CONFIG.timesheetTabSheet, ['TIMESHEET', 'Payroll', 'PAYROLL', 'Folha de Ponto']);
  if (!sheet) {
    return { success: false, error: 'Aba "' + CONFIG.timesheetTabSheet + '" não encontrada' };
  }

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 1 || lastCol < 1) {
    return { success: true, headers: [], rows: [], sheetName: sheet.getName(), metadata: {} };
  }

  const SCAN_COLS = Math.min(lastCol, 30);
  const SCAN_ROWS = Math.min(lastRow, 20);
  const scanData = sheet.getRange(1, 1, SCAN_ROWS, SCAN_COLS).getValues();

  let headerRowIdx = -1;
  const headerRe = /worker full name|beneficiary.*name|full name|driver name|nome.*funcion/i;
  for (let i = 0; i < scanData.length; i++) {
    const firstCell = String(scanData[i][0] || '').trim();
    if (headerRe.test(firstCell)) {
      headerRowIdx = i;
      break;
    }
  }
  if (headerRowIdx < 0) headerRowIdx = 0;

  // v5.36: extrai metadata escaneando as linhas acima do header
  // Procura labels conhecidos e pega o valor da MESMA col em alguma linha abaixo
  const metadata = {};
  const labelMap = [
    { re: /next payroll day/i, key: 'nextPayrollDay', type: 'date' },
    { re: /last payroll day/i, key: 'lastPayrollDay', type: 'date' },
    { re: /next payroll week/i, key: 'nextPayrollWeek', type: 'number' },
    { re: /current week/i, key: 'currentWeek', type: 'number' },
  ];
  for (let i = 0; i < headerRowIdx; i++) {
    for (let j = 0; j < SCAN_COLS; j++) {
      const cellStr = String(scanData[i][j] || '').trim();
      if (!cellStr) continue;
      for (const lm of labelMap) {
        if (metadata[lm.key]) continue; // já encontrou
        if (!lm.re.test(cellStr)) continue;
        // procura valor em linhas abaixo na mesma coluna
        for (let k = i + 1; k < headerRowIdx; k++) {
          const v = scanData[k][j];
          if (v === null || v === undefined || v === '') continue;
          if (lm.type === 'date') {
            if (v instanceof Date) {
              metadata[lm.key] = Utilities.formatDate(v, 'America/Sao_Paulo', 'yyyy-MM-dd');
              break;
            } else if (typeof v === 'string' && v.match(/\d/)) {
              metadata[lm.key] = v;
              break;
            }
          } else if (lm.type === 'number') {
            if (typeof v === 'number' && v > 0) {
              metadata[lm.key] = v;
              break;
            }
          }
        }
      }
    }
  }

  const MAX_OUT_COLS = Math.min(SCAN_COLS, 25);
  const headersRaw = scanData[headerRowIdx].slice(0, MAX_OUT_COLS);
  const headers = headersRaw.map(h => {
    if (h instanceof Date) {
      return Utilities.formatDate(h, 'America/Sao_Paulo', 'yyyy-MM-dd');
    }
    return String(h || '').trim();
  });

  let rows = [];
  const dataStartRow = headerRowIdx + 2; // 1-indexed
  if (lastRow >= dataStartRow) {
    const raw = sheet.getRange(dataStartRow, 1, lastRow - dataStartRow + 1, MAX_OUT_COLS).getValues();
    rows = raw.map(r => r.map(cell => {
      if (cell instanceof Date) {
        return Utilities.formatDate(cell, 'America/Sao_Paulo', 'yyyy-MM-dd');
      }
      if (cell === null || cell === undefined) return '';
      return cell;
    }));
    rows = rows.filter(r => r[0] && String(r[0]).trim() !== '');
  }

  return {
    success: true,
    sheetName: sheet.getName(),
    headers: headers,
    rows: rows,
    metadata: metadata,
  };
}


// ================================================================
// PAYROLL ADJUSTMENTS (v5.40)
// ================================================================
/**
 * Ajustes de payroll (reembolsos, bônus, descontos) lançados pelo super admin
 * no timesheet.html. Como o timesheet virou fonte do financeiro, os ajustes
 * ficam numa aba auditável da Mastersheet (não em ScriptProperties), com quem
 * lançou, quando, qual driver e qual quinzena.
 *
 * Aba "Payroll Adjustments" (auto-criada na primeira escrita):
 *   ID | Timestamp | Added By | Quinzena (Pay Date) | Driver Name | Driver Email |
 *   Country | Category | Amount (USD) | Note | Status
 *
 * - Amount já vem assinado (descontos chegam negativos do frontend).
 * - Status: 'active' | 'deleted' (soft-delete preserva trilha de auditoria).
 */
const PAYROLL_ADJ_HEADERS = ['ID', 'Timestamp', 'Added By', 'Quinzena (Pay Date)',
  'Driver Name', 'Driver Email', 'Country', 'Category', 'Amount (USD)', 'Note', 'Status'];
const PAYROLL_ADJ_STATUS_COL = 11; // col K (1-indexed)

function getOrCreatePayrollAdjustmentsSheet_() {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  let sheet = ss.getSheetByName(CONFIG.payrollAdjustmentsSheet);
  if (sheet) return sheet;
  sheet = ss.insertSheet(CONFIG.payrollAdjustmentsSheet);
  sheet.appendRow(PAYROLL_ADJ_HEADERS);
  sheet.getRange(1, 1, 1, PAYROLL_ADJ_HEADERS.length).setFontWeight('bold');
  sheet.setFrozenRows(1);
  return sheet;
}

/**
 * Lista ajustes ativos. Se quinzena (YYYY-MM-DD) for passada, filtra só os dela.
 * Retorna { success, adjustments: [{id, timestamp, addedBy, quinzena,
 *   driverName, driverEmail, country, category, amount, note}] }.
 */
function getPayrollAdjustments_(quinzena) {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = ss.getSheetByName(CONFIG.payrollAdjustmentsSheet);
  if (!sheet || sheet.getLastRow() < 2) {
    return { success: true, adjustments: [] };
  }
  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, PAYROLL_ADJ_HEADERS.length).getValues();
  const qFilter = String(quinzena || '').trim();
  const adjustments = [];
  data.forEach(function (r) {
    const status = String(r[10] || '').trim().toLowerCase();
    if (status === 'deleted') return;
    let q = r[3];
    if (q instanceof Date) q = Utilities.formatDate(q, 'America/Sao_Paulo', 'yyyy-MM-dd');
    else q = String(q || '').trim();
    if (qFilter && q !== qFilter) return;
    let ts = r[1];
    if (ts instanceof Date) ts = ts.toISOString();
    adjustments.push({
      id: String(r[0] || ''),
      timestamp: String(ts || ''),
      addedBy: String(r[2] || ''),
      quinzena: q,
      driverName: String(r[4] || ''),
      driverEmail: String(r[5] || ''),
      country: String(r[6] || ''),
      category: String(r[7] || ''),
      amount: Number(r[8]) || 0,
      note: String(r[9] || ''),
    });
  });
  return { success: true, adjustments: adjustments };
}

/**
 * Salva um ajuste novo. Permissão já validada no doPost (super admin).
 * data: { actorUsername, quinzena, driverName, driverEmail, country, category, amount, note }
 */
function savePayrollAdjustment_(data) {
  const name = String(data.driverName || '').trim();
  if (!name) return { success: false, error: 'driverName obrigatório' };
  const amount = Number(data.amount);
  if (!isFinite(amount) || amount === 0) return { success: false, error: 'amount inválido' };
  const category = String(data.category || '').trim();
  if (!category) return { success: false, error: 'category obrigatória' };
  const quinzena = String(data.quinzena || '').trim();

  const sheet = getOrCreatePayrollAdjustmentsSheet_();
  const id = 'ADJ-' + Date.now() + '-' + Math.floor(Math.random() * 1000);
  const now = new Date();
  const driverEmail = String(data.driverEmail || '').trim();
  const country = String(data.country || '').trim();
  const note = String(data.note || '').trim();

  sheet.appendRow([
    id, now, String(data.actorUsername || ''), quinzena,
    name, driverEmail, country, category, amount, note, 'active',
  ]);

  return {
    success: true,
    adjustment: {
      id: id, timestamp: now.toISOString(), addedBy: String(data.actorUsername || ''),
      quinzena: quinzena, driverName: name, driverEmail: driverEmail,
      country: country, category: category, amount: amount, note: note,
    },
  };
}

/**
 * Soft-delete: marca Status='deleted' pra preservar auditoria.
 * data: { actorUsername, id }
 */
function deletePayrollAdjustment_(data) {
  const id = String(data.id || '').trim();
  if (!id) return { success: false, error: 'id obrigatório' };
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = ss.getSheetByName(CONFIG.payrollAdjustmentsSheet);
  if (!sheet || sheet.getLastRow() < 2) return { success: false, error: 'nenhum ajuste encontrado' };
  const ids = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0] || '').trim() === id) {
      sheet.getRange(i + 2, PAYROLL_ADJ_STATUS_COL).setValue('deleted');
      return { success: true };
    }
  }
  return { success: false, error: 'id não encontrado' };
}


/**
 * Pega aba do spreadsheet tentando o nome principal e nomes alternativos
 * (renomeações comuns). Loga warning se cair no fallback. Retorna null
 * se nenhum nome bater (e loga error).
 *
 * @param {Spreadsheet} ss
 * @param {string} primaryName  - nome esperado (CONFIG.xxxSheet)
 * @param {string[]} fallbacks  - nomes alternativos pra tentar
 * @return {Sheet|null}
 */
function getSheetWithFallback_(ss, primaryName, fallbacks) {
  let sheet = ss.getSheetByName(primaryName);
  if (sheet) return sheet;

  // Tenta fallbacks
  for (let i = 0; i < (fallbacks || []).length; i++) {
    sheet = ss.getSheetByName(fallbacks[i]);
    if (sheet) {
      Logger.log('⚠ Aba "' + primaryName + '" não encontrada — usando fallback "' + fallbacks[i] + '". Atualize CONFIG.');
      return sheet;
    }
  }

  // Tenta busca insensível a maiúsculas (último recurso)
  const allSheets = ss.getSheets();
  const primaryLower = primaryName.toLowerCase();
  for (let i = 0; i < allSheets.length; i++) {
    if (allSheets[i].getName().toLowerCase() === primaryLower) {
      Logger.log('⚠ Aba "' + primaryName + '" achada com case diferente: "' + allSheets[i].getName() + '"');
      return allSheets[i];
    }
  }

  Logger.log('✗ Aba "' + primaryName + '" não encontrada. Disponíveis: ' +
    allSheets.map(s => s.getName()).join(', '));
  return null;
}


function safeNumber(v) {
  if (v === null || v === undefined || v === '') return 0;
  if (typeof v === 'string' && v.startsWith('#')) return 0;  // Excel errors
  if (typeof v === 'string' && /^-?[\d.]+,\d+$/.test(v.trim())) {
    v = v.trim().replace(/\./g, '').replace(',', '.');  // '1.234,56' / '0,57' → decimal pt-BR como texto
  }
  const n = Number(v);
  return isNaN(n) ? 0 : n;
}


// ================================================================
// FUNÇÕES DE ESCRITA (gravação de check-ins)
// ================================================================

/**
 * v5.71: as três checagens de schema (AB-AD, AG-AH, AI) rodavam em TODO
 * check-in — trabalho de migração no caminho quente, cada uma custando uma
 * ida à API do Sheets. As colunas já existem há versões; agora confere uma
 * vez a cada 6h e sai na frente no resto.
 */
function ensureCheckinSchemaOnce_(sheet) {
  const cache = CacheService.getScriptCache();
  if (cache.get('ckin_schema_ok_v571')) return;
  ensureCheckinExtraColumns_(sheet);  // v5.14: garante AB-AD (odômetro inicial + SSD)
  ensureDnmColumns_(sheet);           // v5.17: garante AG-AH (Did Map flag + DNM Reason)
  ensureTravelColumn_(sheet);         // v5.62: garante AI (Travel Time em min)
  try { cache.put('ckin_schema_ok_v571', '1', 21600); } catch (e) {}
}

/**
 * v5.71: grava o check-in do motorista.
 *
 * Reestruturada por causa do bug do "leva 20 min pra enviar": no pico da
 * manhã (7h-9h concentram a maioria dos check-ins) o POST estourava o
 * limite da rede móvel e o motorista via "Erro ao enviar". Três mudanças:
 *
 *   1. submissionId — o frontend reusa o mesmo id em todas as tentativas,
 *      então reenvio devolve o check-in que já entrou em vez de duplicar.
 *   2. LockService só em volta da ESCRITA. Antes, insertRowBefore(2) e
 *      setValues(2) rodavam sem lock: dois check-ins no mesmo instante
 *      inseriam duas linhas na 2 e um sobrescrevia o outro — o check-in
 *      simplesmente sumia da planilha.
 *   3. As leituras caras (getDriverBase, ~5s) ficam FORA do lock, senão
 *      cada motorista seguraria a fila da manhã inteira por 5s.
 */
function saveCheckin(data) {
  const cache = CacheService.getScriptCache();
  const subKey = data.submissionId ? 'ckin_sub_' + data.submissionId : null;
  if (subKey && cache.get(subKey)) {
    return;  // mesmo formulário reenviado — já está gravado
  }

  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = ss.getSheetByName(CONFIG.checkinSheet);
  ensureCheckinSchemaOnce_(sheet);

  const today = new Date();
  const dateStr = Utilities.formatDate(today, 'America/Sao_Paulo', 'yyyy-MM-dd');

  // v5.17: se driver não vai mapear, dist=0 (não há destino real)
  const isDnm = data.didMap === 'no';

  const distOriginToCenter = isDnm ? 0 : calcDistanceKm(data.originLat, data.originLng, data.destLat, data.destLng);
  const distOriginToEdge = (!isDnm && distOriginToCenter != null)
    ? Math.max(0, Math.round((distOriginToCenter - (data.destRadius || 0)) * 10) / 10)
    : '';

  const base = getDriverBase(data.driverEmail);
  let distBaseToCenter = '';
  let distBaseToEdge = '';
  if (!isDnm && base && base.lat && base.lng) {
    distBaseToCenter = calcDistanceKm(base.lat, base.lng, data.destLat, data.destLng);
    if (distBaseToCenter != null) {
      distBaseToEdge = Math.max(0, Math.round((distBaseToCenter - (data.destRadius || 0)) * 10) / 10);
    }
  }

  // Linha: 27 cols originais (A-AA) + 3 v5.14 (AB-AD) + 2 v5.14 checkout (AE-AF)
  //        + 2 v5.17 DNM (AG-AH) + 1 v5.62 (AI) = 35
  // AG(33)=Did Map flag, AH(34)=DNM Reason, AI(35)=Travel Time (min)
  const row = new Array(35).fill('');
  row[0] = today;
  row[1] = dateStr;
  row[2] = data.driverName;
  row[3] = data.driverEmail;
  row[4] = data.country;
  row[5] = data.originLat;
  row[6] = data.originLng;
  row[7] = data.originAddress;
  row[8] = data.originMethod;
  row[9] = data.destLat;
  row[10] = data.destLng;
  row[11] = data.destAddress;
  row[12] = data.destRadius || '';
  row[13] = data.vehicleStatus;
  row[14] = data.vehicleIssue || '';
  row[15] = data.notes || '';
  row[16] = distOriginToCenter;
  row[17] = distOriginToEdge;
  row[18] = distBaseToCenter;
  row[19] = distBaseToEdge;
  // 20-26 = colunas de checkout (vazias nesse momento)
  // 27 = AB Odometer Start
  row[27] = safeNumber(data.odometerStart);
  // 28 = AC SSD In Use
  row[28] = data.ssdInUse || '';
  // 29 = AD SSD Source ('dropdown' ou 'manual')
  row[29] = data.ssdSource || '';
  // 30, 31 = AE/AF (checkout extras, não preenchidos no check-in)
  // v5.17: DNM flags
  row[32] = data.didMap || 'yes';   // AG: 'yes' | 'no'
  row[33] = data.dnmReason || '';   // AH: 'weather' | 'mech' | 'tech' | 'disks' | ''
  // AI(35): tempo estimado de deslocamento até a área (minutos). v5.62
  row[34] = (data.travelTimeMin != null && data.travelTimeMin !== '') ? safeNumber(data.travelTimeMin) : '';
  // v6.01: ops lead do dia — coluna "Ops Lead" achada pelo NOME (criada no 1º check-in que manda um).
  // Falhou? O check-in grava sem ele: o que não pode faltar é o ponto do motorista.
  const opsLead = String(data.opsLead || '').trim().slice(0, 120);
  if (opsLead) {
    try {
      const col = checkinOpsLeadCol_(sheet);
      while (row.length < col) row.push('');
      row[col - 1] = accessReqCell_(opsLead);
    } catch (err) {
      Logger.log('[Ops Lead] coluna falhou, check-in segue sem: ' + err);
    }
  }

  // v5.73: appendRow no lugar de insertRowBefore(2) sob lock.
  //
  // POR QUE MUDOU — o desenho anterior era a causa de "não consigo bater ponto".
  // O insertRowBefore(2) desloca a planilha INTEIRA a cada gravação (a aba só
  // cresce: ~70 motoristas × 1 ano ≈ 18 mil linhas), e precisava de lock porque
  // insertRowBefore + setValues não são atômicos juntos.
  //
  // Só que LockService.getScriptLock() é ÚNICO pro script todo — o MESMO lock que
  // o getTkmReport_ segura por ~45s montando relatório. Consequências:
  //   • qualquer acesso ao portal derrubava o check-in de todos os motoristas
  //     com "Sistema ocupado" (o waitLock deles estoura em 30s);
  //   • e mesmo sem relatório, os check-ins se serializavam entre si — 70
  //     motoristas de manhã viravam uma fila de 70, um por vez;
  //   • com todo mundo esperando, as execuções se acumulavam e estouravam o
  //     teto de 30 execuções simultâneas do Apps Script.
  //
  // appendRow é atômico e O(1): sem lock, sem fila, sem disputar com o relatório.
  //
  // O que se perde: o mais recente passa a entrar EMBAIXO (a v5.37 tinha posto
  // em cima). Ninguém depende dessa ordem — os leitores ordenam por timestamp
  // (ver getDriverHistory) e o saveCheckout já varre de baixo pra cima, então
  // agora acha a linha de hoje mais rápido e pega a mais recente se houver
  // duplicata.
  sheet.appendRow(row);

  // Só marca como gravado depois que a linha entrou de verdade: se algo acima
  // falhar, o reenvio do motorista ainda precisa funcionar.
  if (subKey) {
    try { cache.put(subKey, '1', 21600); } catch (e) {}
  }

  // Se foi reportado vehicle issue com detalhes, também grava em Vehicle Issues Tracking
  // v5.17: pra DNM com motivo mech/tech/disks também cria issue (clima não cria)
  const shouldCreateIssue = data.vehicleStatus && data.vehicleStatus !== 'OK' && data.vehicleIssueDetails
    && (!isDnm || data.dnmReason !== 'weather');

  if (shouldCreateIssue) {
    try {
      saveVehicleIssue_({
        driverEmail: data.driverEmail,
        driverName: data.driverName,
        country: data.country,
        severity: data.vehicleStatus,  // 'Minor Issue' ou 'Critical Issue'
        description: data.vehicleIssue || '',
        ...data.vehicleIssueDetails,   // category, stopDate, serviceStatus, expectedEndDate, endStatus
      });
    } catch (e) {
      Logger.log('Erro salvando vehicle issue do check-in: ' + e);
    }
  }
}

function saveBase(data) {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = ss.getSheetByName(CONFIG.baseSheet);

  sheet.appendRow([
    new Date(), data.driverEmail, data.driverName, data.baseType,
    data.baseAddress, data.baseLat, data.baseLng, data.country, data.notes || '',
  ]);

  invalidateDriverBaseCache_(data.driverEmail);  // v5.71
}

/**
 * Edição administrativa de driver vinda do painel Admin do dashboard.
 *
 * Atualmente edita 3 coisas:
 * - Base type (Home/Hotel/Mixed) + endereço/coordenadas → cria nova linha
 *   em Driver Base Location (mesmo padrão do saveBase original do checkin)
 * - Email do driver → atualiza coluna Email da DASHBOARD (HM)
 *   (procura linha pelo nome completo, usa lookup dinâmico de header)
 * - Notas administrativas → guardadas na nova linha de Driver Base Location
 *
 * Espera no payload:
 *   editorUsername, editorName  (pra audit log)
 *   driverName, driverEmail (atual)
 *   newEmail (opcional, se vazio mantém o atual)
 *   baseType, baseAddress, baseLat, baseLng (todos opcionais)
 *   notes (opcional)
 *   country
 */
function updateDriverInfo(data) {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);

  // 1) Sempre cria nova linha em Driver Base Location se houver mudança de base
  const baseSheet = ss.getSheetByName(CONFIG.baseSheet);
  const hasBaseUpdate = data.baseType || data.baseAddress;

  let baseUpdateMsg = '';
  if (hasBaseUpdate && baseSheet) {
    baseSheet.appendRow([
      new Date(),
      data.newEmail || data.driverEmail,
      data.driverName,
      data.baseType || '',
      data.baseAddress || '',
      data.baseLat || '',
      data.baseLng || '',
      data.country || '',
      'Admin edit by ' + (data.editorName || data.editorUsername || 'unknown') +
        (data.notes ? ' — ' + data.notes : ''),
    ]);
    // v5.71: o admin pode ter trocado o email junto — limpa os dois
    invalidateDriverBaseCache_(data.driverEmail);
    invalidateDriverBaseCache_(data.newEmail || data.driverEmail);
    baseUpdateMsg = 'Base atualizada. ';
  }

  // 2) Se mudou o email, atualiza na DASHBOARD (HM)
  let emailUpdateMsg = '';
  if (data.newEmail && data.newEmail !== data.driverEmail) {
    const hmSheet = getSheetWithFallback_(ss, CONFIG.dashboardHmSheet, ['DASHBOARD', 'Dashboard', 'Dashboard (HM)']);
    if (hmSheet) {
      const lastRow = hmSheet.getLastRow();
      const headers = hmSheet.getRange(11, 1, 1, hmSheet.getLastColumn()).getValues()[0];
      const nameIdx = headers.findIndex(h => String(h || '').trim().toLowerCase() === 'driver full name');
      const emailIdx = headers.findIndex(h => String(h || '').trim().toLowerCase() === 'email');

      if (nameIdx >= 0 && emailIdx >= 0) {
        const dataRange = hmSheet.getRange(12, 1, lastRow - 11, hmSheet.getLastColumn()).getValues();
        for (let i = 0; i < dataRange.length; i++) {
          if (String(dataRange[i][nameIdx]).trim() === data.driverName) {
            // Atualiza email nessa linha
            hmSheet.getRange(12 + i, emailIdx + 1).setValue(data.newEmail);
            emailUpdateMsg = 'Email atualizado de ' + data.driverEmail + ' para ' + data.newEmail + '. ';
            break;
          }
        }
      }
    }
  }

  // 3) Audit log no Logger (aparece em Apps Script → Execuções)
  Logger.log('[ADMIN EDIT] ' + (data.editorName || 'unknown') + ' editou ' + data.driverName +
             ': ' + baseUpdateMsg + emailUpdateMsg);

  return {
    mode: 'updated',
    message: (baseUpdateMsg + emailUpdateMsg) || 'Nenhuma mudança aplicada',
  };
}

/**
 * Registra fim de expediente do driver.
 *
 * Lógica:
 * - Procura linha de check-in DO MESMO DRIVER NO MESMO DIA (mais recente)
 * - Se achar: atualiza essa linha com colunas U-AA (checkout data)
 *             e marca "Has Checkin" = "Yes"
 * - Se não achar: cria linha nova só com dados de checkout
 *                 e marca "Has Checkin" = "No" (alerta no dashboard)
 *
 * Espera no payload:
 *   driverEmail, driverName, country,
 *   checkoutLat, checkoutLng,
 *   tkmMapped, totalKmDriven,
 *   notes (opcional)
 */
function saveCheckout(data) {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = ss.getSheetByName(CONFIG.checkinSheet);
  ensureCheckoutColumns(sheet);
  ensureCheckinExtraColumns_(sheet);  // v5.14: AB-AD pra check-in extras
  ensureCheckoutExtraColumns_(sheet); // v5.14: AE-AF pra checkout extras

  const now = new Date();
  const todayStr = Utilities.formatDate(now, 'America/Sao_Paulo', 'yyyy-MM-dd');

  // Procura check-in do mesmo driver no mesmo dia (mais recente primeiro)
  const lastRow = sheet.getLastRow();
  let foundRow = -1;

  // v5.80: fallback pra checkout que vira o dia em BRT. Ex.: motorista do México
  // faz check-in 11h BRT e checkout 23h04 hora local = 02h04 BRT do dia seguinte;
  // o match por data BRT falhava e gravava "checkout sem check-in" (Roberto
  // 19/09, Berenice 26/09). Se não achar pela data, aceita o check-in mais
  // recente das últimas CHECKOUT_MAX_GAP_H horas que ainda não tem checkout.
  const CHECKOUT_MAX_GAP_H = 20;
  let openRow = -1;

  if (lastRow > 1) {
    const range = sheet.getRange(2, 1, lastRow - 1, 21).getValues(); // A-U (timestamp..checkout ts)
    let openTs = 0;
    for (let i = range.length - 1; i >= 0; i--) {
      const rowTs = range[i][0];
      const rowDate = range[i][1];
      const rowEmail = range[i][3];
      if (rowEmail !== data.driverEmail) continue;
      // Date pode vir como Date object ou string yyyy-MM-dd
      const rowDateStr = (rowDate instanceof Date)
        ? Utilities.formatDate(rowDate, 'America/Sao_Paulo', 'yyyy-MM-dd')
        : String(rowDate);

      if (rowDateStr === todayStr) {
        foundRow = i + 2; // +2 porque range começa em row 2 e i é 0-indexed
        break;
      }
      const hasCheckout = range[i][20] !== '' && range[i][20] != null;
      if (!hasCheckout && rowTs instanceof Date) {
        const gapH = (now.getTime() - rowTs.getTime()) / 3600000;
        if (gapH >= 0 && gapH <= CHECKOUT_MAX_GAP_H && rowTs.getTime() > openTs) {
          openTs = rowTs.getTime();
          openRow = i + 2;
        }
      }
    }
  }
  if (foundRow < 0 && openRow > 0) foundRow = openRow;

  // Valores das colunas de checkout (U=21, V=22, W=23, X=24, Y=25, Z=26, AA=27)
  const checkoutValues = [[
    now,                              // U: Checkout Timestamp
    data.checkoutLat || '',           // V: Checkout Lat
    data.checkoutLng || '',           // W: Checkout Lng
    safeNumber(data.tkmMapped),       // X: TKM Mapped
    safeNumber(data.totalKmDriven),   // Y: Total KM Driven
    data.notes || '',                 // Z: Checkout Notes
    foundRow > 0 ? 'Yes' : 'No',      // AA: Has Checkin
  ]];

  // v5.14: extras de checkout (AE=Odometer End, AF=SSD Fill Level)
  const checkoutExtras = [[
    safeNumber(data.odometerEnd),     // AE: Odometer End
    data.ssdFillLevel || '',          // AF: SSD Fill (empty/low/half/high/full)
  ]];

  if (foundRow > 0) {
    // Atualiza linha existente do check-in
    sheet.getRange(foundRow, 21, 1, 7).setValues(checkoutValues);
    sheet.getRange(foundRow, 31, 1, 2).setValues(checkoutExtras);  // AE-AF
    return { mode: 'updated', message: 'Checkout registrado na linha do check-in' };
  } else {
    // Cria linha nova: 27 cols originais + 3 v5.14 check-in extras + 2 v5.14 checkout extras = 32 total
    const newRow = new Array(32).fill('');
    newRow[0] = now;                        // A: Timestamp
    newRow[1] = todayStr;                   // B: Date
    newRow[2] = data.driverName || '';      // C: Driver Name
    newRow[3] = data.driverEmail;           // D: Driver Email
    newRow[4] = data.country || '';         // E: Country
    // Cols U-AA (índices 20-26): preenche com checkout
    for (let i = 0; i < 7; i++) {
      newRow[20 + i] = checkoutValues[0][i];
    }
    // Cols AE-AF (índices 30-31): checkout extras v5.14
    newRow[30] = checkoutExtras[0][0];
    newRow[31] = checkoutExtras[0][1];
    // v5.37: insere no topo (logo abaixo do header) em vez de no fim — mais recente em cima
    insertRowAt_(sheet, 2, newRow);
    return { mode: 'created', message: 'Checkout sem check-in registrado (linha nova)' };
  }
}

/**
 * Garante que as colunas U-AA (checkout) existem na aba Driver Daily Check-in.
 * Se a aba foi criada na v4 (só 20 colunas), adiciona os headers das 7 novas.
 */
function ensureCheckoutColumns(sheet) {
  if (!sheet) return;
  const lastCol = sheet.getLastColumn();
  if (lastCol >= 27) return; // já tem todas

  const newHeaders = [
    'Checkout Timestamp', 'Checkout Lat', 'Checkout Lng',
    'TKM Mapped', 'Total KM Driven', 'Checkout Notes', 'Has Checkin'
  ];

  // Adiciona apenas as que faltam (a partir da coluna 21)
  const startCol = 21;
  const numToAdd = 27 - lastCol;
  if (numToAdd <= 0) return;

  const headersToAdd = newHeaders.slice(7 - numToAdd);
  sheet.getRange(1, startCol, 1, numToAdd).setValues([headersToAdd]);
  sheet.getRange(1, startCol, 1, numToAdd).setFontWeight('bold').setBackground('#f0f0f0');
}


// ================================================================
// v5.14: COLUNAS NOVAS (check-in/checkout extras + Vehicle Issues)
// ================================================================

/**
 * Garante colunas AB-AD (28-30) na aba Driver Daily Check-in:
 *   AB(28) = Odometer Start
 *   AC(29) = SSD In Use
 *   AD(30) = SSD Source
 */
function ensureCheckinExtraColumns_(sheet) {
  if (!sheet) return;
  const lastCol = sheet.getLastColumn();
  // Garante que tem pelo menos as 27 originais (AA) + 3 novas = 30
  if (lastCol >= 30) return;

  // Primeiro garante AA (caso vinda da v4 sem checkout)
  ensureCheckoutColumns(sheet);

  const headers = ['Odometer Start', 'SSD In Use', 'SSD Source'];
  const startCol = 28;
  const numToAdd = 30 - Math.max(lastCol, 27);
  if (numToAdd <= 0) return;

  const headersToAdd = headers.slice(3 - numToAdd);
  sheet.getRange(1, startCol + (3 - numToAdd), 1, numToAdd).setValues([headersToAdd]);
  sheet.getRange(1, startCol + (3 - numToAdd), 1, numToAdd)
    .setFontWeight('bold').setBackground('#f0f0f0');
}

/**
 * Garante colunas AE-AF (31-32) na aba Driver Daily Check-in:
 *   AE(31) = Odometer End
 *   AF(32) = SSD Fill Level (empty/low/half/high/full)
 */
function ensureCheckoutExtraColumns_(sheet) {
  if (!sheet) return;
  const lastCol = sheet.getLastColumn();
  if (lastCol >= 32) return;

  // Primeiro garante checkin extras (AB-AD)
  ensureCheckinExtraColumns_(sheet);

  const headers = ['Odometer End', 'SSD Fill Level'];
  const startCol = 31;
  const currentLast = Math.max(sheet.getLastColumn(), 30);
  const numToAdd = 32 - currentLast;
  if (numToAdd <= 0) return;

  const headersToAdd = headers.slice(2 - numToAdd);
  sheet.getRange(1, startCol + (2 - numToAdd), 1, numToAdd).setValues([headersToAdd]);
  sheet.getRange(1, startCol + (2 - numToAdd), 1, numToAdd)
    .setFontWeight('bold').setBackground('#f0f0f0');
}

/**
 * v5.17: Garante colunas AG-AH (33-34) na aba Driver Daily Check-in:
 *   AG(33) = Did Map (yes/no)
 *   AH(34) = DNM Reason (weather/mech/tech/disks)
 */
function ensureDnmColumns_(sheet) {
  if (!sheet) return;
  const lastCol = sheet.getLastColumn();
  if (lastCol >= 34) return;

  // Garante que tem todas extras anteriores antes (AB-AF)
  ensureCheckinExtraColumns_(sheet);
  ensureCheckoutExtraColumns_(sheet);

  const headers = ['Did Map', 'DNM Reason'];
  const startCol = 33;
  const currentLast = Math.max(sheet.getLastColumn(), 32);
  const numToAdd = 34 - currentLast;
  if (numToAdd <= 0) return;

  const headersToAdd = headers.slice(2 - numToAdd);
  sheet.getRange(1, startCol + (2 - numToAdd), 1, numToAdd).setValues([headersToAdd]);
  sheet.getRange(1, startCol + (2 - numToAdd), 1, numToAdd)
    .setFontWeight('bold').setBackground('#FFE4E6');  // rosa claro pra destacar dia parado
}

/**
 * v5.62: garante a coluna AI (35) "Travel Time (min)" — tempo estimado de
 * deslocamento do motorista até a área de mapeamento, capturado no check-in.
 */
function ensureTravelColumn_(sheet) {
  if (!sheet) return;
  if (sheet.getLastColumn() >= 35) return;
  ensureDnmColumns_(sheet);   // garante que as anteriores (até 34) existem
  sheet.getRange(1, 35).setValue('Travel Time (min)')
    .setFontWeight('bold').setBackground('#E0E7FF');  // lilás claro
}

/**
 * Garante que a aba Vehicle Issues Tracking existe com headers corretos.
 * Auto-criada na primeira chamada de saveVehicleIssue_.
 */
function ensureVehicleIssuesSheet_() {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  let sheet = ss.getSheetByName(CONFIG.vehicleIssuesSheet);

  // Headers oficiais (v5.14.1: adiciona Category)
  const expectedHeaders = [
    'Issue ID',           // A
    'Created Timestamp',  // B
    'Driver Email',       // C
    'Driver Name',        // D
    'Country',            // E
    'Severity',           // F: 'Minor Issue' | 'Critical Issue'
    'Category',           // G: 'mech' | 'tech' (v5.14.1)
    'Description',        // H
    'Stop Date',          // I
    'Service Status',     // J: 'not_started' | 'in_progress' | 'finished'
    'Expected End Date',  // K
    'End Status',         // L: 'picked_up' | 'awaiting_payment' | ''
    'Resolved Date',      // M
    'Last Update',        // N
    'Updated By',         // O
  ];

  // Cria do zero se não existe
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.vehicleIssuesSheet);
    sheet.getRange(1, 1, 1, expectedHeaders.length).setValues([expectedHeaders]);
    sheet.getRange(1, 1, 1, expectedHeaders.length).setFontWeight('bold').setBackground('#f0f0f0');
    sheet.setFrozenRows(1);
    Logger.log('✓ Aba "Vehicle Issues Tracking" criada com Category.');
    return sheet;
  }

  // Aba já existe — verifica se precisa adicionar Category (migração da v5.14 → v5.14.1)
  const lastCol = sheet.getLastColumn();
  if (lastCol < expectedHeaders.length) {
    // Adiciona "Category" na coluna G se não tem
    const currentHeaders = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    const hasCategory = currentHeaders.some(h => String(h).trim().toLowerCase() === 'category');
    if (!hasCategory) {
      // Insere coluna G (depois de Severity), shifta Description→I, etc
      sheet.insertColumnAfter(6);  // depois de F (Severity)
      sheet.getRange(1, 7).setValue('Category').setFontWeight('bold').setBackground('#f0f0f0');
      Logger.log('✓ Coluna "Category" adicionada à aba Vehicle Issues Tracking');
    }
  }

  return sheet;
}

/**
 * Mapeia índices das colunas por header. Aceita variações.
 * Retorna objeto com índices 0-based (ou -1 se não encontrar).
 */
function _vehicleIssueColumnsIdx(sheet) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const find = (...names) => {
    for (let i = 0; i < headers.length; i++) {
      const h = String(headers[i] || '').trim().toLowerCase();
      for (const n of names) {
        if (h === n.toLowerCase()) return i;
      }
    }
    return -1;
  };
  return {
    id: find('Issue ID'),
    created: find('Created Timestamp', 'Created'),
    email: find('Driver Email'),
    name: find('Driver Name'),
    country: find('Country'),
    severity: find('Severity'),
    category: find('Category'),
    description: find('Description'),
    stopDate: find('Stop Date'),
    serviceStatus: find('Service Status'),
    expectedEnd: find('Expected End Date'),
    endStatus: find('End Status'),
    resolvedDate: find('Resolved Date'),
    lastUpdate: find('Last Update'),
    updatedBy: find('Updated By'),
  };
}


// ================================================================
// v5.14: FUNÇÕES DE LEITURA — SSDs do driver + Vehicle Issues
// ================================================================

/**
 * Retorna lista de SSDs disponíveis pra um driver (pra dropdown no check-in).
 * Reusa getDriverAssets_ que faz lookup por VID.
 */
function getDriverSsdsByEmail_(email) {
  if (!email) return [];

  // v5.84: busca pelo e-mail primeiro (linhas do assets.html têm e-mail na col B);
  // VID do VID Calendar só como fallback pras linhas do Forms antigo.
  let assets = getDriverAssets_(null, email);
  if (!assets) {
    const vidIndex = buildVidIndexByEmail_();
    const vidInfo = vidIndex[email.toLowerCase()];
    if (vidInfo && vidInfo.vid) assets = getDriverAssets_(vidInfo.vid);
  }

  // Lista combinada: o que está em uso primeiro (marcado), depois os outros
  const ssds = [];
  if (assets && assets.discInUse) {
    ssds.push({ code: assets.discInUse, inUse: true });
  }
  if (assets && assets.otherDiscs) {
    assets.otherDiscs.forEach(code => {
      // Evita duplicar se já está como inUse
      if (!ssds.some(s => s.code === code)) {
        ssds.push({ code: code, inUse: false });
      }
    });
  }

  // v5.88: trocou de disco (botão no app) depois do último relatório → o disco da câmera
  // é o vazio da troca; o cheio continua na lista. Sem isso o check-in sugeria o disco velho.
  try {
    const sw = lastDiskSwapFor_(email);
    if (sw && (!assets || !assets.lastUpdate || sw.at >= Date.parse(assets.lastUpdate))) {
      [sw.empty, sw.full].forEach(code => {
        if (code && !ssds.some(s => diskNorm_(s.code) === code)) ssds.push({ code: code, inUse: false });
      });
      ssds.forEach(s => { s.inUse = diskNorm_(s.code) === sw.empty; });
      ssds.sort((a, b) => (b.inUse ? 1 : 0) - (a.inUse ? 1 : 0));
    }
  } catch (err) {
    Logger.log('[getDriverSsdsByEmail_] troca de disco ignorada: ' + err);
  }
  return ssds;
}

/**
 * Retorna issues abertas/em-andamento de um driver.
 * Usado pelo driver-profile.html no card de Compliance.
 */
function getDriverVehicleIssues_(email) {
  if (!email) return [];
  const ss = masterSs_();   // v5.99
  const sheet = ss.getSheetByName(CONFIG.vehicleIssuesSheet);
  if (!sheet || sheet.getLastRow() < 2) return [];

  const idx = _vehicleIssueColumnsIdx(sheet);
  if (idx.email < 0) {
    Logger.log('⚠ getDriverVehicleIssues_: coluna Driver Email não encontrada');
    return [];
  }

  const data = sheet.getDataRange().getValues();
  const emailLower = email.toLowerCase();
  const issues = [];
  const get = (row, i) => i >= 0 ? row[i] : null;
  const isoDate = (v) => (v instanceof Date) ? v.toISOString() : null;

  for (let i = 1; i < data.length; i++) {
    const rowEmail = get(data[i], idx.email);
    if (!rowEmail || String(rowEmail).toLowerCase() !== emailLower) continue;

    issues.push({
      id: get(data[i], idx.id),
      created: isoDate(get(data[i], idx.created)),
      severity: get(data[i], idx.severity) || '',
      category: String(get(data[i], idx.category) || '').toLowerCase(),  // v5.14.1
      description: get(data[i], idx.description) || '',
      stopDate: isoDate(get(data[i], idx.stopDate)),
      serviceStatus: get(data[i], idx.serviceStatus) || '',
      expectedEndDate: isoDate(get(data[i], idx.expectedEnd)),
      endStatus: get(data[i], idx.endStatus) || '',
      resolvedDate: isoDate(get(data[i], idx.resolvedDate)),
      lastUpdate: isoDate(get(data[i], idx.lastUpdate)),
      updatedBy: get(data[i], idx.updatedBy) || '',
    });
  }

  // Ordena: abertas primeiro, depois mais recente primeiro
  issues.sort((a, b) => {
    const aOpen = a.serviceStatus !== 'finished' || a.endStatus === 'awaiting_payment';
    const bOpen = b.serviceStatus !== 'finished' || b.endStatus === 'awaiting_payment';
    if (aOpen !== bOpen) return aOpen ? -1 : 1;
    if (!a.created) return 1;
    if (!b.created) return -1;
    return b.created.localeCompare(a.created);
  });

  return issues;
}


// ================================================================
// v5.14: SAVE VEHICLE ISSUE (cria nova linha — driver não atualiza)
// ================================================================

/**
 * Cria uma nova entrada na aba Vehicle Issues Tracking.
 * Cada incidente vira uma linha. Atualizações futuras são feitas
 * por gerentes via dashboard (TODO: ainda não temos UI de update).
 *
 * Espera no payload:
 *   driverEmail, driverName, country, severity, description (do check-in)
 *   stopDate (date string 'yyyy-MM-dd')
 *   serviceStatus ('not_started' | 'in_progress' | 'finished')
 *   expectedEndDate (date string opcional)
 *   endStatus ('picked_up' | 'awaiting_payment' | '')
 */
function saveVehicleIssue_(data) {
  const sheet = ensureVehicleIssuesSheet_();
  const idx = _vehicleIssueColumnsIdx(sheet);
  const lastCol = sheet.getLastColumn();
  const now = new Date();

  // ID único: timestamp + 4 chars random
  const issueId = 'VI-' + now.getTime().toString(36).toUpperCase() +
    '-' + Math.random().toString(36).substring(2, 6).toUpperCase();

  const stopDate = data.stopDate ? new Date(data.stopDate + 'T12:00:00') : '';
  const expectedEndDate = data.expectedEndDate ? new Date(data.expectedEndDate + 'T12:00:00') : '';
  const resolvedDate = (data.serviceStatus === 'finished') ? now : '';

  // Constrói row na ordem correta de acordo com o lookup dinâmico
  // (resiliente caso alguém reordene colunas no futuro)
  const row = new Array(lastCol).fill('');
  const setIf = (i, v) => { if (i >= 0 && i < lastCol) row[i] = v; };

  setIf(idx.id, issueId);
  setIf(idx.created, now);
  setIf(idx.email, data.driverEmail || '');
  setIf(idx.name, data.driverName || '');
  setIf(idx.country, data.country || '');
  setIf(idx.severity, data.severity || '');
  setIf(idx.category, data.category || '');             // v5.14.1
  setIf(idx.description, data.description || '');
  setIf(idx.stopDate, stopDate);
  setIf(idx.serviceStatus, data.serviceStatus || '');
  setIf(idx.expectedEnd, expectedEndDate);
  setIf(idx.endStatus, data.endStatus || '');
  setIf(idx.resolvedDate, resolvedDate);
  setIf(idx.lastUpdate, now);
  setIf(idx.updatedBy, data.driverEmail || '');

  sheet.appendRow(row);

  Logger.log('Vehicle issue criada: ' + issueId + ' driver=' + data.driverEmail + ' category=' + data.category);
  return { mode: 'created', message: 'Issue registrada', id: issueId };
}


// ================================================================
// FUNÇÕES INTERNAS
// ================================================================

function ensureSheetsExist() {
  // v5.71: roda em TODO doPost, mas as abas existem há dezenas de versões.
  // Confere uma vez a cada 6h em vez de cobrar o custo de cada motorista
  // que bate o ponto de manhã.
  const cache = CacheService.getScriptCache();
  if (cache.get('sheets_exist_ok_v571')) return;

  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);

  if (!ss.getSheetByName(CONFIG.checkinSheet)) {
    const sheet = ss.insertSheet(CONFIG.checkinSheet);
    sheet.appendRow([
      'Timestamp', 'Date', 'Driver Name', 'Driver Email', 'Country',
      'Origin Lat', 'Origin Lng', 'Origin Address', 'Origin Method',
      'Dest Center Lat', 'Dest Center Lng', 'Dest Area Description', 'Dest Radius Km',
      'Vehicle Status', 'Vehicle Issue', 'Notes',
      'Origin→Area Center Km', 'Origin→Area Edge Km',
      'Base→Area Center Km', 'Base→Area Edge Km',
      // v5: colunas de checkout
      'Checkout Timestamp', 'Checkout Lat', 'Checkout Lng',
      'TKM Mapped', 'Total KM Driven', 'Checkout Notes', 'Has Checkin'
    ]);
    sheet.getRange(1, 1, 1, 27).setFontWeight('bold').setBackground('#f0f0f0');
    sheet.setFrozenRows(1);
  } else {
    // Aba já existe — verifica se as colunas de checkout (v5) existem; se não, adiciona
    ensureCheckoutColumns(ss.getSheetByName(CONFIG.checkinSheet));
  }

  if (!ss.getSheetByName(CONFIG.baseSheet)) {
    const sheet = ss.insertSheet(CONFIG.baseSheet);
    sheet.appendRow([
      'Timestamp', 'Driver Email', 'Driver Name', 'Base Type',
      'Base Address', 'Base Lat', 'Base Lng', 'Country', 'Notes'
    ]);
    sheet.getRange(1, 1, 1, 9).setFontWeight('bold').setBackground('#f0f0f0');
    sheet.setFrozenRows(1);
  }

  try { cache.put('sheets_exist_ok_v571', '1', 21600); } catch (e) {}
}

function calcDistanceKm(lat1, lng1, lat2, lng2) {
  if (!lat1 || !lat2) return '';
  const R = 6371;
  const dLat = (lat2 - lat1) * Math.PI / 180;
  const dLng = (lng2 - lng1) * Math.PI / 180;
  const a = Math.sin(dLat/2) ** 2 +
            Math.cos(lat1 * Math.PI / 180) * Math.cos(lat2 * Math.PI / 180) *
            Math.sin(dLng/2) ** 2;
  return Math.round(2 * R * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a)) * 10) / 10;
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}


// ================================================================
// EMAIL AUTOMATION (v4)
// ================================================================

/**
 * Envia email diário com drivers sem check-in recente + vehicle issues.
 * Rodada automaticamente via trigger diário às 9h.
 */
function sendDailyReport() {
  const r = buildDailyReport_();

  // Se não tem nada pra reportar e config manda pular, não envia
  if (EMAIL_CONFIG.skipEmptyDailyReports && r.empty) {
    Logger.log('Nenhum alerta. Pulando email diário.');
    return;
  }

  MailApp.sendEmail({
    to: EMAIL_CONFIG.recipients,
    subject: r.subject,
    htmlBody: r.html,
  });

  Logger.log('Email diário enviado: ' + r.subject);
}

/**
 * v5.99: monta assunto + HTML do diário LATAM (usado pelo envio e pela prévia
 * ?action=previewDailyReport, que NÃO envia). empty = nada pra reportar.
 */
function buildDailyReport_() {
  const data = getDashboardData(7);
  const drivers = data.drivers;
  const bases = data.bases;
  const checkins = data.lastCheckins;

  // Drivers ativos (só pros ativos, não PMO)
  // v5.84: getDashboardData agora traz quem está de férias — fora das contagens/alertas
  // v5.99: EUA/Canadá saem daqui — têm relatório próprio em inglês (sendNaDailyReport, ~12h30 NJ desde a v6.11).
  //        Não-campo (isNonFieldEmail_) também fora: nunca faz check-in.
  const activeDrivers = drivers.filter(d => d.email && !isVacationSituation_(d.situation) &&
    !isNaCountry_(d.country) && !isNonFieldEmail_(d.email));

  // Drivers sem check-in há mais de X horas (threshold configurável)
  const missingDrivers = [];
  const criticalIssues = [];
  const minorIssues = [];

  const now = Date.now();
  activeDrivers.forEach(d => {
    const checkin = checkins[d.email];
    if (!checkin) {
      missingDrivers.push({ ...d, hoursAgo: null, reason: 'Nunca fez check-in' });
    } else {
      const hoursAgo = (now - checkin.timestamp.getTime()) / 3600000;
      if (hoursAgo > EMAIL_CONFIG.missingThresholdHours) {
        missingDrivers.push({ ...d, hoursAgo: Math.round(hoursAgo), reason: Math.round(hoursAgo) + 'h sem update' });
      }

      if (checkin.vehicleStatus === 'Critical Issue') {
        criticalIssues.push({ ...d, issue: checkin.vehicleIssue || 'Não especificado', notes: checkin.notes });
      } else if (checkin.vehicleStatus === 'Minor Issue') {
        minorIssues.push({ ...d, issue: checkin.vehicleIssue || 'Não especificado', notes: checkin.notes });
      }
    }
  });

  // Monta HTML
  const html = buildDailyEmailHtml({
    missingDrivers,
    criticalIssues,
    minorIssues,
    totalDrivers: activeDrivers.length,
  });

  const subject = buildDailySubject(missingDrivers.length, criticalIssues.length, minorIssues.length);
  const empty = missingDrivers.length === 0 && criticalIssues.length === 0 && minorIssues.length === 0;
  return { subject: subject, html: html, empty: empty };
}

function buildDailySubject(missing, critical, minor) {
  const parts = [];
  if (critical > 0) parts.push('🔴 ' + critical + ' crítico' + (critical > 1 ? 's' : ''));
  if (missing > 0) parts.push('⚠ ' + missing + ' sem check-in');
  if (minor > 0) parts.push('🟡 ' + minor + ' alerta' + (minor > 1 ? 's' : ''));

  const date = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM');
  return '[LATAM Daily ' + date + '] ' + (parts.length > 0 ? parts.join(' · ') : 'Tudo OK');
}

function buildDailyEmailHtml(data) {
  const { missingDrivers, criticalIssues, minorIssues, totalDrivers } = data;
  const date = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM/yyyy');

  let html = '<div style="font-family:Arial,sans-serif;max-width:640px;margin:0 auto;color:#1A202C;">';

  // Header
  html += '<div style="background:linear-gradient(135deg,#2C5282,#4A9FE0);color:white;padding:20px;border-radius:8px 8px 0 0;">';
  html += '<h1 style="margin:0;font-size:18px;">Street View LATAM · Relatório Diário</h1>';
  html += '<p style="margin:6px 0 0;font-size:13px;opacity:0.85;">' + date + ' · ' + totalDrivers + ' drivers ativos</p>';
  html += '</div>';

  html += '<div style="background:white;padding:20px;border:1px solid #E2E8F0;border-top:none;border-radius:0 0 8px 8px;">';

  // Critical issues
  if (criticalIssues.length > 0) {
    html += '<h2 style="color:#991B1B;font-size:14px;margin:0 0 10px;">🔴 Issues críticos (' + criticalIssues.length + ')</h2>';
    html += '<div style="background:#FEF2F2;border-left:3px solid #EF4444;padding:12px;margin-bottom:16px;border-radius:4px;">';
    criticalIssues.forEach(d => {
      html += '<div style="margin-bottom:10px;">';
      html += '<strong style="color:#991B1B;">' + d.name + '</strong> <span style="color:#64748B;font-size:12px;">(' + d.country + ')</span><br>';
      html += '<span style="font-size:13px;">Problema: ' + escapeHtmlEmail(d.issue) + '</span>';
      if (d.notes) html += '<br><span style="font-size:12px;color:#475569;font-style:italic;">"' + escapeHtmlEmail(d.notes) + '"</span>';
      html += '</div>';
    });
    html += '</div>';
  }

  // Missing check-ins
  if (missingDrivers.length > 0) {
    html += '<h2 style="color:#92400E;font-size:14px;margin:0 0 10px;">⚠ Sem check-in há ' + EMAIL_CONFIG.missingThresholdHours + 'h+ (' + missingDrivers.length + ')</h2>';
    html += '<table style="width:100%;border-collapse:collapse;font-size:13px;margin-bottom:16px;">';
    html += '<thead><tr style="background:#FEF3C7;"><th style="text-align:left;padding:8px;">Driver</th><th style="text-align:left;padding:8px;">País</th><th style="text-align:left;padding:8px;">Status</th></tr></thead>';
    html += '<tbody>';
    missingDrivers.forEach((d, i) => {
      const bg = i % 2 === 0 ? '#FFFBEB' : 'white';
      html += '<tr style="background:' + bg + ';">';
      html += '<td style="padding:8px;border-bottom:1px solid #FDE68A;"><strong>' + d.name + '</strong></td>';
      html += '<td style="padding:8px;border-bottom:1px solid #FDE68A;color:#64748B;">' + d.country + '</td>';
      html += '<td style="padding:8px;border-bottom:1px solid #FDE68A;color:#92400E;">' + d.reason + '</td>';
      html += '</tr>';
    });
    html += '</tbody></table>';
  }

  // Minor issues
  if (minorIssues.length > 0) {
    html += '<h2 style="color:#854F0B;font-size:14px;margin:0 0 10px;">🟡 Alertas menores (' + minorIssues.length + ')</h2>';
    html += '<ul style="font-size:13px;padding-left:20px;margin-bottom:16px;">';
    minorIssues.forEach(d => {
      html += '<li style="margin-bottom:6px;"><strong>' + d.name + '</strong> <span style="color:#64748B;">(' + d.country + ')</span>: ' + escapeHtmlEmail(d.issue) + '</li>';
    });
    html += '</ul>';
  }

  if (missingDrivers.length === 0 && criticalIssues.length === 0 && minorIssues.length === 0) {
    html += '<div style="text-align:center;padding:30px 20px;">';
    html += '<div style="font-size:36px;">✅</div>';
    html += '<p style="margin:10px 0 0;color:#16A34A;font-weight:600;">Tudo em ordem</p>';
    html += '<p style="color:#64748B;font-size:13px;margin:4px 0 0;">Todos os drivers fizeram check-in recente e sem issues.</p>';
    html += '</div>';
  }

  // Button
  html += '<div style="text-align:center;margin-top:20px;">';
  html += '<a href="' + EMAIL_CONFIG.dashboardUrl + '" style="display:inline-block;background:#2C5282;color:white;padding:10px 20px;text-decoration:none;border-radius:6px;font-weight:600;font-size:13px;">Abrir dashboard →</a>';
  html += '</div>';

  // Footer
  html += '<div style="text-align:center;margin-top:20px;padding-top:16px;border-top:1px solid #E2E8F0;">';
  html += '<p style="font-size:11px;color:#94A3B8;margin:0;">Aceolution do Brasil · Relatório automático diário</p>';
  html += '</div>';

  html += '</div></div>';
  return html;
}

/**
 * Envia email semanal com resumo geral da operação.
 * Rodada automaticamente via trigger toda segunda às 9h.
 */
function sendWeeklyReport() {
  const r = buildWeeklyReport_();
  MailApp.sendEmail({
    to: EMAIL_CONFIG.recipients,
    subject: r.subject,
    htmlBody: r.html,
  });
  Logger.log('Email semanal enviado');
}

/**
 * ▶ Rodar no editor: monta o relatório semanal SEM enviar e loga a tabela de Hotel Mode por país.
 * Pra ver o e-mail renderizado: ?action=previewWeeklyReport no Web App (também não envia nada).
 */
function previewWeeklyReport() {
  const r = buildWeeklyReport_();
  r.hmByCountry.forEach(c => Logger.log('[Weekly HM] ' + c.country + ': ' +
    (c.hotelModePct == null ? '—' : Math.round(c.hotelModePct * 100) + '%') + ' · motoristas no mês ' + c.activeDrivers +
    ' · ' + (c.source === 'bases' ? 'bases do app' : 'aba') + ' no mês ' + c.month + '/' + c.year));   // v5.99: fonte
  Logger.log('[Weekly] prévia montada, NADA enviado · assunto: ' + r.subject + ' · ' + r.html.length + ' chars');
  return r.subject;
}

/** Monta assunto + HTML do relatório semanal (usado pelo envio e pela prévia). */
function buildWeeklyReport_() {
  const data = getDashboardData(7);
  let hmByCountry = getHotelModeByCountry();   // v5.99: let — pode virar o cálculo pelas bases (aba parada)
  const ctsGoals = getCtsGoals();

  const drivers = data.drivers;
  const bases = data.bases;
  const checkins = data.lastCheckins;
  // v5.84: getDashboardData agora traz quem está de férias — fora das contagens/alertas
  // v5.99: EUA/Canadá saem daqui — têm semanal próprio em inglês (sendNaWeeklyReport, segunda ~12h30 NJ desde a v6.11).
  //        Não-campo (isNonFieldEmail_) também fora.
  const activeDrivers = drivers.filter(d => d.email && !isVacationSituation_(d.situation) &&
    !isNaCountry_(d.country) && !isNonFieldEmail_(d.email));

  // Métricas
  const now = Date.now();
  const withCheckin7d = activeDrivers.filter(d => {
    const ci = checkins[d.email];
    return ci && (now - ci.timestamp.getTime()) < 7 * 86400000;
  }).length;

  const hotelMode = activeDrivers.filter(d => {
    const b = bases[d.email];
    return b && b.type === 'Hotel';
  }).length;

  // Economia total
  let savingsTotal = 0;
  const driversWithSavings = [];
  activeDrivers.forEach(d => {
    const b = bases[d.email];
    const ci = checkins[d.email];
    if (b && b.type === 'Hotel' && d.homeLat && d.homeLng && ci && ci.destLat) {
      const distHome = haversineKm(d.homeLat, d.homeLng, ci.destLat, ci.destLng);
      const distBase = haversineKm(b.lat, b.lng, ci.destLat, ci.destLng);
      const radius = ci.destRadius || 0;
      const savings = Math.max(0, distHome - radius) - Math.max(0, distBase - radius);
      if (savings > 0) {
        savingsTotal += savings;
        driversWithSavings.push({ ...d, savingsKm: Math.round(savings * 10) / 10 });
      }
    }
  });

  const topSavings = driversWithSavings.sort((a, b) => b.savingsKm - a.savingsKm).slice(0, 5);

  // v5.99: Hotel Mode por país. O mês do bloco mensal da aba DASHBOARD é escolhido À MÃO na planilha
  // e ficou parado em set/2026 — em dez/2026 o e-mail ainda mostrava setembro (o parser lia certo;
  // a aba é que não anda). Mês de referência = mês de ontem (segunda dia 1 → o mês que acabou de
  // fechar). Aba com mais de 1 mês de atraso → calcula das bases do app e o rodapé diz a fonte.
  const refDay = new Date(now - 86400000);
  const refM = Number(Utilities.formatDate(refDay, 'America/Sao_Paulo', 'MM'));
  const refY = Number(Utilities.formatDate(refDay, 'America/Sao_Paulo', 'yyyy'));
  const tabRef = (hmByCountry || []).find(c => c.month && c.year);
  if (!tabRef || tabRef.year * 12 + tabRef.month < refY * 12 + refM - 1) {
    try {
      const calc = hotelModeByCountryFromBases_(activeDrivers, refM, refY);
      if (calc.length) {
        calc.forEach(c => { c.staleTab = tabRef ? { month: tabRef.month, year: tabRef.year } : null; });
        hmByCountry = calc;
      }
    } catch (e) { Logger.log('[Weekly HM] cálculo pelas bases falhou, fica a aba DASHBOARD: ' + e); }
  }

  // CTS do mês mais recente
  const periods = [...new Set(ctsGoals.map(g => g.period))].sort((a, b) => {
    const [ma, ya] = a.split('.').map(Number);
    const [mb, yb] = b.split('.').map(Number);
    return (yb - ya) || (mb - ma);
  });
  // v5.99: mês que acabou de virar (dia 1–2) ainda está com 0 TKM em todo país → mostra o último mês com TKM feito
  const latestPeriod = periods.find(p => ctsGoals.some(g => g.period === p && g.achieved > 0)) || periods[0];
  const ctsCurrentMonth = ctsGoals.filter(g => g.period === latestPeriod && !isNaCountry_(g.country));

  const html = buildWeeklyEmailHtml({
    totalDrivers: activeDrivers.length,
    withCheckin7d,
    hotelMode,
    savingsTotal: Math.round(savingsTotal),
    topSavings,
    hmByCountry,
    ctsCurrentMonth,
    latestPeriod,
  });

  const date = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM');
  const subject = '[LATAM Weekly] Resumo da semana · ' + date;
  return { subject: subject, html: html, hmByCountry: hmByCountry };
}

function buildWeeklyEmailHtml(data) {
  const { totalDrivers, withCheckin7d, hotelMode, savingsTotal, topSavings, hmByCountry, ctsCurrentMonth, latestPeriod } = data;
  const date = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM/yyyy');
  const pct = totalDrivers > 0 ? Math.round((hotelMode / totalDrivers) * 100) : 0;

  let html = '<div style="font-family:Arial,sans-serif;max-width:680px;margin:0 auto;color:#1A202C;">';

  // Header
  html += '<div style="background:linear-gradient(135deg,#2C5282,#4A9FE0);color:white;padding:24px;border-radius:8px 8px 0 0;">';
  html += '<h1 style="margin:0;font-size:20px;">Street View LATAM · Weekly Report</h1>';
  html += '<p style="margin:6px 0 0;font-size:13px;opacity:0.85;">Semana fechada em ' + date + '</p>';
  html += '</div>';

  html += '<div style="background:white;padding:24px;border:1px solid #E2E8F0;border-top:none;">';

  // Scorecards
  html += '<table style="width:100%;border-collapse:separate;border-spacing:8px;margin-bottom:20px;"><tr>';
  html += weeklyCardHtml(t_pt('scActiveDrivers', 'DRIVERS ATIVOS'), totalDrivers, withCheckin7d + ' com check-in na semana', '#2C5282');
  html += weeklyCardHtml('EM HOTEL MODE', hotelMode, pct + '% do total', '#4A9FE0');
  html += weeklyCardHtml('ECONOMIA TOTAL', savingsTotal.toLocaleString() + ' km', 'km/dia evitados', '#16A34A');
  html += '</tr></table>';

  // Hotel Mode por país — v5.97: bloco "Analysis per Month" da aba DASHBOARD (mês escolhido na planilha).
  // Antes lia a coluna por posição e mostrava a contagem de motoristas ×100 (Brasil 3.100%).
  const isSum = c => String(c.country).trim().toUpperCase() === 'SUM';
  const hmRows = (hmByCountry || []).filter(c => !isSum(c) && !isNaCountry_(c.country));   // v5.99: NA tem relatório próprio
  const hmSum = (hmByCountry || []).find(isSum);
  if (hmRows.length > 0) {
    const MES = ['jan', 'fev', 'mar', 'abr', 'mai', 'jun', 'jul', 'ago', 'set', 'out', 'nov', 'dez'];
    const ref = hmRows[0];
    const period = ref.month ? MES[ref.month - 1] + (ref.year ? '/' + ref.year : '') : '';
    const fromBases = ref.source === 'bases';   // v5.99: aba DASHBOARD parada → calculado das bases do app
    const stale = ref.staleTab && ref.staleTab.month ? MES[ref.staleTab.month - 1] + '/' + ref.staleTab.year : '';
    const td = 'padding:8px;border-bottom:1px solid #F1F5F9;';
    const hmCell = (v, extra) => {
      if (v == null) return '<td style="' + td + 'text-align:right;color:#94A3B8;' + (extra || '') + '">—</td>';
      const p = Math.round(v * 100);
      const color = p >= 70 ? '#16A34A' : (p >= 40 ? '#F59E0B' : '#EF4444');
      return '<td style="' + td + 'text-align:right;' + (extra || '') + '"><strong style="color:' + color + ';">' + p + '%</strong></td>';
    };
    const drvCell = (v, extra) => '<td style="' + td + 'text-align:right;color:#64748B;' + (extra || '') + '">' + (v == null ? '—' : v) + '</td>';
    html += '<h2 style="color:#1A365D;font-size:15px;margin:20px 0 10px;">Hotel Mode por país' + (period ? ' · ' + period : '') + '</h2>';
    html += '<table style="width:100%;border-collapse:collapse;font-size:13px;margin-bottom:6px;">';
    html += '<thead><tr style="background:#F8FAFC;">';
    html += '<th style="text-align:left;padding:8px;border-bottom:1px solid #E2E8F0;">País</th>';
    html += '<th style="text-align:right;padding:8px;border-bottom:1px solid #E2E8F0;">' + (fromBases ? 'Motoristas ativos' : 'Motoristas no mês') + '</th>';
    if (fromBases) html += '<th style="text-align:right;padding:8px;border-bottom:1px solid #E2E8F0;">Em hotel mode</th>';
    html += '<th style="text-align:right;padding:8px;border-bottom:1px solid #E2E8F0;">Hotel Mode%</th>';
    html += '</tr></thead><tbody>';
    hmRows.forEach(c => {
      html += '<tr><td style="' + td + '"><strong>' + c.country + '</strong></td>' + drvCell(c.activeDrivers) +
              (fromBases ? drvCell(c.hotelDrivers) : '') + hmCell(c.hotelModePct) + '</tr>';
    });
    if (hmSum) {
      const top = 'border-top:2px solid #E2E8F0;';
      html += '<tr><td style="' + td + top + '"><strong>Total LATAM</strong></td>' + drvCell(hmSum.activeDrivers, top) +
              (fromBases ? drvCell(hmSum.hotelDrivers, top) : '') + hmCell(hmSum.hotelModePct, top) + '</tr>';
    }
    html += '</tbody></table>';
    if (fromBases) {
      html += '<p style="font-size:11px;color:#64748B;margin:0 0 20px;">Fonte: bases cadastradas no app (aba Driver Base Location) — conta como hotel mode quem teve base Hotel em algum momento de ' +
              period + '. A aba DASHBOARD da Mastersheet está parada' + (stale ? ' em ' + stale : '') + ' (o mês de lá é escolhido à mão).</p>';
    } else {
      html += '<p style="font-size:11px;color:#64748B;margin:0 0 20px;">Fonte: aba DASHBOARD da Mastersheet, bloco mensal' + (period ? ' (' + period + ')' : '') +
              '. O card "Em hotel mode" lá em cima é outra conta: quem tem base tipo Hotel no app hoje.</p>';
    }
  }

  // CTS
  if (ctsCurrentMonth.length > 0) {
    html += '<h2 style="color:#1A365D;font-size:15px;margin:20px 0 10px;">CTS Goal vs Achieved · ' + latestPeriod + '</h2>';
    ctsCurrentMonth.forEach(g => {
      const pctV = g.ctsGoal > 0 ? Math.round((g.achieved / g.ctsGoal) * 100) : 0;
      const color = pctV >= 80 ? '#16A34A' : (pctV >= 40 ? '#F59E0B' : '#EF4444');
      const fillWidth = Math.min(100, pctV);
      html += '<div style="margin-bottom:12px;">';
      html += '<div style="display:flex;justify-content:space-between;margin-bottom:4px;">';
      html += '<strong style="font-size:13px;">' + g.country + '</strong>';
      html += '<span style="color:' + color + ';font-weight:700;font-size:13px;">' + pctV + '%</span>';
      html += '</div>';
      html += '<div style="background:#E2E8F0;height:6px;border-radius:3px;overflow:hidden;">';
      html += '<div style="background:' + color + ';height:100%;width:' + fillWidth + '%;"></div>';
      html += '</div>';
      html += '<div style="font-size:11px;color:#64748B;margin-top:3px;">' + Math.round(g.achieved).toLocaleString() + ' / ' + Math.round(g.ctsGoal).toLocaleString() + ' · faltam ' + Math.round(g.tkmPending).toLocaleString() + ' TKM</div>';
      html += '</div>';
    });
  }

  // Top savings
  if (topSavings.length > 0) {
    html += '<h2 style="color:#1A365D;font-size:15px;margin:20px 0 10px;">Top 5 economia hotel mode</h2>';
    html += '<ol style="font-size:13px;padding-left:20px;">';
    topSavings.forEach(d => {
      html += '<li style="margin-bottom:6px;"><strong>' + d.name + '</strong> <span style="color:#64748B;">(' + d.country + ')</span> · <strong style="color:#16A34A;">+' + d.savingsKm + ' km</strong></li>';
    });
    html += '</ol>';
  }

  // Button
  html += '<div style="text-align:center;margin-top:24px;">';
  html += '<a href="' + EMAIL_CONFIG.dashboardUrl + '" style="display:inline-block;background:#2C5282;color:white;padding:12px 24px;text-decoration:none;border-radius:6px;font-weight:600;font-size:14px;">Abrir dashboard completo →</a>';
  html += '</div>';

  html += '<div style="text-align:center;margin-top:20px;padding-top:16px;border-top:1px solid #E2E8F0;">';
  html += '<p style="font-size:11px;color:#94A3B8;margin:0;">Aceolution do Brasil · Relatório automático semanal (toda segunda 9h)</p>';
  html += '</div>';

  html += '</div></div>';
  return html;
}

function weeklyCardHtml(label, value, sub, color) {
  let html = '<td style="background:#F8FAFC;border-left:3px solid ' + color + ';border-radius:6px;padding:14px;vertical-align:top;">';
  html += '<div style="font-size:10px;color:#64748B;letter-spacing:0.5px;text-transform:uppercase;font-weight:600;">' + label + '</div>';
  html += '<div style="font-size:24px;font-weight:700;color:#1A365D;margin:4px 0;">' + value + '</div>';
  html += '<div style="font-size:11px;color:#64748B;">' + sub + '</div>';
  html += '</td>';
  return html;
}

function haversineKm(lat1, lng1, lat2, lng2) {
  const R = 6371;
  const dLat = (lat2 - lat1) * Math.PI / 180;
  const dLng = (lng2 - lng1) * Math.PI / 180;
  const a = Math.sin(dLat/2) ** 2 +
            Math.cos(lat1 * Math.PI / 180) * Math.cos(lat2 * Math.PI / 180) *
            Math.sin(dLng/2) ** 2;
  return 2 * R * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
}

function escapeHtmlEmail(s) {
  if (!s) return '';
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

// Placeholder pra i18n do email (por enquanto só PT, fácil de extender depois)
function t_pt(key, fallback) { return fallback; }


// ================================================================
// v5.99: HOTEL MODE POR PAÍS PELAS BASES DO APP (fallback do semanal LATAM)
// ================================================================

/**
 * v5.99: Hotel Mode por país no mês M/Y calculado das bases do app (aba Driver Base Location,
 * histórico append-only), pro relatório semanal quando o bloco mensal da aba DASHBOARD está parado.
 * Motorista conta como hotel mode no mês se a base que valia no começo do mês era Hotel ou se ele
 * cadastrou base Hotel durante o mês (mesma definição de "hotel" do card EM HOTEL MODE e do
 * /cts-data: base tipo Hotel). Denominador = os motoristas passados (LATAM ativos hoje).
 * Mesmo formato do parseHotelModeByCountry_ (+ hotelDrivers, source: 'bases') e linha SUM no fim.
 */
function hotelModeByCountryFromBases_(drivers, month, year) {
  const sheet = SpreadsheetApp.openById(CONFIG.spreadsheetId).getSheetByName(CONFIG.baseSheet);
  // v5.99: aba de bases sumiu/renomeada/vazia → [] (o semanal fica com a aba DASHBOARD em vez de 0% em todo país)
  if (!sheet || sheet.getLastRow() < 2) return [];
  const start = new Date(year, month - 1, 1).getTime(), end = new Date(year, month, 1).getTime();
  const hist = {};   // email → { beforeTs, beforeHotel, inMonth }
  if (sheet && sheet.getLastRow() > 1) {
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      const ts = data[i][0];
      const em = String(data[i][1] || '').trim().toLowerCase();
      if (!em || !(ts instanceof Date)) continue;
      const t = ts.getTime();
      const hotel = /hotel/i.test(String(data[i][3] || ''));
      const h = hist[em] || (hist[em] = { beforeTs: -1, beforeHotel: false, inMonth: false });
      if (t < start) { if (t > h.beforeTs) { h.beforeTs = t; h.beforeHotel = hotel; } }
      else if (t < end && hotel) h.inMonth = true;
    }
  }
  const by = {};
  (drivers || []).forEach(d => {
    const country = String(d.country || '').trim();
    if (!country) return;
    const h = hist[String(d.email || '').trim().toLowerCase()];
    const c = by[country] || (by[country] = { n: 0, hotel: 0 });
    c.n++;
    if (h && (h.beforeHotel || h.inMonth)) c.hotel++;
  });
  const row = (country, c) => ({
    country: country, activeDrivers: c.n, hotelDrivers: c.hotel, hotelModePct: c.n ? c.hotel / c.n : null,
    month: month, year: year, source: 'bases',
  });
  const out = Object.keys(by).sort((a, b) => a.localeCompare(b)).map(k => row(k, by[k]));
  if (out.length) {
    const tot = { n: 0, hotel: 0 };
    Object.keys(by).forEach(k => { tot.n += by[k].n; tot.hotel += by[k].hotel; });
    out.push(row('SUM', tot));
  }
  return out;
}


// ================================================================
// v5.99: RELATÓRIOS DA AMÉRICA DO NORTE (EUA + Canadá) — em inglês
// ----------------------------------------------------------------
// Diário (todo dia) e semanal (segunda) às ~12h30 America/New_York (escritório em Nova Jersey; era 10h30 até a v6.10),
// pra EMAIL_CONFIG.naRecipients / Script Property NA_REPORT_RECIPIENTS. Gatilhos:
// setupNaReportTriggers() (o setupEmailTriggers também chama). Prévias sem envio:
// ?action=previewNaDailyReport e ?action=previewNaWeeklyReport.
// Horário no fuso LOCAL de cada motorista (naTimeZone_ pela área do último check-in, senão a casa).
// Distância em MILHAS: o checkout dos EUA/Canadá já grava milhas no "Total KM Driven" — nunca tratar como km.
// Sem CTS pra NA ainda → nada de metas/Hotel Mode por país, só uma linha avisando.
// Os relatórios LATAM (sendDailyReport/sendWeeklyReport) deixaram de incluir NA.
// ================================================================

const NA_MON_ = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const NA_DOW_ = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
const NA_DNM_REASON_ = { weather: 'weather', mech: 'mechanical', tech: 'technical', disks: 'disks', personal: 'personal', travel: 'travel', other: 'other' };
const NA_FONT_ = "-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Helvetica,Arial,sans-serif";

/**
 * v6.11: horário dos relatórios NA (hora de Nova Jersey). Script Property NA_REPORT_TIME ("12:30", 24h)
 * > EMAIL_CONFIG.naReportHour/naReportMinute. label = "12:30 PM" (vai no rodapé dos e-mails).
 * O gatilho guarda a hora dele: trocou aqui → rodar setupNaReportTriggers() no editor.
 */
function naReportTime_() {
  let h = EMAIL_CONFIG.naReportHour, m = EMAIL_CONFIG.naReportMinute;
  let p = '';
  try { p = String(PropertiesService.getScriptProperties().getProperty('NA_REPORT_TIME') || '').trim(); } catch (e) {}
  const mm = p.match(/^(\d{1,2})(?:[:h](\d{2}))?$/i);
  if (mm && +mm[1] <= 23 && +(mm[2] || 0) <= 59) { h = +mm[1]; m = +(mm[2] || 0); }
  const h12 = h % 12 === 0 ? 12 : h % 12;
  return { h: h, m: m, label: h12 + ':' + (m < 10 ? '0' : '') + m + (h < 12 ? ' AM' : ' PM') };
}

/** Destinatários NA: Script Property NA_REPORT_RECIPIENTS > EMAIL_CONFIG.naRecipients > EMAIL_CONFIG.recipients. */
function naReportRecipients_() {
  let p = '';
  try { p = String(PropertiesService.getScriptProperties().getProperty('NA_REPORT_RECIPIENTS') || '').trim(); } catch (e) {}
  return p || EMAIL_CONFIG.naRecipients || EMAIL_CONFIG.recipients;
}

/**
 * v6.05: destinatários do DIÁRIO NA = os NA de sempre + a Script Property NA_DAILY_EXTRA
 * (e-mails separados por vírgula). Quem está só no NA_DAILY_EXTRA recebe o diário e mais nada
 * (nem o semanal, nem pausa/troca de VID/disco). Sem repetir endereço.
 */
function naDailyRecipients_() {
  let extra = '';
  try { extra = String(PropertiesService.getScriptProperties().getProperty('NA_DAILY_EXTRA') || ''); } catch (e) {}
  const seen = {}, out = [];
  (naReportRecipients_() + ',' + extra).split(/[,;\s]+/).forEach(function (raw) {
    const em = raw.trim();
    if (!em || em.indexOf('@') < 1 || seen[em.toLowerCase()]) return;
    seen[em.toLowerCase()] = true;
    out.push(em);
  });
  return out.join(',');
}

/** ▶ Rodar no editor pra conferir quem recebe o quê (só mostra nos Registros, não manda nada). */
function showNaReportRecipients() {
  Logger.log('[NA] diário  → ' + naDailyRecipients_());
  Logger.log('[NA] semanal → ' + naReportRecipients_());
}

/** 'yyyy-MM-dd' no fuso tz. */
function naYmd_(d, tz) { return Utilities.formatDate(d, tz, 'yyyy-MM-dd'); }
/** 'yyyy-MM-dd' ± n dias (conta de calendário, sem fuso). */
function naAddDays_(ymd, n) {
  const p = ymd.split('-').map(Number);
  const d = new Date(Date.UTC(p[0], p[1] - 1, p[2] + n));
  return d.getUTCFullYear() + '-' + ('0' + (d.getUTCMonth() + 1)).slice(-2) + '-' + ('0' + d.getUTCDate()).slice(-2);
}
/** 'Dec 1' ou, com long, 'Tuesday, Dec 1, 2026'. Nomes fixos em inglês (não dependem do locale do script). */
function naDateLabel_(ymd, long) {
  const p = ymd.split('-').map(Number);
  const s = NA_MON_[p[1] - 1] + ' ' + p[2];
  return long ? NA_DOW_[new Date(Date.UTC(p[0], p[1] - 1, p[2])).getUTCDay()] + ', ' + s + ', ' + p[0] : s;
}
/** '8:05 AM' no fuso tz. */
function naClock_(d, tz) {
  const hm = Utilities.formatDate(d, tz, 'HH:mm').split(':');
  const h = Number(hm[0]);
  return (h % 12 || 12) + ':' + hm[1] + ' ' + (h < 12 ? 'AM' : 'PM');
}
function naAgo_(ms) {
  const h = ms / 3600000;
  if (h < 1) return 'less than 1 h ago';
  if (h < 36) return Math.round(h) + ' h ago';
  return Math.round(h / 24) + ' days ago';
}
/** 12,345 / 12,345.6 (separador fixo, sem depender de toLocaleString). */
function naNum_(n, dec) {
  const parts = (Number(n) || 0).toFixed(dec || 0).split('.');
  parts[0] = parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  return parts.join('.');
}
/** 'Los Angeles, CA' → 'CA' (sigla de estado/província no fim da cidade da HR). */
function naState_(city) {
  const m = String(city || '').match(/,\s*([A-Za-z]{2})\.?\s*$/);
  return m ? m[1].toUpperCase() : '';
}
/** 'Street, City, County, ST 12345, USA' → 'Street, City' (curto pra tabela). */
function naShortPlace_(s) {
  let t = String(s || '').split(',').map(x => x.trim()).filter(Boolean).slice(0, 2).join(', ');
  if (t.length > 48) t = t.slice(0, 47) + '…';
  return t;
}
/** Fuso do motorista: área do último check-in → casa (HR) → ET. */
function naDriverTz_(d, last) {
  const ok = v => { const n = typeof v === 'number' ? v : parseFloat(v); return isFinite(n) && n !== 0; };
  if (last && ok(last.destLat) && ok(last.destLng)) return naTimeZone_(d.country, last.destLat, last.destLng);
  if (ok(d.homeLat) && ok(d.homeLng)) return naTimeZone_(d.country, d.homeLat, d.homeLng);
  return naTimeZone_(d.country, null, null);
}
/** Milhas da linha: "Total KM Driven" do checkout (NA digita milhas); sem ele, odômetro fim − início se for plausível. */
function naRowMiles_(rec) {
  if (rec.miles > 0) return rec.miles;
  const diff = rec.odoEnd - rec.odoStart;
  return rec.odoStart > 0 && rec.odoEnd > 0 && diff > 0 && diff < 1500 ? diff : 0;
}
/** Horas check-in → checkout (0 se não fechou ou se o intervalo é absurdo). */
function naRowHours_(rec) {
  if (!rec.coTs || !rec.isCheckin) return 0;
  const h = (rec.coTs.getTime() - rec.ts.getTime()) / 3600000;
  return h > 0 && h < 20 ? h : 0;
}

/**
 * Motoristas NA ativos (sem férias, sem não-campo) + check-ins deles, numa leitura só da aba
 * Driver Daily Check-in. rows = linhas a partir de sinceMs (janela do relatório);
 * last = último CHECK-IN de cada um (qualquer data; "checkout sem check-in" não conta).
 */
function naReportData_(sinceMs) {
  const drivers = getDriversWithAddress(true).filter(d => d.email && isNaCountry_(d.country) &&
    !isVacationSituation_(d.situation) && !isNonFieldEmail_(d.email));
  const byEmail = {};
  drivers.forEach(d => { byEmail[String(d.email).trim().toLowerCase()] = d; });
  const last = {}, rows = [];
  const sheet = SpreadsheetApp.openById(CONFIG.spreadsheetId).getSheetByName(CONFIG.checkinSheet);
  if (drivers.length && sheet && sheet.getLastRow() > 1) {
    const nCols = Math.min(sheet.getLastColumn(), 35);
    const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, nCols).getValues();
    for (let i = 0; i < data.length; i++) {
      const r = data[i];
      const ts = r[0];
      if (!(ts instanceof Date)) continue;
      if (isTestCheckinTs_(ts)) continue;   // v6.06: check-in de teste não conta
      const em = String(r[3] || '').trim().toLowerCase();
      if (!byEmail[em]) continue;
      const rec = {
        email: em, ts: ts,
        isCheckin: String(r[26] || 'Yes') !== 'No',   // AA = 'No' → checkout sem check-in (ts = hora do checkout)
        destLat: r[9], destLng: r[10], destAddress: String(r[11] || ''),
        status: String(r[13] || ''), issue: String(r[14] || ''), notes: String(r[15] || ''),
        coTs: r[20] instanceof Date ? r[20] : null, miles: safeNumber(r[24]),
        odoStart: safeNumber(r[27]), odoEnd: safeNumber(r[30]),
        didMap: String(r[32] || ''), dnmReason: String(r[33] || ''),
      };
      if (rec.isCheckin && (!last[em] || ts > last[em].ts)) last[em] = rec;
      if (ts.getTime() >= sinceMs) rows.push(rec);
    }
  }
  const rowsBy = {};
  rows.forEach(r => { (rowsBy[r.email] = rowsBy[r.email] || []).push(r); });
  return { drivers: drivers, last: last, rowsBy: rowsBy };
}

// ---------- blocos de HTML (e-mail: tabelas + estilo inline) ----------
function naEmailShell_(o) {
  let h = '<div style="background:#F1F5F9;padding:24px 12px;font-family:' + NA_FONT_ + ';color:#0F172A;">';
  h += '<div style="max-width:720px;margin:0 auto;background:#FFFFFF;border:1px solid #E2E8F0;border-radius:12px;overflow:hidden;">';
  h += '<div style="background-color:#1A365D;background-image:linear-gradient(135deg,#1A365D 0%,#2C5282 55%,#4A9FE0 100%);color:#FFFFFF;padding:26px 28px 22px;">';
  h += '<div style="font-size:11px;letter-spacing:1.6px;text-transform:uppercase;font-weight:700;opacity:0.8;">Aceolution · Street View North America</div>';
  h += '<div style="font-size:22px;font-weight:700;margin-top:6px;line-height:1.25;">' + o.title + '</div>';
  h += '<div style="font-size:13px;margin-top:6px;opacity:0.9;">' + o.subtitle + '</div>';
  h += '</div>';
  h += '<div style="padding:22px 24px 6px;">' + o.body + '</div>';
  h += '<div style="text-align:center;padding:14px 24px 26px;"><a href="' + EMAIL_CONFIG.dashboardUrl +
       '" style="display:inline-block;background:#2C5282;color:#FFFFFF;padding:11px 22px;text-decoration:none;border-radius:8px;font-weight:600;font-size:13px;">Open the operations dashboard &rarr;</a></div>';
  h += '<div style="border-top:1px solid #E2E8F0;background:#F8FAFC;padding:14px 24px;font-size:11px;color:#64748B;line-height:1.6;">' + o.footer + '</div>';
  h += '</div></div>';
  return h;
}
function naKpis_(cards) {
  const w = Math.floor(100 / cards.length);
  let h = '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse;margin:0 0 6px;"><tr>';
  cards.forEach(c => {
    h += '<td width="' + w + '%" style="padding:0 4px;vertical-align:top;">' +
      '<div style="background:#F8FAFC;border:1px solid #E2E8F0;border-top:3px solid ' + c.color + ';border-radius:8px;padding:12px 12px 11px;">' +
      '<div style="font-size:10px;letter-spacing:0.8px;text-transform:uppercase;font-weight:700;color:#64748B;">' + c.label + '</div>' +
      '<div style="font-size:24px;font-weight:700;color:#1A365D;margin:5px 0 3px;line-height:1.1;white-space:nowrap;">' + c.value + '</div>' +
      '<div style="font-size:11px;color:#64748B;line-height:1.4;">' + c.sub + '</div></div></td>';
  });
  return h + '</tr></table>';
}
function naH2_(text, count, color) {
  return '<div style="margin:26px 0 10px;font-size:15px;font-weight:700;color:' + (color || '#1A365D') + ';">' + text +
    (count == null ? '' : ' <span style="display:inline-block;margin-left:4px;padding:1px 9px;border-radius:10px;background:#EEF2F7;color:#334155;font-size:12px;font-weight:600;">' + count + '</span>') +
    '</div>';
}
function naPill_(text, kind) {
  const C = { ok: ['#DCFCE7', '#166534'], warn: ['#FEF3C7', '#92400E'], bad: ['#FEE2E2', '#991B1B'], info: ['#E0F2FE', '#075985'] }[kind] || ['#F1F5F9', '#475569'];
  return '<span style="display:inline-block;padding:2px 8px;border-radius:10px;background:' + C[0] + ';color:' + C[1] +
    ';font-size:11px;font-weight:600;white-space:nowrap;">' + text + '</span>';
}
function naTable_(cols, rows) {
  let h = '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse;font-size:13px;">';
  h += '<tr>' + cols.map(c => '<th style="text-align:' + (c.align || 'left') + ';padding:8px 10px;background:#F8FAFC;border-bottom:1px solid #E2E8F0;' +
    'font-size:10px;letter-spacing:0.6px;text-transform:uppercase;color:#64748B;font-weight:700;">' + c.t + '</th>').join('') + '</tr>';
  rows.forEach(r => {
    h += '<tr>' + r.map((cell, j) => '<td style="padding:9px 10px;border-bottom:1px solid #F1F5F9;vertical-align:top;text-align:' +
      (cols[j].align || 'left') + ';">' + cell + '</td>').join('') + '</tr>';
  });
  return h + '</table>';
}
function naNote_(html, tone) {
  const C = { good: ['#F0FDF4', '#16A34A', '#166534'], muted: ['#F8FAFC', '#CBD5E1', '#475569'], bad: ['#FEF2F2', '#EF4444', '#991B1B'] }[tone || 'muted'];
  return '<div style="background:' + C[0] + ';border-left:3px solid ' + C[1] + ';color:' + C[2] + ';padding:10px 14px;border-radius:6px;font-size:13px;line-height:1.5;margin:4px 0;">' + html + '</div>';
}
function naDriverCell_(d) {
  return '<strong style="color:#0F172A;">' + escapeHtmlEmail(d.name || d.email) + '</strong>' +
    (d.vid ? '<div style="font-size:11px;color:#94A3B8;margin-top:2px;">VID ' + escapeHtmlEmail(d.vid) + '</div>' : '');
}
function naVehiclePill_(status) {
  if (status === 'Critical Issue') return naPill_('Critical', 'bad');
  if (status === 'Minor Issue') return naPill_('Minor issue', 'warn');
  return naPill_('OK', 'ok');
}
function naIssueBlock_(list, tone) {
  return naNote_(list.map(x => '<div style="margin:2px 0 6px;"><strong>' + escapeHtmlEmail(x.d.name || x.d.email) + '</strong>' +
    ' <span style="color:#64748B;">· ' + escapeHtmlEmail(x.d.city || x.d.country) + '</span><br>' +
    escapeHtmlEmail(x.last.issue || 'Not specified') +
    (x.last.notes ? '<br><span style="font-style:italic;color:#475569;">"' + escapeHtmlEmail(x.last.notes) + '"</span>' : '') + '</div>').join(''), tone);
}
const NA_CTS_LINE_ = 'CTS data for North America is not available yet — TKM goals and Hotel Mode by country stay LATAM-only until the US shows up in the CTS export.';

/** Monta assunto + HTML do diário NA (envio e prévia). empty = nenhum motorista NA ativo. */
function buildNaDailyReport_() {
  const tzOffice = EMAIL_CONFIG.naTimeZone;
  const officeAbbr = tzOffice === 'America/New_York' ? 'ET' : tzOffice;
  const now = new Date();
  const D = naReportData_(now.getTime() - 3 * 86400000);
  const todayOffice = naYmd_(now, tzOffice);
  const N = D.drivers.length;
  const thresholdMs = EMAIL_CONFIG.missingThresholdHours * 3600000;

  const today = [], notYet = [], critical = [], minor = [];
  let staleCount = 0, neverCount = 0;
  const yest = { drivers: 0, miles: 0, hours: 0 };
  D.drivers.forEach(d => {
    const em = String(d.email).trim().toLowerCase();
    const last = D.last[em] || null;
    const tzi = naDriverTz_(d, last);
    const localToday = naYmd_(now, tzi.tz), localYest = naAddDays_(localToday, -1);
    const mine = D.rowsBy[em] || [];
    const first = mine.filter(r => r.isCheckin && naYmd_(r.ts, tzi.tz) === localToday).sort((a, b) => a.ts - b.ts)[0] || null;
    const stale = !last || (now.getTime() - last.ts.getTime()) > thresholdMs;
    const item = { d: d, last: last, tzi: tzi, first: first, stale: stale };
    if (first) today.push(item); else notYet.push(item);
    if (!first && stale) staleCount++;
    if (!last) neverCount++;
    if (last && last.status === 'Critical Issue') critical.push(item);
    else if (last && last.status === 'Minor Issue') minor.push(item);
    let worked = false;
    mine.forEach(r => {
      if (naYmd_(r.ts, tzi.tz) !== localYest) return;
      if (r.isCheckin) worked = true;
      yest.miles += naRowMiles_(r);
      yest.hours += naRowHours_(r);
    });
    if (worked) yest.drivers++;
  });
  today.sort((a, b) => a.first.ts - b.first.ts);
  notYet.sort((a, b) => (b.stale - a.stale) || String(a.d.name || '').localeCompare(String(b.d.name || '')));

  const pct = N ? Math.round(today.length / N * 100) : 0;
  let body = naKpis_([
    { label: 'Checked in today', value: today.length + '<span style="font-size:15px;color:#94A3B8;font-weight:600;"> / ' + N + '</span>', sub: pct + '% of active drivers', color: '#16A34A' },
    { label: 'Not yet today', value: notYet.length, sub: 'as of ' + naClock_(now, tzOffice) + ' ' + officeAbbr, color: '#4A9FE0' },
    { label: 'No check-in ' + EMAIL_CONFIG.missingThresholdHours + 'h+', value: staleCount, sub: neverCount ? neverCount + ' with no check-in on record' : 'last ' + EMAIL_CONFIG.missingThresholdHours + ' hours', color: staleCount ? '#F59E0B' : '#CBD5E1' },
    { label: 'Vehicle alerts', value: critical.length + minor.length, sub: critical.length + ' critical · ' + minor.length + ' minor', color: critical.length ? '#EF4444' : '#CBD5E1' },
  ]);

  if (!N) body += naNote_('No active North America drivers were found in the HR.', 'muted');

  if (critical.length) {
    body += naH2_('Critical vehicle issues', critical.length, '#991B1B');
    body += naIssueBlock_(critical, 'bad');
  }

  if (N) {
    body += naH2_('Checked in today', today.length);
    if (today.length) {
      body += naTable_([{ t: 'Driver' }, { t: 'Based in' }, { t: 'Check-in (local)' }, { t: 'Mapping area' }, { t: 'Vehicle', align: 'right' }],
        today.map(x => {
          const cur = x.last || x.first;
          const reason = NA_DNM_REASON_[String(cur.dnmReason).toLowerCase()] || String(cur.dnmReason || '').toLowerCase();
          const area = cur.didMap === 'no' ? naPill_('Not mapping' + (reason ? ' · ' + escapeHtmlEmail(reason) : ''), 'warn')
            : (escapeHtmlEmail(naShortPlace_(cur.destAddress)) || '<span style="color:#94A3B8;">—</span>');
          return [naDriverCell_(x.d), escapeHtmlEmail(x.d.city || '—'),
            '<strong>' + naClock_(x.first.ts, x.tzi.tz) + '</strong> <span style="color:#64748B;">' + x.tzi.abbr + '</span>',
            area, naVehiclePill_(cur.status)];
        }));
    } else {
      body += naNote_('Nobody has checked in yet today.', 'muted');
    }

    body += naH2_('Not checked in yet', notYet.length);
    if (notYet.length) {
      body += naTable_([{ t: 'Driver' }, { t: 'Based in' }, { t: 'Local time now' }, { t: 'Last check-in', align: 'right' }],
        notYet.map(x => {
          let lastCell;
          if (!x.last) {
            lastCell = naPill_('No check-in on record', 'mute');
          } else {
            const ly = naYmd_(x.last.ts, x.tzi.tz);
            lastCell = naDateLabel_(ly) + ' · ' + naClock_(x.last.ts, x.tzi.tz) + ' ' + x.tzi.abbr +
              '<div style="font-size:11px;color:#64748B;margin-top:2px;">' + naAgo_(now.getTime() - x.last.ts.getTime()) + '</div>' +
              (x.stale ? '<div style="margin-top:3px;">' + naPill_(EMAIL_CONFIG.missingThresholdHours + 'h+ without check-in', 'bad') + '</div>' : '');
          }
          return [naDriverCell_(x.d), escapeHtmlEmail(x.d.city || '—'),
            naClock_(now, x.tzi.tz) + ' <span style="color:#64748B;">' + x.tzi.abbr + '</span>', lastCell];
        }));
    } else {
      body += naNote_('Everyone has checked in today.', 'good');
    }
  }

  if (minor.length) {
    body += naH2_('Minor vehicle issues', minor.length, '#92400E');
    body += naIssueBlock_(minor, 'muted');
  }

  if (yest.drivers || yest.miles) {
    body += naH2_('Yesterday at a glance');
    body += naNote_('<strong>' + yest.drivers + '</strong> driver' + (yest.drivers === 1 ? '' : 's') + ' worked · <strong>' +
      naNum_(yest.miles) + ' mi</strong> driven · <strong>' + naNum_(yest.hours, 1) + ' h</strong> on duty (check-in to check-out)', 'muted');
  }

  body += '<div style="margin-top:22px;font-size:12px;color:#64748B;">' + NA_CTS_LINE_ + '</div>';

  const html = naEmailShell_({
    title: 'Daily check-in report',
    subtitle: naDateLabel_(todayOffice, true) + ' · ' + N + ' active drivers · as of ' + naClock_(now, tzOffice) + ' ' + officeAbbr,
    body: body,
    footer: 'Automated daily report, sent every day at about ' + naReportTime_().label + ' ET (New Jersey office). ' +
      'Check-in times are in each driver\'s local time zone; distances in miles. ' +
      '"' + EMAIL_CONFIG.missingThresholdHours + 'h+" = no check-in in the last ' + EMAIL_CONFIG.missingThresholdHours + ' hours.',
  });
  const subject = '[Street View NA] Daily check-in report · ' + naDateLabel_(todayOffice) + ' — ' + today.length + '/' + N + ' checked in' +
    (critical.length ? ' · ' + critical.length + ' critical' : '');
  return { subject: subject, html: html, empty: N === 0, checkedIn: today.length, total: N };
}

/** Monta assunto + HTML do semanal NA (envio e prévia). Semana = 7 dias até ontem (NJ), data local de cada motorista. */
function buildNaWeeklyReport_() {
  const tzOffice = EMAIL_CONFIG.naTimeZone;
  const now = new Date();
  const todayOffice = naYmd_(now, tzOffice);
  const endYmd = naAddDays_(todayOffice, -1);   // ontem
  const startYmd = naAddDays_(endYmd, -6);      // segunda → domingo quando sai na segunda
  const D = naReportData_(now.getTime() - 9 * 86400000);
  const N = D.drivers.length;
  let baseTypes = {};
  try { baseTypes = getBaseTypeByEmail_(); } catch (e) { Logger.log('[NA Weekly] bases: ' + e); }

  const per = D.drivers.map(d => {
    const em = String(d.email).trim().toLowerCase();
    const last = D.last[em] || null;
    const tzi = naDriverTz_(d, last);
    const days = {}, dnm = {};
    let miles = 0, hours = 0;
    (D.rowsBy[em] || []).forEach(r => {
      const ymd = naYmd_(r.ts, tzi.tz);
      if (ymd < startYmd || ymd > endYmd) return;
      if (r.isCheckin) { days[ymd] = true; if (r.didMap === 'no') dnm[ymd] = true; }
      miles += naRowMiles_(r);
      hours += naRowHours_(r);
    });
    return { d: d, last: last, tzi: tzi, days: Object.keys(days).length, dnmDays: Object.keys(dnm).length, miles: miles, hours: hours,
             hotel: /hotel/i.test(baseTypes[em] || ''), state: naState_(d.city) };
  });

  const active = per.filter(p => p.days > 0);
  const driverDays = per.reduce((s, p) => s + p.days, 0);
  const miles = per.reduce((s, p) => s + p.miles, 0);
  const hours = per.reduce((s, p) => s + p.hours, 0);
  const hotel = per.filter(p => p.hotel).length;
  const critical = per.filter(p => p.last && p.last.status === 'Critical Issue');
  const minor = per.filter(p => p.last && p.last.status === 'Minor Issue');
  const idle = per.filter(p => p.days === 0);

  let body = naKpis_([
    { label: 'Drivers active', value: active.length + '<span style="font-size:15px;color:#94A3B8;font-weight:600;"> / ' + N + '</span>', sub: 'checked in at least once', color: '#2C5282' },
    { label: 'Driver-days', value: driverDays, sub: active.length ? naNum_(driverDays / active.length, 1) + ' per active driver' : 'no check-ins this week', color: '#4A9FE0' },
    { label: 'Miles driven', value: naNum_(miles), sub: 'from end-of-day check-outs', color: '#16A34A' },
    { label: 'Hours on duty', value: naNum_(hours), sub: 'check-in to check-out', color: '#7C3AED' },
  ]);

  if (!N) body += naNote_('No active North America drivers were found in the HR.', 'muted');

  if (critical.length) {
    body += naH2_('Open critical vehicle issues', critical.length, '#991B1B');
    body += naIssueBlock_(critical, 'bad');
  }

  if (N) {
    // por estado
    const st = {};
    per.forEach(p => {
      const k = p.state || '—';
      const s = st[k] || (st[k] = { drivers: 0, active: 0, days: 0, miles: 0 });
      s.drivers++; if (p.days) s.active++; s.days += p.days; s.miles += p.miles;
    });
    const states = Object.keys(st).sort((a, b) => (st[b].drivers - st[a].drivers) || a.localeCompare(b));
    body += naH2_('Coverage by state', states.length);
    body += naTable_([{ t: 'State' }, { t: 'Drivers', align: 'right' }, { t: 'Active this week', align: 'right' }, { t: 'Driver-days', align: 'right' }, { t: 'Miles', align: 'right' }],
      states.map(k => [ '<strong>' + escapeHtmlEmail(k) + '</strong>', st[k].drivers,
        st[k].active ? st[k].active : '<span style="color:#94A3B8;">0</span>', st[k].days, naNum_(st[k].miles) ]));

    // por motorista
    per.sort((a, b) => (b.days - a.days) || (b.miles - a.miles) || String(a.d.name || '').localeCompare(String(b.d.name || '')));
    body += naH2_('Drivers', N);
    body += naTable_([{ t: 'Driver' }, { t: 'Based in' }, { t: 'Days', align: 'right' }, { t: 'Hours', align: 'right' }, { t: 'Miles', align: 'right' }, { t: 'Last check-in', align: 'right' }],
      per.map(p => [
        naDriverCell_(p.d) + (p.hotel ? ' ' + naPill_('Hotel base', 'info') : ''),
        escapeHtmlEmail(p.d.city || '—'),
        p.days ? '<strong>' + p.days + '</strong>' + (p.dnmDays ? '<div style="font-size:11px;color:#92400E;">' + p.dnmDays + ' not mapping</div>' : '') : naPill_('0', 'warn'),
        p.hours ? naNum_(p.hours, 1) : '<span style="color:#94A3B8;">—</span>',
        p.miles ? naNum_(p.miles) : '<span style="color:#94A3B8;">—</span>',
        p.last ? naDateLabel_(naYmd_(p.last.ts, p.tzi.tz)) + ' · ' + naClock_(p.last.ts, p.tzi.tz) + ' <span style="color:#64748B;">' + p.tzi.abbr + '</span>'
               : naPill_('No check-in on record', 'mute'),
      ]));
    if (idle.length) {
      body += '<div style="margin-top:10px;">' + naNote_('<strong>' + idle.length + '</strong> of ' + N + ' driver' + (N === 1 ? '' : 's') +
        ' had no check-in this week.', idle.length > N / 2 ? 'bad' : 'muted') + '</div>';
    }
    body += '<div style="margin-top:8px;font-size:12px;color:#64748B;">Hotel base on file: <strong>' + hotel + '</strong> of ' + N + ' drivers (bases registered in the app).</div>';
  }

  if (minor.length) {
    body += naH2_('Open minor vehicle issues', minor.length, '#92400E');
    body += naIssueBlock_(minor, 'muted');
  }

  body += '<div style="margin-top:22px;font-size:12px;color:#64748B;">' + NA_CTS_LINE_ + '</div>';

  // v5.99: semana que vira o ano (28/dez – 3/jan) leva o ano nas duas pontas; senão só no fim
  const sameYear = startYmd.slice(0, 4) === endYmd.slice(0, 4);
  const html = naEmailShell_({
    title: 'Weekly summary',
    subtitle: 'Week of ' + naDateLabel_(startYmd) + (sameYear ? '' : ', ' + startYmd.slice(0, 4)) + ' – ' +
      naDateLabel_(endYmd) + ', ' + endYmd.slice(0, 4) + ' · ' + N + ' active drivers',
    body: body,
    footer: 'Automated weekly summary, every Monday at about ' + naReportTime_().label + ' ET (New Jersey office). ' +
      'Week = the 7 days ending yesterday, in each driver\'s local time; distances in miles; vehicle issues = status on each driver\'s latest check-in.',
  });
  const subject = '[Street View NA] Weekly summary · ' + naDateLabel_(todayOffice);
  return { subject: subject, html: html, empty: N === 0, activeDrivers: active.length, total: N, miles: miles };
}

/** Diário NA — gatilho ~12h30 America/New_York (setupNaReportTriggers; naReportTime_). */
function sendNaDailyReport() {
  const r = buildNaDailyReport_();
  if (r.empty) { Logger.log('[NA Daily] nenhum motorista NA ativo — e-mail não enviado'); return; }
  const to = naDailyRecipients_();   // v6.05: + NA_DAILY_EXTRA
  MailApp.sendEmail({ to: to, subject: r.subject, htmlBody: r.html, name: 'Street View North America' });
  Logger.log('[NA Daily] enviado: ' + r.subject + ' → ' + to.split(',').length + ' destinatário(s)');
}

/** Semanal NA — gatilho segunda ~12h30 America/New_York (setupNaReportTriggers; naReportTime_). */
function sendNaWeeklyReport() {
  const r = buildNaWeeklyReport_();
  if (r.empty) { Logger.log('[NA Weekly] nenhum motorista NA ativo — e-mail não enviado'); return; }
  MailApp.sendEmail({ to: naReportRecipients_(), subject: r.subject, htmlBody: r.html, name: 'Street View North America' });
  Logger.log('[NA Weekly] enviado: ' + r.subject);
}

/**
 * ▶ Rodar 1x no editor (o setupEmailTriggers também chama): agenda o diário e o semanal NA às
 * ~12h30 de Nova Jersey (v6.11; naReportTime_). Idempotente — apaga os gatilhos NA antigos antes. nearMinute = ±15 min.
 */
function setupNaReportTriggers() {
  const removed = removeNaReportTriggers();
  const rt = naReportTime_(), h = rt.h, m = rt.m, tz = EMAIL_CONFIG.naTimeZone;
  // diário: .atHour(12).nearMinute(30).everyDays(1) · semanal: .onWeekDay(MONDAY).atHour(12).nearMinute(30)
  const create = function (fn, weekly, withMinute) {
    let b = ScriptApp.newTrigger(fn).timeBased();
    b = weekly ? b.onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(h) : b.atHour(h);
    if (withMinute) b = b.nearMinute(m);
    if (!weekly) b = b.everyDays(1);
    b.inTimezone(tz).create();
  };
  ['sendNaDailyReport', 'sendNaWeeklyReport'].forEach(function (fn) {
    const weekly = fn === 'sendNaWeeklyReport';
    try { create(fn, weekly, true); } catch (e) {
      // segurança: se o Apps Script recusar o nearMinute, cria sem ele (sai em algum minuto entre h:00 e h:59)
      Logger.log('[NA] ' + fn + ': nearMinute recusado (' + e + ') — criando só com atHour(' + h + ')');
      create(fn, weekly, false);
    }
  });
  Logger.log('[NA] gatilhos criados (' + removed + ' antigos removidos): diário + semanal (segunda) às ~' +
    h + ':' + (m < 10 ? '0' : '') + m + ' ' + tz + ' → ' + naReportRecipients_());
}

/** ▶ Desliga só os relatórios NA (removeEmailTriggers desliga todos). Devolve quantos apagou. */
function removeNaReportTriggers() {
  let n = 0;
  ScriptApp.getProjectTriggers().forEach(t => {
    const fn = t.getHandlerFunction();
    if (fn === 'sendNaDailyReport' || fn === 'sendNaWeeklyReport') { ScriptApp.deleteTrigger(t); n++; }
  });
  return n;
}


// ================================================================
// SETUP DOS TRIGGERS (rodar 1x no editor do Apps Script)
// ================================================================

/**
 * Configura os triggers automáticos de email.
 * RODAR UMA VEZ SÓ depois de publicar o script. Vai pedir permissão do Gmail.
 *
 * Como rodar: no editor de Apps Script, no dropdown ao lado do botão
 * Executar, selecione "setupEmailTriggers" e clique Executar.
 */
// ================================================================
// TIMESHEET QUINZENAL (v5)
// ================================================================

/**
 * Envia folha de ponto da quinzena anterior por email com Excel anexado.
 *
 * Trigger dispara dia 1 e dia 15 de cada mês às 8h. Mas como o
 * ScriptApp.Trigger não suporta "dia X do mês" diretamente, usamos um
 * trigger DIÁRIO + check de dia interno.
 *
 * Lógica do período:
 * - Se hoje é dia 1: cobre 16-fim_do_mes_anterior do mês passado
 * - Se hoje é dia 15: cobre 1-15 do mês atual
 * - Outros dias: NÃO faz nada (sai cedo)
 */
function sendBiweeklyTimesheet() {
  const now = new Date();
  const dayOfMonth = now.getDate();

  // Só roda dia 1 ou 15
  if (dayOfMonth !== 1 && dayOfMonth !== 15) {
    Logger.log('Hoje (' + dayOfMonth + ') não é dia 1 nem 15. Pulando timesheet quinzenal.');
    return;
  }

  // Calcula o range da quinzena anterior
  let startDate, endDate;
  if (dayOfMonth === 1) {
    // Cobre 16 a fim do mês anterior
    const lastMonth = new Date(now.getFullYear(), now.getMonth() - 1, 1);
    startDate = new Date(lastMonth.getFullYear(), lastMonth.getMonth(), 16);
    // Último dia do mês anterior = dia 0 do mês atual
    endDate = new Date(now.getFullYear(), now.getMonth(), 0);
  } else {
    // dia 15: cobre 1-15 do mês atual
    startDate = new Date(now.getFullYear(), now.getMonth(), 1);
    endDate = new Date(now.getFullYear(), now.getMonth(), 15);
  }

  const startStr = Utilities.formatDate(startDate, 'America/Sao_Paulo', 'yyyy-MM-dd');
  const endStr = Utilities.formatDate(endDate, 'America/Sao_Paulo', 'yyyy-MM-dd');

  Logger.log('Gerando timesheet de ' + startStr + ' a ' + endStr);

  // Pega os dados via mesma função do endpoint
  const rows = getTimesheet(startStr, endStr);   // v5.98: EUA/Canadá entram (horário local no lugar de BRT)

  if (rows.length === 0) {
    Logger.log('Nenhum check-in no período. Pulando email.');
    return;
  }

  // Gera o arquivo Excel
  const xlsxBlob = buildTimesheetXlsxBlob(rows, startStr, endStr);

  // Monta o email
  const subject = '[LATAM Folha de Ponto] ' + formatDateBR(startDate) + ' a ' + formatDateBR(endDate);
  const html = buildTimesheetEmailHtml(rows, startStr, endStr);

  MailApp.sendEmail({
    to: EMAIL_CONFIG.timesheetRecipients,
    subject: subject,
    htmlBody: html,
    attachments: [xlsxBlob],
  });

  Logger.log('Timesheet quinzenal enviado pra: ' + EMAIL_CONFIG.timesheetRecipients);
}

/**
 * Gera arquivo XLSX da folha de ponto e retorna como Blob anexável ao email.
 *
 * Estratégia: cria um Spreadsheet temporário no Drive, popula com os dados,
 * exporta como XLSX, deleta o temporário, retorna o blob.
 */
function buildTimesheetXlsxBlob(rows, startDate, endDate) {
  // Cria um Spreadsheet temporário
  const tempSs = SpreadsheetApp.create('temp_timesheet_' + new Date().getTime());
  const tempSheet = tempSs.getActiveSheet();
  tempSheet.setName('Folha de Ponto');

  // Calcula totais
  // v5.99: EUA/Canadá registram MILHAS no checkout — o total em KM converte (timesheetKm_) e a
  // coluna "Milhas (NA)" mostra o valor original; somar milha com km dava um total errado.
  const totalHours = rows.reduce((s, r) => s + (typeof r.hoursWorked === 'number' ? r.hoursWorked : 0), 0);
  const totalTkm = rows.reduce((s, r) => s + (r.tkmMapped || 0), 0);
  const totalKm = rows.reduce((s, r) => s + timesheetKm_(r), 0);
  const totalMi = rows.reduce((s, r) => s + (isNaCountry_(r.country) ? (r.totalKmDriven || 0) : 0), 0);
  const uniqueDrivers = (new Set(rows.map(r => r.driverEmail))).size;

  // Linha 1: título
  tempSheet.getRange(1, 1).setValue('Folha de Ponto LATAM');
  tempSheet.getRange(1, 1, 1, 10).merge();
  tempSheet.getRange(1, 1).setFontSize(16).setFontWeight('bold').setHorizontalAlignment('center')
    .setFontColor('#1A365D');

  // Linha 2: período
  tempSheet.getRange(2, 1).setValue('De ' + startDate + ' até ' + endDate);
  tempSheet.getRange(2, 1, 1, 10).merge();
  tempSheet.getRange(2, 1).setFontStyle('italic').setHorizontalAlignment('center')
    .setFontColor('#64748B');

  // Linha 4: totais
  tempSheet.getRange(4, 1).setValue('Drivers: ' + uniqueDrivers);
  tempSheet.getRange(4, 3).setValue('Total horas: ' + totalHours.toFixed(1) + 'h');
  tempSheet.getRange(4, 6).setValue('Total TKM: ' + totalTkm.toFixed(1));
  tempSheet.getRange(4, 8).setValue('Total KM: ' + totalKm.toFixed(1));
  if (totalMi > 0) tempSheet.getRange(4, 9).setValue('NA: ' + totalMi.toFixed(1) + ' mi');
  tempSheet.getRange(4, 1, 1, 10).setFontWeight('bold').setBackground('#EBF4FB');

  // Linha 6: headers
  const headers = ['Driver', 'País', 'Data', 'Entrada', 'Saída',
                   'Horas trabalhadas', 'TKM', 'KM', 'Milhas (NA)', 'Observações'];
  tempSheet.getRange(6, 1, 1, headers.length).setValues([headers]);
  tempSheet.getRange(6, 1, 1, headers.length)
    .setFontWeight('bold').setFontColor('#FFFFFF')
    .setBackground('#2C5282').setHorizontalAlignment('center');

  // Linhas 7+: dados
  if (rows.length > 0) {
    const dataMatrix = rows.map(r => [
      r.driverName,
      r.country,
      r.date,
      r.checkinTime || (r.hasCheckin === 'No' ? '⚠ sem check-in' : ''),
      r.checkoutTime || '',
      typeof r.hoursWorked === 'number' ? r.hoursWorked : '',
      r.tkmMapped || '',
      r.totalKmDriven ? Math.round(timesheetKm_(r) * 10) / 10 : '',            // v5.99: sempre km (NA convertido)
      isNaCountry_(r.country) && r.totalKmDriven ? r.totalKmDriven : '',      // v5.99: milhas como o motorista digitou
      r.notes || '',
    ]);
    tempSheet.getRange(7, 1, dataMatrix.length, headers.length).setValues(dataMatrix);
  }

  // Larguras de coluna
  const widths = [200, 80, 80, 70, 70, 110, 60, 60, 90, 280];
  widths.forEach((w, i) => tempSheet.setColumnWidth(i + 1, w));

  // Freeze header
  tempSheet.setFrozenRows(6);

  SpreadsheetApp.flush();

  // Exporta como XLSX usando UrlFetchApp
  const tempId = tempSs.getId();
  const url = 'https://docs.google.com/spreadsheets/d/' + tempId + '/export?format=xlsx';
  const token = ScriptApp.getOAuthToken();
  const response = UrlFetchApp.fetch(url, {
    headers: { 'Authorization': 'Bearer ' + token },
  });
  const blob = response.getBlob().setName('folha-ponto-' + startDate + '_' + endDate + '.xlsx');

  // Deleta o arquivo temporário do Drive
  DriveApp.getFileById(tempId).setTrashed(true);

  return blob;
}

/** v5.99: km da linha da folha — EUA/Canadá digitam MILHAS no checkout (Total KM Driven), aqui vira km. */
function timesheetKm_(r) {
  const v = r.totalKmDriven || 0;
  return isNaCountry_(r.country) ? v * 1.609344 : v;
}

function buildTimesheetEmailHtml(rows, startDate, endDate) {
  const totalHours = rows.reduce((s, r) => s + (typeof r.hoursWorked === 'number' ? r.hoursWorked : 0), 0);
  const totalTkm = rows.reduce((s, r) => s + (r.tkmMapped || 0), 0);
  const totalKm = rows.reduce((s, r) => s + timesheetKm_(r), 0);   // v5.99: milhas NA convertidas
  const uniqueDrivers = (new Set(rows.map(r => r.driverEmail))).size;

  let html = '<div style="font-family:Arial,sans-serif;max-width:680px;margin:0 auto;color:#1A202C;">';

  // Header
  html += '<div style="background:linear-gradient(135deg,#2C5282,#4A9FE0);color:white;padding:24px;border-radius:8px 8px 0 0;">';
  html += '<h1 style="margin:0;font-size:20px;">Folha de Ponto · LATAM</h1>';
  html += '<p style="margin:6px 0 0;font-size:13px;opacity:0.85;">Período: ' + startDate + ' a ' + endDate + '</p>';
  html += '</div>';

  html += '<div style="background:white;padding:24px;border:1px solid #E2E8F0;border-top:none;border-radius:0 0 8px 8px;">';

  // Resumo
  html += '<table style="width:100%;border-collapse:separate;border-spacing:8px;margin-bottom:20px;"><tr>';
  html += weeklyCardHtml('DRIVERS', uniqueDrivers, 'no per\u00edodo', '#2C5282');
  html += weeklyCardHtml('HORAS TRABALHADAS', totalHours.toFixed(1) + 'h', 'somat\u00f3rio do per\u00edodo', '#4A9FE0');
  html += weeklyCardHtml('TKM TOTAL', totalTkm.toFixed(1), 'mapeados na quinzena', '#16A34A');
  html += '</tr></table>';

  html += '<p style="font-size:14px;color:#475569;margin:20px 0 10px;">';
  html += 'Em anexo, a folha de ponto detalhada por driver e por dia da quinzena. ';
  html += '<strong>' + rows.length + ' linhas</strong> no total.';
  html += '</p>';

  // Aviso sobre dados incompletos (se houver)
  const noCheckinCount = rows.filter(r => r.hasCheckin === 'No').length;
  const noCheckoutCount = rows.filter(r => !r.checkoutTime && r.checkinTime).length;
  if (noCheckinCount > 0 || noCheckoutCount > 0) {
    html += '<div style="background:#FEF3C7;border-left:3px solid #F59E0B;padding:12px;border-radius:4px;margin-top:16px;font-size:13px;">';
    html += '<strong>⚠ Atenção:</strong><br>';
    if (noCheckinCount > 0) html += '• ' + noCheckinCount + ' linha(s) com checkout mas <strong>sem check-in</strong> matinal<br>';
    if (noCheckoutCount > 0) html += '• ' + noCheckoutCount + ' linha(s) com check-in mas <strong>sem checkout</strong> no fim do dia<br>';
    html += '<small style="color:#854F0B;">Dados incompletos podem afetar o cálculo de horas. Verifique no Excel anexo.</small>';
    html += '</div>';
  }

  // Botão dashboard
  html += '<div style="text-align:center;margin-top:24px;">';
  html += '<a href="' + EMAIL_CONFIG.dashboardUrl + '" style="display:inline-block;background:#2C5282;color:white;padding:12px 24px;text-decoration:none;border-radius:6px;font-weight:600;font-size:14px;">Abrir dashboard \u2192</a>';
  html += '</div>';

  html += '<div style="text-align:center;margin-top:20px;padding-top:16px;border-top:1px solid #E2E8F0;">';
  html += '<p style="font-size:11px;color:#94A3B8;margin:0;">Aceolution do Brasil \u00b7 Folha de ponto autom\u00e1tica (dias 1 e 15 de cada m\u00eas)</p>';
  html += '</div>';

  html += '</div></div>';
  return html;
}

function formatDateBR(d) {
  return Utilities.formatDate(d, 'America/Sao_Paulo', 'dd/MM/yyyy');
}


// ================================================================
// SETUP DOS TRIGGERS (rodar 1x no editor do Apps Script)
// ================================================================

function setupEmailTriggers() {
  // Remove triggers antigos primeiro pra evitar duplicatas
  removeEmailTriggers();

  // Trigger diário às 9h (horário de SP)
  ScriptApp.newTrigger('sendDailyReport')
    .timeBased()
    .atHour(EMAIL_CONFIG.dailyHour)
    .everyDays(1)
    .inTimezone('America/Sao_Paulo')
    .create();

  // Trigger semanal: segundas às 9h
  ScriptApp.newTrigger('sendWeeklyReport')
    .timeBased()
    .onWeekDay(EMAIL_CONFIG.weeklyDay)
    .atHour(EMAIL_CONFIG.weeklyHour)
    .inTimezone('America/Sao_Paulo')
    .create();

  // Trigger diário às 8h pra timesheet (a função interna decide se é dia 1 ou 15)
  ScriptApp.newTrigger('sendBiweeklyTimesheet')
    .timeBased()
    .atHour(EMAIL_CONFIG.timesheetHour)
    .everyDays(1)
    .inTimezone('America/Sao_Paulo')
    .create();

  Logger.log('Triggers criados com sucesso.');
  Logger.log('Diário: todo dia às ' + EMAIL_CONFIG.dailyHour + 'h');
  Logger.log('Semanal: toda segunda às ' + EMAIL_CONFIG.weeklyHour + 'h');
  Logger.log('Timesheet quinzenal: dias 1 e 15 às ' + EMAIL_CONFIG.timesheetHour + 'h');
  Logger.log('Destinatário daily/weekly: ' + EMAIL_CONFIG.recipients);
  Logger.log('Destinatário timesheet: ' + EMAIL_CONFIG.timesheetRecipients);

  // v5.99: + diário/semanal da América do Norte (~12h30 de Nova Jersey desde a v6.11)
  setupNaReportTriggers();
}

/**
 * Remove todos os triggers automáticos de email.
 * Rodar se quiser desativar os envios.
 */
function removeEmailTriggers() {
  const triggers = ScriptApp.getProjectTriggers();
  let removed = 0;
  triggers.forEach(t => {
    const fn = t.getHandlerFunction();
    if (fn === 'sendDailyReport' || fn === 'sendWeeklyReport' || fn === 'sendBiweeklyTimesheet' ||
        fn === 'sendNaDailyReport' || fn === 'sendNaWeeklyReport') {   // v5.99: + América do Norte
      ScriptApp.deleteTrigger(t);
      removed++;
    }
  });
  Logger.log('Triggers removidos: ' + removed);
}

/**
 * Função utilitária pra testar o email diário SEM esperar o trigger.
 * Rodar manualmente no editor pra ver se o email chega certinho.
 */
function testDailyReport() {
  sendDailyReport();
  Logger.log('Email diário de teste enviado. Confere a caixa de entrada.');
}

/**
 * Função utilitária pra testar o email semanal.
 */
function testWeeklyReport() {
  sendWeeklyReport();
  Logger.log('Email semanal de teste enviado. Confere a caixa de entrada.');
}

/**
 * Função utilitária pra testar o timesheet quinzenal SEM esperar o dia 1 ou 15.
 *
 * Atenção: o sendBiweeklyTimesheet original sai cedo se hoje não é dia 1 ou 15.
 * Esta versão de teste força o range pra "últimos 15 dias" pra você poder
 * validar o email e o anexo a qualquer momento.
 */
function testBiweeklyTimesheet() {
  const now = new Date();
  const start = new Date(now); start.setDate(start.getDate() - 14);
  const startStr = Utilities.formatDate(start, 'America/Sao_Paulo', 'yyyy-MM-dd');
  const endStr = Utilities.formatDate(now, 'America/Sao_Paulo', 'yyyy-MM-dd');

  const rows = getTimesheet(startStr, endStr);

  if (rows.length === 0) {
    Logger.log('Sem check-ins nos últimos 15 dias. Email não enviado.');
    return;
  }

  const xlsxBlob = buildTimesheetXlsxBlob(rows, startStr, endStr);
  const subject = '[TESTE] LATAM Folha de Ponto · ' + startStr + ' a ' + endStr;
  const html = buildTimesheetEmailHtml(rows, startStr, endStr);

  MailApp.sendEmail({
    to: EMAIL_CONFIG.timesheetRecipients,
    subject: subject,
    htmlBody: html,
    attachments: [xlsxBlob],
  });

  Logger.log('Timesheet de TESTE enviado pra: ' + EMAIL_CONFIG.timesheetRecipients);
}

// ================================================================
// ASSETS & FINES (v5.12) — discos, celulares, multas
// ================================================================

/**
 * Lê última entrada da aba Assets Management pra um VID específico.
 * A aba é um histórico de check-ins semanais (ordenado mais recente → mais antigo).
 * Match é por VID (mais confiável que nome — não tem coluna email).
 *
 * Retorna:
 *   { discCount, discInUse, otherDiscs[], lastUpdate, phoneModel, phoneImei,
 *     odometer, plate, hotelMode, city, comments, vid }
 *   ou null se não encontrar.
 *
 * Estrutura da aba:
 *   Col 0: Carimbo de data/hora      Col 14: ¿Cuantos DISCOS?
 *   Col 1: Nome Completo             Col 15: ¿Qué DISCO estás usando?
 *   Col 2: VID                       Col 16: Códigos dos outros discos
 *   Col 3: País                      Col 17: ¿Cuantos celulares?
 *   Col 10: Odômetro                 Col 18: Modelo do celular
 *   Col 12: Placa do carro           Col 19: IMEI
 *                                    Col 21: Cidade atual
 *                                    Col 22: Modo hotel
 *                                    Col 27: Comentarios
 */
function getDriverAssets_(vid, email) {
  const hasVid = !!vid || vid === 0;
  const target = email ? String(email).trim().toLowerCase() : '';
  if (!hasVid && !target) return null;
  const ss = masterSs_();   // v5.99
  const sheet = getSheetWithFallback_(ss, CONFIG.assetsSheet, ['Assets Management', 'Assets']);
  if (!sheet || sheet.getLastRow() < 2) return null;

  const data = sheet.getDataRange().getValues();
  const vidStr = hasVid ? String(vid).trim() : '';

  // v5.84: a aba MISTURA dois layouts. Linhas do Forms antigo: B=nome, C=VID…
  // Linhas do assets.html (v5.23+): B=e-mail, C=nome, D=VID… → tudo +1 coluna.
  // Antes lia sempre o layout antigo: nas linhas novas o "VID" era o nome, então
  // nunca casava e o getDriverSsds voltava [] pra todo mundo.
  // E-mail tem prioridade: várias linhas novas gravaram o NOME no campo VID
  // (prefill quebrado do assets.html, corrigido 2026-11-06).
  let byEmail = null, byEmailTs = null, byVid = null, byVidTs = null;
  for (let i = 1; i < data.length; i++) {
    const ts = data[i][0];
    if (!(ts instanceof Date)) continue;
    const off = /@/.test(String(data[i][1] || '')) ? 1 : 0;
    if (target && off === 1 && String(data[i][1]).trim().toLowerCase() === target) {
      if (!byEmailTs || ts > byEmailTs) { byEmailTs = ts; byEmail = { row: data[i], off: off }; }
    }
    if (hasVid) {
      const rowVid = data[i][2 + off];
      // v5.86: o relatório semanal aceita VÁRIOS VIDs ("40623, 40624") — casa com qualquer um.
      const rowVidToks = String(rowVid === 0 ? '0' : (rowVid || '')).match(/\d{4,6}/g) || [];
      if ((rowVid || rowVid === 0) && (String(rowVid).trim() === vidStr || rowVidToks.indexOf(vidStr) >= 0)) {
        if (!byVidTs || ts > byVidTs) { byVidTs = ts; byVid = { row: data[i], off: off }; }
      }
    }
  }

  const hit = byEmail || byVid;
  if (!hit) return null;
  const r = hit.row, o = hit.off;
  const col = (oldIdx) => r[oldIdx + o];   // índice do layout antigo + deslocamento

  const cleanDisc = (s) => String(s).replace(/^SN:?\s*/i, '').trim();
  // Códigos vêm separados por \n, vírgula, ponto-e-vírgula ou ESPAÇO (o mais comum).
  // Só fica o que parece código de disco (≥5 caracteres e com dígito).
  const otherDiscs = String(col(16) || '')
    .split(/[\s,;\/]+/)
    .map(cleanDisc)
    .filter(s => s.length >= 5 && /\d/.test(s));
  const inUseTok = String(col(15) || '').split(/[\s,;\/]+/).map(cleanDisc)
    .filter(s => s.length >= 5 && /\d/.test(s));

  const rowVid = String(col(2) || '').trim();
  const rowVids = rowVid.match(/\d{4,6}/g) || [];   // v5.86: pode vir "40623, 40624"
  return {
    vid: /^\d{4,6}$/.test(rowVid) ? rowVid
      : (vidStr && rowVids.indexOf(vidStr) >= 0 ? vidStr : (rowVids.length && /^[\d\s,;\/]+$/.test(rowVid) ? rowVids[0] : vidStr)),
    name: col(1) || '',
    country: col(3) || '',
    plate: col(12) || '',
    odometer: safeNumber(col(10)),
    discCount: safeNumber(col(14)),
    discInUse: inUseTok[0] || '',
    otherDiscs: otherDiscs,
    phoneCount: safeNumber(col(17)),
    phoneModel: col(18) ? String(col(18)).trim() : '',
    phoneImei: col(19) ? String(col(19)).trim() : '',
    breathalyzer: safeNumber(col(20)),
    city: col(21) ? String(col(21)).trim() : '',
    hotelMode: col(22) || '',
    comments: col(27) ? String(col(27)).trim() : '',
    lastUpdate: (byEmail ? byEmailTs : byVidTs).toISOString(),
  };
}

/**
 * v5.23: lê a última resposta do driver na aba Assets Management pelo EMAIL.
 * Diferente de getDriverAssets_(vid) acima, que busca por VID e devolve
 * objeto estruturado pro driver-profile. Esta versão é pra pré-preencher
 * o form semanal em assets.html — retorna OBJETO KEYED PELOS HEADERS da aba
 * (cliente faz pickHeader com matching liberal).
 *
 * Espera coluna de email em B (índice 1) que é onde o Forms nativo grava.
 */
function getLastAssetsForm_(email) {
  if (!email) return null;
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = getSheetWithFallback_(ss, CONFIG.assetsSheet,
    ['Assets Management', 'Asset Management', 'Assets', 'Respostas ao formulário 1']);
  if (!sheet || sheet.getLastRow() < 2) return null;

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

  // Acha coluna de email (header tipo "Endereço de e-mail" ou similar)
  let emailIdx = headers.findIndex(h => /e-?mail/i.test(String(h)));
  if (emailIdx < 0) emailIdx = 1; // fallback pra col B (padrão do Forms)

  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  const target = String(email).trim().toLowerCase();

  // Itera de baixo pra cima — pega a última submissão do driver
  for (let i = data.length - 1; i >= 0; i--) {
    const rowEmail = String(data[i][emailIdx] || '').trim().toLowerCase();
    if (rowEmail === target) {
      const obj = { _row: i + 2 };
      for (let j = 0; j < headers.length; j++) {
        const key = String(headers[j] || '').trim();
        if (!key) continue;
        let val = data[i][j];
        if (val instanceof Date) val = val.toISOString();
        obj[key] = val;
      }
      return obj;
    }
  }
  return null;
}

/**
 * v5.23: grava nova linha na aba Assets Management.
 * Faz upload das 4 fotos do veículo pro Drive (base64 → arquivo) e grava as URLs.
 *
 * Ordem das colunas (A-AC, 29 colunas) — mesma do Forms nativo:
 *   A  Carimbo de data/hora
 *   B  Endereço de e-mail
 *   C  Nome Completo
 *   D  VID
 *   E  Pais
 *   F  Horas e dias trabalhados [8]
 *   G  Horas e dias trabalhados [9]
 *   H  Dias mapeou
 *   I  Dias chuva
 *   J  Dias mecânico
 *   K  Vai trabalhar fim de semana
 *   L  Odômetro
 *   M  Targets
 *   N  Placa
 *   O  Quando recebeu carro
 *   P  Quantos discos
 *   Q  Disco em uso
 *   R  Códigos outros discos
 *   S  Quantos celulares
 *   T  Modelo celular
 *   U  IMEI
 *   V  Bafômetros
 *   W  Cidade
 *   X  Modo hotel
 *   Y  Foto frontal
 *   Z  Foto lat direita
 *   AA Foto lat esquerda
 *   AB Foto traseira
 *   AC Comentários
 *
 * Payload esperado: ver assets.html (campos camelCase).
 */
function saveAssetWeekly_(data) {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = getSheetWithFallback_(ss, CONFIG.assetsSheet,
    ['Assets Management', 'Asset Management', 'Assets', 'Respostas ao formulário 1']);
  if (!sheet) throw new Error('Aba Assets Management não encontrada');

  const photos = data.photos || {};
  const folder = getAssetsPhotoFolder_();
  const safeDriverName = String(data.driverName || 'unknown')
    .replace(/[^a-zA-Z0-9_-]/g, '_').substring(0, 30);
  const timestamp = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyy-MM-dd_HH-mm-ss');

  const photoUrls = { front: '', right: '', left: '', back: '' };
  ['front', 'right', 'left', 'back'].forEach(function(key) {
    const p = photos[key];
    if (p && p.base64) {
      try {
        photoUrls[key] = uploadAssetPhotoToDrive_(p, safeDriverName, timestamp, key, folder);
      } catch (err) {
        Logger.log('[saveAssetWeekly_] falha upload foto ' + key + ': ' + err);
      }
    }
  });

  sheet.appendRow([
    new Date(),                                        // A
    data.driverEmail || '',                            // B
    data.driverName || '',                             // C
    data.vid || '',                                    // D
    data.country || '',                                // E
    data.hoursWeek1 || '',                             // F
    data.hoursWeek2 || '',                             // G
    data.daysMapped || '',                             // H
    data.daysRain || '',                               // I
    data.daysMechanic || '',                           // J
    data.workingWeekend || '',                         // K
    data.odometer || '',                               // L
    data.targets || '',                                // M
    data.licensePlate || '',                           // N
    data.vehicleReceivedDate || '',                    // O
    data.diskCount || '',                              // P
    data.diskInUse || '',                              // Q
    data.disksOther || '',                             // R
    data.phoneCount || '',                             // S
    data.phoneModel || '',                             // T
    data.phoneImei || '',                              // U
    data.breathalyzerCount || '',                      // V
    data.city || '',                                   // W
    data.hotelMode || '',                              // X
    photoUrls.front || '',                             // Y
    photoUrls.right || '',                             // Z
    photoUrls.left || '',                              // AA
    photoUrls.back || '',                              // AB
    data.comments || '',                               // AC
  ]);

  // v5.86: confirmação disco a disco → aba SSD Tracking. Falha aqui NÃO derruba o
  // envio (a linha do relatório já foi gravada; reenviar duplicaria).
  let diskRows = 0, diskError = '';
  if (Array.isArray(data.disks) || data.noNewDisks) {
    try {
      diskRows = saveDiskLedger_(ss, data, sheet.getLastRow());
    } catch (err) {
      diskError = String(err);
      Logger.log('[saveAssetWeekly_] falha ao gravar SSD Tracking: ' + err);
    }
  }

  return { message: 'Asset weekly report saved', photoUrls: photoUrls, diskRows: diskRows, diskError: diskError };
}

// ================================================================
// v5.86: SSD TRACKING — onde está cada disco
// ================================================================
/**
 * Toda semana o motorista confirma, um por um, os discos que estão no nome
 * dele: "Está comigo", "Devolvi" ou "Entregue a <motorista>". Também informa
 * os discos novos que recebeu (ou confirma que não recebeu nenhum) e confirma
 * os discos que outros motoristas disseram que entregaram pra ele.
 *
 * Aba "SSD Tracking" (auto-criada), 1 linha por disco por relatório:
 *   A Data/Hora | B E-mail | C Motorista | D País | E VID(s) | F Disco |
 *   G Status | H Outro motorista (e-mail) | I Outro motorista | J Linha no Assets Management
 *
 * Status (coluna G, texto legível — pode corrigir à mão, o parser tira acento):
 *   Está comigo · Devolvi · Entregue a (H/I = quem recebeu) · Recebi (H/I = de quem,
 *   se veio de transferência) · Não recebi (negou transferência; H/I = quem disse
 *   que entregou → o disco volta pra lista dele) · Não reconheço · Nenhum disco novo
 *
 * Quem está com o disco = resultado da última linha daquele disco.
 */
const DISK_STATUS_LABELS_ = {
  with_me: 'Está comigo',
  returned: 'Devolvi',
  handed: 'Entregue a',
  received: 'Recebi',
  not_received: 'Não recebi',
  unknown: 'Não reconheço',
  none_new: 'Nenhum disco novo',
  swap_out: 'Cheio — saiu da câmera',      // v5.88: troca de disco na câmera (desligada na v6.02; linhas antigas continuam valendo)
  swap_in: 'Colocou na câmera',
  give: 'Passou pra outro motorista',     // v6.02: troca de disco ENTRE motoristas (disk-swap.html) — quem entregou
  take: 'Pegou de outro motorista',       // v6.02: idem — quem recebeu
};

function diskNorm_(s) {
  return String(s || '').toUpperCase().trim()
    .replace(/^S\/?N\s*[:#-]\s*/, '')     // "SN: S6EP…" / "S/N-…"
    .replace(/[\s.]/g, '');
}

function diskValid_(code) {
  return /^[A-Z0-9-]{5,40}$/.test(code) && /\d/.test(code);
}

function diskStatusCode_(label) {
  const n = String(label || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().trim();
  if (!n) return '';
  if (DISK_STATUS_LABELS_[n]) return n;                 // já veio como código
  if (/^esta comigo|^comigo/.test(n)) return 'with_me';
  if (/^devolv/.test(n)) return 'returned';
  if (/^entregue/.test(n)) return 'handed';
  if (/^nao recebi/.test(n)) return 'not_received';
  if (/^recebi/.test(n)) return 'received';
  if (/^nao reconhe/.test(n)) return 'unknown';
  if (/^nenhum/.test(n)) return 'none_new';
  if (/^cheio/.test(n)) return 'swap_out';
  if (/^coloc|^na camera/.test(n)) return 'swap_in';
  if (/^passou/.test(n)) return 'give';
  if (/^pegou/.test(n)) return 'take';
  return '';
}

function getDiskLedgerSheet_(ss, create) {
  let sh = ss.getSheetByName(CONFIG.diskLedgerSheet);
  if (!sh && create) {
    sh = ss.insertSheet(CONFIG.diskLedgerSheet);
    sh.appendRow(['Data/Hora', 'E-mail do motorista', 'Motorista', 'País', 'VID(s)', 'Disco', 'Status',
                  'Outro motorista (e-mail)', 'Outro motorista', 'Linha no Assets Management']);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, 10).setFontWeight('bold');
    Logger.log('[SSD Tracking] aba criada');
  }
  return sh;
}

function saveDiskLedger_(ss, data, reportRow) {
  const sh = getDiskLedgerSheet_(ss, true);
  const email = String(data.driverEmail || '').trim();
  const base = [email, data.driverName || '', data.country || '', data.vid || ''];
  const touched = {};
  touched[email] = true;
  let n = 0;

  (Array.isArray(data.disks) ? data.disks : []).forEach(function(d) {
    const code = diskNorm_(d && d.code);
    const st = diskStatusCode_(d && d.status);
    if (!diskValid_(code) || !st || st === 'none_new') {
      Logger.log('[SSD Tracking] item ignorado: ' + JSON.stringify(d));
      return;
    }
    let otherEmail = '', otherName = '';
    if (st === 'handed') { otherEmail = d.toEmail || ''; otherName = d.toName || ''; }
    if (st === 'received' || st === 'not_received') { otherEmail = d.fromEmail || ''; otherName = d.fromName || ''; }
    if (otherEmail) touched[String(otherEmail).trim()] = true;
    sh.appendRow([new Date()].concat(base, [code, DISK_STATUS_LABELS_[st], otherEmail, otherName, reportRow || '']));
    n++;
  });

  if (data.noNewDisks) {
    sh.appendRow([new Date()].concat(base, ['', DISK_STATUS_LABELS_.none_new, '', '', reportRow || '']));
    n++;
  }

  // Dropdown de discos do check-in tem cache de 30 min por motorista.
  try { CacheService.getScriptCache().removeAll(Object.keys(touched).map(function(e) { return 'checkin_ssds_' + e; })); } catch (e) {}
  Logger.log('[SSD Tracking] ' + n + ' linha(s) de ' + email);
  return n;
}

/**
 * Discos no nome do motorista + transferências pendentes pra ele.
 * Retorna { disks: [{code, source, since, status, deniedBy}], incoming: [{code, fromEmail, fromName, at}],
 *           known, inUse }
 *   source 'ledger' = já confirmou por aqui; 'report' = ainda não usou o formulário
 *   novo → lista vem do último relatório semanal (mesma fonte do dropdown do check-in).
 */
/**
 * v5.87: lê a aba SSD Tracking inteira e roda a máquina de estados — fonte
 * comum do getDriverDisks_ (um motorista) e do getDiskOverview_ (página de discos).
 * rows = linhas em ordem cronológica; state[código] = onde o disco está agora.
 */
function readDiskLedger_(ss) {
  const sh = getDiskLedgerSheet_(ss, false);
  // confirmed[e-mail] = última confirmação do RELATÓRIO SEMANAL (troca de disco não conta);
  // camera[e-mail] = { code, at } do último disco que o motorista colocou na câmera numa troca.
  const out = { rows: [], state: {}, confirmed: {}, camera: {} };
  if (!sh || sh.getLastRow() < 2) return out;

  out.rows = sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues()
    .map(function(r, i) {
      return {
        i: i, ts: r[0] instanceof Date ? r[0].getTime() : 0,
        email: String(r[1] || '').trim().toLowerCase(), name: String(r[2] || '').trim(),
        country: String(r[3] || '').trim(), vid: String(r[4] || '').trim(),
        code: diskNorm_(r[5]), st: diskStatusCode_(r[6]),
        otherEmail: String(r[7] || '').trim().toLowerCase(), otherName: String(r[8] || '').trim(),
        reportRow: r[9] || '',
      };
    })
    .sort(function(a, b) { return (a.ts - b.ts) || (a.i - b.i); });

  const state = out.state;
  out.rows.forEach(function(r) {
    const isSwap = r.st === 'swap_in' || r.st === 'swap_out';
    const isXfer = r.st === 'give' || r.st === 'take';   // v6.02: troca entre motoristas
    // Troca (na câmera ou entre motoristas) NÃO conta como confirmação do relatório semanal.
    if (r.email && !isSwap && !isXfer) out.confirmed[r.email] = Math.max(out.confirmed[r.email] || 0, r.ts);
    if (r.st === 'swap_in' && r.code && r.email) out.camera[r.email] = { code: r.code, at: r.ts };
    if (!r.code || !r.st || r.st === 'none_new') return;
    const s = state[r.code] || (state[r.code] = { code: r.code, holder: '', holderName: '', pendingTo: '', pendingToName: '', pendingFrom: '', pendingFromName: '' });
    s.at = r.ts; s.status = r.st; s.deniedBy = ''; s.by = r.email; s.byName = r.name; s.country = r.country || s.country || '';
    if (r.st === 'with_me' || r.st === 'received') {
      s.holder = r.email; s.holderName = r.name; s.pendingTo = ''; s.pendingToName = '';
    } else if (isSwap) {
      // Troca na câmera: o disco continua com o motorista; muda só se está cheio ou na câmera.
      s.holder = r.email; s.holderName = r.name; s.pendingTo = ''; s.pendingToName = '';
      s.fill = r.st === 'swap_out' ? 'full' : 'in_camera'; s.fillAt = r.ts;
    } else if (isXfer) {
      // v6.02: troca entre motoristas — o disco vai DIRETO pra quem recebeu (sem esperar a
      // confirmação do outro). Recebeu alguém de fora da lista (sem e-mail) → sai da conta de todos.
      const to = r.st === 'take' ? r.email : r.otherEmail;
      s.holder = to; s.holderName = r.st === 'take' ? r.name : r.otherName;
      s.pendingTo = ''; s.pendingToName = '';
    } else if (r.st === 'returned' || r.st === 'unknown') {
      s.holder = ''; s.holderName = ''; s.pendingTo = ''; s.pendingToName = '';
    } else if (r.st === 'handed') {
      s.holder = ''; s.holderName = ''; s.pendingTo = r.otherEmail; s.pendingToName = r.otherName;
      s.pendingFrom = r.email; s.pendingFromName = r.name;
    } else if (r.st === 'not_received') {
      // Quem "recebeu" negou: o disco volta pra quem disse que entregou.
      s.holder = s.pendingTo === r.email ? s.pendingFrom : (r.otherEmail || s.pendingFrom || '');
      s.holderName = s.holder === s.pendingFrom ? s.pendingFromName : r.otherName;
      s.pendingTo = ''; s.pendingToName = '';
      s.deniedBy = r.name || r.email;
    }
  });
  return out;
}

function getDriverDisks_(email) {
  const target = String(email || '').trim().toLowerCase();
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const ledger = readDiskLedger_(ss);
  const state = ledger.state;
  // v5.88/v6.02: troca de disco não conta como "já confirmou" — senão quem só trocou perderia
  // os outros discos do último relatório na lista do formulário semanal.
  const known = !!ledger.confirmed[target];

  const iso = function(ms) { return ms ? new Date(ms).toISOString() : ''; };
  const disks = [], incoming = [];
  Object.keys(state).forEach(function(k) {
    const s = state[k];
    if (s.holder === target) disks.push({ code: s.code, source: 'ledger', since: iso(s.at), status: s.status, deniedBy: s.deniedBy || '' });
    if (s.pendingTo && s.pendingTo === target) incoming.push({ code: s.code, fromEmail: s.pendingFrom, fromName: s.pendingFromName, at: iso(s.at) });
  });

  // Ainda não usou a confirmação: parte do último relatório semanal, tirando os
  // discos que a aba já sabe onde estão (com outro motorista, devolvidos…).
  let inUse = '';
  let reportAt = '';
  try {
    const last = getDriverAssets_(null, email);
    if (last) { inUse = diskNorm_(last.discInUse); reportAt = last.lastUpdate || ''; }
    // v5.88: trocou de disco depois do último relatório → o da câmera é o da troca.
    const cam = ledger.camera[target];
    if (cam && (!reportAt || cam.at >= Date.parse(reportAt))) inUse = cam.code;
    if (!known) {
      // Mesma lista do dropdown do check-in (getDriverSsdsByEmail_), sem reler a aba
      // quando o relatório por e-mail já veio; sem ele, cai no VID (Forms antigo).
      const list = last
        ? [{ code: last.discInUse, inUse: true }].concat((last.otherDiscs || []).map(function(c) { return { code: c, inUse: false }; }))
        : getDriverSsdsByEmail_(email);
      list.forEach(function(x) {
        const code = diskNorm_(x.code);
        if (!diskValid_(code) || state[code] || disks.some(function(d) { return d.code === code; })) return;
        disks.push({ code: code, source: 'report', since: reportAt, status: '', deniedBy: '' });
        if (x.inUse && !inUse) inUse = code;
      });
    }
  } catch (err) {
    Logger.log('[getDriverDisks_] último relatório falhou: ' + err);
  }

  disks.sort(function(a, b) { return a.code < b.code ? -1 : a.code > b.code ? 1 : 0; });
  return { disks: disks, incoming: incoming, known: known, inUse: inUse };
}

/**
 * v5.87: visão geral de TODOS os discos (página disks.html).
 * Mesma regra do getDriverDisks_, só que pro time inteiro e lendo cada aba UMA vez:
 *   - disco que já passou pela confirmação → onde a SSD Tracking diz que ele está;
 *   - motorista que ainda não confirmou nada → discos do último relatório semanal
 *     dele (source 'report'), tirando os que a SSD Tracking já sabe onde estão.
 * Retorna { disks:[…], events:[…] (linhas da SSD Tracking, mais nova primeiro), drivers:[…] }
 *   disks[].kind: 'in_use' (com um motorista) | 'transit' (entregue, falta o outro confirmar)
 *                 | 'returned' (devolvido) | 'unknown' (motorista disse que não reconhece)
 */
function getDiskOverview_() {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const ledger = readDiskLedger_(ss);
  const iso = function(ms) { return ms ? new Date(ms).toISOString() : ''; };

  const drivers = getActiveDrivers(true, true).filter(function(d) { return !d.nonField; });   // v5.99: não-campo não tem disco nem confirmação semanal
  const drv = {};
  drivers.forEach(function(d) { drv[String(d.email).trim().toLowerCase()] = d; });

  // v5.88: "confirmou" = relatório semanal; troca de disco não conta.
  const lastConfirm = ledger.confirmed;

  // Último relatório semanal de cada motorista (por e-mail) e de cada VID (Forms antigo, sem e-mail).
  const rep = latestAssetReportsIndex_(ss);
  // Disco na câmera = o da troca mais nova, se ela for depois do último relatório; senão o do relatório.
  const cameraOf = function(email, r) {
    const cam = ledger.camera[email];
    if (cam && (!r || cam.at >= Date.parse(r.at))) return cam.code;
    return r ? r.inUse : '';
  };

  const disks = [];
  Object.keys(ledger.state).forEach(function(k) {
    const s = ledger.state[k];
    const kind = s.holder ? 'in_use' : s.pendingTo ? 'transit' : (s.status === 'unknown' ? 'unknown' : 'returned');
    const holder = drv[s.holder];
    const r = s.holder ? rep.byEmail[s.holder] : null;
    disks.push({
      code: s.code, kind: kind, source: 'ledger', at: iso(s.at), status: s.status,
      holderEmail: s.holder, holderName: (holder && holder.name) || s.holderName || '',
      country: (holder && holder.country) || s.country || '',
      inUseNow: !!s.holder && cameraOf(s.holder, r) === s.code,
      fill: s.fill || '', fillAt: iso(s.fillAt),
      byEmail: s.by || '', byName: s.byName || '',
      fromEmail: kind === 'transit' ? s.pendingFrom : '', fromName: kind === 'transit' ? s.pendingFromName : '',
      toEmail: kind === 'transit' ? s.pendingTo : '', toName: kind === 'transit' ? ((drv[s.pendingTo] && drv[s.pendingTo].name) || s.pendingToName) : '',
      deniedBy: s.deniedBy || '',
    });
  });

  let vidByEmail = null;
  drivers.forEach(function(d) {
    const em = String(d.email).trim().toLowerCase();
    if (lastConfirm[em]) return;                       // já confirmou: a SSD Tracking manda
    let r = rep.byEmail[em];
    if (!r) {
      if (!vidByEmail) { try { vidByEmail = vidByEmailLight_(ss); } catch (err) { vidByEmail = {}; Logger.log('[getDiskOverview_] VID index falhou: ' + err); } }
      const v = vidByEmail[em];
      r = v ? rep.byVid[v] : null;
    }
    if (!r) return;
    r.codes.forEach(function(code) {
      if (ledger.state[code]) return;
      disks.push({
        code: code, kind: 'in_use', source: 'report', at: r.at, status: '',
        holderEmail: em, holderName: d.name, country: d.country, inUseNow: cameraOf(em, r) === code, fill: '', fillAt: '',
        byEmail: '', byName: '', fromEmail: '', fromName: '', toEmail: '', toName: '', deniedBy: '',
      });
    });
  });

  const events = ledger.rows.slice().reverse().map(function(r) {
    const d = drv[r.email];
    return {
      at: iso(r.ts), email: r.email, name: (d && d.name) || r.name, country: (d && d.country) || r.country,
      vid: r.vid, code: r.code, status: r.st, otherEmail: r.otherEmail,
      otherName: (drv[r.otherEmail] && drv[r.otherEmail].name) || r.otherName,
    };
  });

  let swaps = [];
  try { swaps = readDiskSwaps_(ss, drv); } catch (err) { Logger.log('[getDiskOverview_] trocas falharam: ' + err); }

  return {
    disks: disks,
    events: events,
    swaps: swaps,
    drivers: drivers.map(function(d) {
      const em = String(d.email).trim().toLowerCase();
      return { email: em, name: d.name, country: d.country, situation: d.situation, lastConfirm: iso(lastConfirm[em]) };
    }),
    generatedAt: new Date().toISOString(),
  };
}

/** Assets Management lida uma vez: último relatório por e-mail (layout assets.html) e por VID. */
function latestAssetReportsIndex_(ss) {
  const out = { byEmail: {}, byVid: {} };
  const sheet = getSheetWithFallback_(ss, CONFIG.assetsSheet, ['Assets Management', 'Assets']);
  if (!sheet || sheet.getLastRow() < 2) return out;
  const data = sheet.getDataRange().getValues();
  const pickE = {}, pickV = {};
  for (let i = 1; i < data.length; i++) {
    const ts = data[i][0];
    if (!(ts instanceof Date)) continue;
    const off = /@/.test(String(data[i][1] || '')) ? 1 : 0;   // mesma detecção do getDriverAssets_
    if (off === 1) {
      const em = String(data[i][1]).trim().toLowerCase();
      if (!pickE[em] || ts > pickE[em].ts) pickE[em] = { ts: ts, i: i, off: off };
    }
    const rawVid = data[i][2 + off];
    const toks = String(rawVid === 0 ? '0' : (rawVid || '')).match(/\d{4,6}/g) || [];
    toks.forEach(function(v) { if (!pickV[v] || ts > pickV[v].ts) pickV[v] = { ts: ts, i: i, off: off }; });
  }
  const parse = function(p) {
    const row = data[p.i];
    const toks = function(v) {
      return String(v || '').split(/[\s,;\/]+/).map(diskNorm_).filter(diskValid_);
    };
    const inUse = toks(row[15 + p.off])[0] || '';
    const codes = [];
    [inUse].concat(toks(row[16 + p.off])).forEach(function(c) { if (c && codes.indexOf(c) < 0) codes.push(c); });
    return { at: p.ts.toISOString(), inUse: inUse, codes: codes };
  };
  Object.keys(pickE).forEach(function(k) { out.byEmail[k] = parse(pickE[k]); });
  Object.keys(pickV).forEach(function(k) { out.byVid[k] = parse(pickV[k]); });
  return out;
}

/** e-mail → VID atual da VID CALENDAR. Versão leve do buildVidIndexByEmail_ (sem QC/mirror). */
function vidByEmailLight_(ss) {
  const sheet = getSheetWithFallback_(ss, CONFIG.vidCalendarSheet, ['VID CALENDAR', 'VID Calendar', 'VID Monthly Calendar']);
  if (!sheet || sheet.getLastRow() < 14) return {};
  const headers = sheet.getRange(13, 1, 1, sheet.getLastColumn()).getValues()[0]
    .map(function(h) { return String(h || '').trim().toLowerCase(); });
  const vidIdx = headers.indexOf('vid');
  let emIdx = -1;
  ['current/last driver', 'driver email', 'email'].some(function(n) { emIdx = headers.indexOf(n); return emIdx >= 0; });
  if (vidIdx < 0 || emIdx < 0) return {};
  const out = {};
  sheet.getRange(14, 1, sheet.getLastRow() - 13, sheet.getLastColumn()).getValues().forEach(function(r) {
    const em = String(r[emIdx] || '').trim().toLowerCase();
    const v = String(r[vidIdx] || '').trim();
    if (em && em !== 'no driver' && /@/.test(em) && v) out[em] = (v.match(/\d{4,6}/) || [v])[0];
  });
  return out;
}

// ================================================================
// v6.01: PAUSE / RESUME (app dos motoristas) + OPS LEAD DO DIA
// ================================================================
/*
 * PAUSA — pedido do time (dez/2026): depois do check-in, a home do app tem PAUSE. O motorista
 * conta o que aconteceu (acidente, carro, equipamento…) e a turma dos relatórios recebe e-mail na
 * hora. Pausado, o app mostra RESUME e CHECKOUT (pra quem não volta). O tempo de pausa CONTA como
 * jornada remunerada — a jornada continua sendo check-in → checkout; a pausa só fica registrada.
 *
 * Aba "Driver Pauses" (auto-criada), uma linha por pausa:
 *   A Pause ID | B Paused At | C Date (local) | D Driver Email | E Driver Name | F Country | G Reason |
 *   H What happened | I Lat | J Lng | K Resumed At | L Ended By (resume/checkout) | M Pause (min) |
 *   N Phone Time | O Email Notice | P Submission ID
 * Pausa "aberta" = sem Resumed At e com menos de PAUSE_OPEN_MAX_H horas.
 */
const PAUSE_OPEN_MAX_H_ = 20;
const PAUSE_REASONS_ = {
  accident: { pt: 'Acidente', en: 'Accident', es: 'Accidente', icon: '🚨' },
  mech:     { pt: 'Problema no carro', en: 'Vehicle problem', es: 'Problema con el auto', icon: '🔧' },
  tech:     { pt: 'Câmera / equipamento', en: 'Camera / equipment', es: 'Cámara / equipos', icon: '📷' },
  disks:    { pt: 'Discos', en: 'Disks', es: 'Discos', icon: '💾' },
  weather:  { pt: 'Clima', en: 'Weather', es: 'Clima', icon: '☁' },
  other:    { pt: 'Outro motivo', en: 'Other', es: 'Otro motivo', icon: '📝' },
};
const PAUSE_HEADERS_ = ['Pause ID', 'Paused At', 'Date (local)', 'Driver Email', 'Driver Name', 'Country', 'Reason',
  'What happened', 'Lat', 'Lng', 'Resumed At', 'Ended By', 'Pause (min)', 'Phone Time', 'Email Notice', 'Submission ID'];

function pauseReasonLabel_(key) {
  const r = PAUSE_REASONS_[key];
  return r ? r.en + ' / ' + r.pt : String(key || '');
}
/** Volta da etiqueta gravada ("Accident / Acidente") pra chave (accident). */
function pauseReasonKey_(label) {
  const s = String(label || '').trim();
  const k = Object.keys(PAUSE_REASONS_).filter(function(x) { return pauseReasonLabel_(x) === s || x === s; })[0];
  return k || 'other';
}

function getPausesSheet_(ss, create) {
  let sh = ss.getSheetByName(CONFIG.pausesSheet);
  if (!sh && create) {
    sh = ss.insertSheet(CONFIG.pausesSheet);
    sh.getRange(1, 1, 1, PAUSE_HEADERS_.length).setValues([PAUSE_HEADERS_])
      .setFontWeight('bold').setBackground('#FEF3C7');
    sh.setFrozenRows(1);
    Logger.log('[Pause] aba "' + CONFIG.pausesSheet + '" criada');
  }
  return sh;
}

/** Fuso pra MOSTRAR a hora no e-mail: EUA/Canadá pela coordenada; LATAM pelo país. */
function pauseTz_(country, lat, lng) {
  if (isNaCountry_(country)) return naTimeZone_(country, lat, lng);
  const c = normCountry_(country);
  const map = {
    argentina: ['America/Argentina/Buenos_Aires', 'ART'], mexico: ['America/Mexico_City', 'CST'],
    colombia: ['America/Bogota', 'COT'], peru: ['America/Lima', 'PET'], chile: ['America/Santiago', 'CLT'],
  };
  const hit = map[c];
  return hit ? { tz: hit[0], abbr: hit[1] } : { tz: 'America/Sao_Paulo', abbr: 'BRT' };
}

/** EUA/Canadá → destinatários NA; resto → recipients. PAUSE_NOTIFY (Script Property) soma gente nos dois. */
function pauseRecipients_(country) {
  const base = isNaCountry_(country) ? naReportRecipients_() : EMAIL_CONFIG.recipients;
  let extra = '';
  try { extra = String(PropertiesService.getScriptProperties().getProperty('PAUSE_NOTIFY') || '').trim(); } catch (e) {}
  const seen = {};
  return (base + ',' + extra).split(/[,;\s]+/).map(function(s) { return s.trim(); })
    .filter(function(s) { const k = s.toLowerCase(); if (!s || s.indexOf('@') < 0 || seen[k]) return false; seen[k] = 1; return true; })
    .join(', ');
}

/**
 * Pausa aberta mais recente do motorista (ou a do pauseId). Lê só o fim da aba — pausa aberta é
 * sempre recente. → { id, row, at (Date), reasonKey, note } | null
 */
function findOpenPause_(sh, email, pauseId) {
  if (!sh || sh.getLastRow() < 2) return null;
  const em = String(email || '').trim().toLowerCase();
  const last = sh.getLastRow();
  const n = Math.min(last - 1, 800);
  const first = last - n + 1;
  const rows = sh.getRange(first, 1, n, 13).getValues();
  const now = Date.now();
  for (let i = rows.length - 1; i >= 0; i--) {
    const r = rows[i];
    if (String(r[3] || '').trim().toLowerCase() !== em) continue;
    if (pauseId && String(r[0]) !== String(pauseId)) continue;
    const at = r[1] instanceof Date ? r[1] : null;
    if (!at) continue;
    const open = !(r[10] instanceof Date) && String(r[10] || '').trim() === '';
    if (!open) { if (pauseId) return null; continue; }
    if ((now - at.getTime()) / 3600000 > PAUSE_OPEN_MAX_H_) { if (pauseId) return null; continue; }
    return { id: String(r[0]), row: first + i, at: at, reasonKey: pauseReasonKey_(r[6]), note: String(r[7] || '') };
  }
  return null;
}

function pauseOut_(p) {
  return p ? { id: p.id, at: p.at.toISOString(), reason: p.reasonKey, note: p.note } : null;
}

/** POST pauseShift — { driverEmail, driverName, country, reason, note, lat?, lng?, clientTime?, submissionId } */
function pauseShift_(data) {
  const email = String(data.driverEmail || data.email || '').trim().toLowerCase();
  if (!email || email.indexOf('@') < 0) return { success: false, error: 'e-mail do motorista obrigatório' };
  const reason = String(data.reason || '').trim().toLowerCase();
  if (!PAUSE_REASONS_[reason]) return { success: false, error: 'motivo da pausa inválido' };
  const note = String(data.note || '').replace(/\r\n?/g, '\n').trim().slice(0, 2000);
  if (note.length < 3) return { success: false, error: 'conte o que aconteceu' };

  const cache = CacheService.getScriptCache();
  const sid = String(data.submissionId || '').slice(0, 80);
  if (sid) {
    const hit = cache.get('pause_sub_' + sid);
    if (hit) return JSON.parse(hit);   // reenvio do mesmo toque (retry) — já gravado
  }

  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sh = getPausesSheet_(ss, true);
  // Já está pausado (outro celular / toque repetido): devolve a pausa que existe, sem linha nova.
  const open = findOpenPause_(sh, email);
  if (open) return { success: true, already: true, pause: pauseOut_(open) };

  const now = new Date();
  const name = String(data.driverName || '').trim().slice(0, 120);
  const country = String(data.country || '').trim().slice(0, 60);
  const lat = isFinite(parseFloat(data.lat)) ? Math.round(parseFloat(data.lat) * 1e6) / 1e6 : '';
  const lng = isFinite(parseFloat(data.lng)) ? Math.round(parseFloat(data.lng) * 1e6) / 1e6 : '';
  const tz = pauseTz_(country, lat, lng);
  const id = 'P-' + Utilities.formatDate(now, 'America/Sao_Paulo', 'yyyyMMdd-HHmmss') + '-' +
    Math.random().toString(36).slice(2, 6);

  // appendRow é atômico (sem LockService: o lock do script é o mesmo dos relatórios pesados — ver saveCheckin)
  sh.appendRow([id, now, Utilities.formatDate(now, tz.tz, 'yyyy-MM-dd'), email, accessReqCell_(name), accessReqCell_(country),
    pauseReasonLabel_(reason), accessReqCell_(note), lat, lng, '', '', '',
    accessReqCell_(String(data.clientTime || '').slice(0, 60)), '', accessReqCell_(sid)]);
  const rowNum = sh.getLastRow();

  let mail = '';
  try {
    const to = sendPauseEmail_('pause', { name: name || email, email: email, country: country, reason: reason,
      note: note, at: now, tz: tz, lat: lat, lng: lng });
    mail = 'Enviado ' + Utilities.formatDate(new Date(), tz.tz, 'dd/MM HH:mm') + ' → ' + to;
  } catch (err) {
    mail = 'FALHOU: ' + err;
    Logger.log('[Pause] e-mail da pausa falhou: ' + err);
  }
  try { sh.getRange(rowNum, 15).setValue(accessReqCell_(mail)); } catch (e) {}
  Logger.log('[Pause] ' + email + ' pausou (' + reason + ') · ' + id + ' · ' + mail);

  const result = { success: true, pause: { id: id, at: now.toISOString(), reason: reason, note: note } };
  if (sid) { try { cache.put('pause_sub_' + sid, JSON.stringify(result), 21600); } catch (e) {} }
  return result;
}

/**
 * POST resumeShift — { driverEmail, pauseId?, submissionId? }. Também roda no checkout (endedBy='checkout'):
 * fecha a pausa aberta com a hora do checkout. Sem pausa aberta → { success, resumed:false } (não é erro).
 */
function resumeShift_(data, endedBy) {
  const email = String(data.driverEmail || data.email || '').trim().toLowerCase();
  if (!email || email.indexOf('@') < 0) return { success: false, error: 'e-mail do motorista obrigatório' };
  const cache = CacheService.getScriptCache();
  const sid = endedBy === 'resume' ? String(data.submissionId || '').slice(0, 80) : '';
  if (sid) {
    const hit = cache.get('resume_sub_' + sid);
    if (hit) return JSON.parse(hit);
  }

  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sh = getPausesSheet_(ss, false);
  const open = sh ? findOpenPause_(sh, email, data.pauseId) : null;
  if (!open) return { success: true, resumed: false, message: 'nenhuma pausa aberta' };

  const now = new Date();
  const mins = Math.max(0, Math.round((now.getTime() - open.at.getTime()) / 60000));
  sh.getRange(open.row, 11, 1, 3).setValues([[now, endedBy, mins]]);

  // País/nome/coordenada da própria linha da pausa (o checkout nem sempre manda país)
  const r = sh.getRange(open.row, 1, 1, 10).getValues()[0];
  const country = String(r[5] || data.country || '');
  const tz = pauseTz_(country, r[8], r[9]);
  try {
    sendPauseEmail_(endedBy === 'checkout' ? 'checkout' : 'resume', {
      name: String(r[4] || data.driverName || email), email: email, country: country, reason: open.reasonKey,
      note: open.note, at: now, pausedAt: open.at, minutes: mins, tz: tz, lat: r[8], lng: r[9],
    });
  } catch (err) {
    Logger.log('[Pause] e-mail do ' + endedBy + ' falhou: ' + err);
  }
  Logger.log('[Pause] ' + email + ' ' + endedBy + ' · ' + open.id + ' · ' + mins + ' min');

  const result = { success: true, resumed: true, pauseId: open.id, minutes: mins, endedBy: endedBy };
  if (sid) { try { cache.put('resume_sub_' + sid, JSON.stringify(result), 21600); } catch (e) {} }
  return result;
}

/** GET getShiftState&email= → { success, pause: {id, at, reason, note} | null } */
function getShiftState_(email) {
  const em = String(email || '').trim().toLowerCase();
  if (!em || em.indexOf('@') < 0) return { success: false, error: 'email obrigatório' };
  const sh = getPausesSheet_(SpreadsheetApp.openById(CONFIG.spreadsheetId), false);
  return { success: true, pause: pauseOut_(sh ? findOpenPause_(sh, em) : null) };
}

function pauseDur_(mins) {
  const h = Math.floor(mins / 60), m = mins % 60;
  if (!h) return m + ' min';
  return h + 'h' + (m ? String(m).padStart(2, '0') : '');
}

/**
 * E-mail da pausa / retomada / checkout em pausa. EUA/Canadá em inglês; resto em português.
 * Retorna a lista de destinatários usada. Lança se o MailApp falhar (quem chama registra).
 */
function sendPauseEmail_(kind, x) {
  const to = pauseRecipients_(x.country);
  if (!to) throw new Error('sem destinatários');
  const en = isNaCountry_(x.country);
  const R = PAUSE_REASONS_[x.reason] || PAUSE_REASONS_.other;
  const reasonTxt = en ? R.en : R.pt;
  const fmt = function(d) { return Utilities.formatDate(d, x.tz.tz, en ? 'MMM d, h:mm a' : 'dd/MM HH:mm') + ' ' + x.tz.abbr; };
  const accident = x.reason === 'accident';

  let subject, title, color;
  if (kind === 'pause') {
    subject = (accident ? '🚨 ' : '⏸ ') + (en ? 'Paused' : 'Pausa') + ' · ' + x.name + ' · ' + reasonTxt;
    title = en ? x.name + ' paused the shift' : x.name + ' pausou o dia';
    color = accident ? '#B91C1C' : '#B45309';
  } else if (kind === 'resume') {
    subject = '▶ ' + (en ? 'Resumed' : 'Retomou') + ' · ' + x.name + ' · ' + (en ? 'paused ' : 'pausa de ') + pauseDur_(x.minutes);
    title = en ? x.name + ' is back on the road' : x.name + ' retomou o trabalho';
    color = '#15803D';
  } else {
    subject = '⏹ ' + (en ? 'Checked out while paused' : 'Encerrou o dia em pausa') + ' · ' + x.name + ' · ' + pauseDur_(x.minutes);
    title = en ? x.name + ' checked out without resuming' : x.name + ' fez checkout sem retomar';
    color = '#334155';
  }

  const rows = [];
  const add = function(k, v) { rows.push('<tr><td style="padding:6px 12px 6px 0;color:#64748B;white-space:nowrap;vertical-align:top">' + k + '</td><td style="padding:6px 0;color:#0F172A">' + v + '</td></tr>'); };
  add(en ? 'Driver' : 'Motorista', escapeHtml_(x.name) + ' <span style="color:#94A3B8">' + escapeHtml_(x.email) + '</span>');
  if (x.country) add(en ? 'Country' : 'País', escapeHtml_(x.country));
  add(en ? 'Reason' : 'Motivo', R.icon + ' ' + escapeHtml_(reasonTxt));
  if (x.note) add(en ? 'What happened' : 'O que aconteceu', escapeHtml_(x.note).replace(/\n/g, '<br>'));
  if (kind === 'pause') {
    add(en ? 'Paused at' : 'Pausou às', fmt(x.at));
  } else {
    add(en ? 'Paused at' : 'Pausou às', fmt(x.pausedAt));
    add(kind === 'resume' ? (en ? 'Resumed at' : 'Retomou às') : (en ? 'Checked out at' : 'Checkout às'), fmt(x.at));
    add(en ? 'Pause length' : 'Tempo de pausa', pauseDur_(x.minutes));
  }
  if (x.lat !== '' && x.lat != null && x.lng !== '' && x.lng != null) {
    add(en ? 'Location' : 'Localização', '<a href="https://www.google.com/maps/search/?api=1&query=' + x.lat + ',' + x.lng +
      '" style="color:#2C5282">' + (en ? 'Open in Google Maps' : 'Abrir no Google Maps') + '</a>');
  }

  const foot = en
    ? 'Pause time counts as paid working time — the shift still runs from check-in to check-out.'
    : 'O tempo de pausa conta como jornada remunerada — a jornada continua sendo do check-in ao checkout.';
  const html = '<div style="font-family:' + NA_FONT_ + ';max-width:560px;margin:0 auto;color:#0F172A">' +
    '<div style="border-left:4px solid ' + color + ';padding:4px 0 4px 14px;margin:8px 0 16px">' +
    '<div style="font-size:18px;font-weight:700;color:' + color + '">' + escapeHtml_(title) + '</div>' +
    '<div style="font-size:13px;color:#64748B;margin-top:2px">' + (en ? 'Street View driver app' : 'App dos motoristas Street View') + '</div></div>' +
    '<table style="border-collapse:collapse;font-size:14px;line-height:1.45">' + rows.join('') + '</table>' +
    '<p style="font-size:12px;color:#64748B;margin-top:18px">' + escapeHtml_(foot) + '</p></div>';

  const msg = { to: to, subject: subject, htmlBody: html, name: 'Street View · ' + (en ? 'Driver app' : 'App dos motoristas') };
  // v6.07: o próprio motorista vai em cópia (pausa, retomada e checkout em pausa). Se o MailApp
  // recusar o endereço dele, manda só pra equipe — o aviso pra equipe nunca pode se perder.
  const cc = pauseDriverCc_(x.email, to);
  if (cc) {
    try {
      MailApp.sendEmail(Object.assign({ cc: cc }, msg));
      return to + ' + cc ' + cc;
    } catch (err) {
      Logger.log('[Pause] cópia pro motorista recusada (' + err + ') — mandando só pra equipe');
    }
  }
  MailApp.sendEmail(msg);
  return to;
}

/**
 * v6.07: e-mail do motorista pra ir em cópia no aviso de pausa/retomada. Vazio se o endereço não
 * parece e-mail, se ele já está na lista da equipe ou se a Script Property PAUSE_CC_DRIVER = "no".
 */
function pauseDriverCc_(email, to) {
  let off = '';
  try { off = String(PropertiesService.getScriptProperties().getProperty('PAUSE_CC_DRIVER') || '').trim(); } catch (e) {}
  if (/^(no|não|nao|off|false|0)$/i.test(off)) return '';
  const em = String(email || '').trim();
  if (!/^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/.test(em)) return '';
  const team = String(to || '').toLowerCase().split(/[,;\s]+/);
  return team.indexOf(em.toLowerCase()) >= 0 ? '' : em;
}

// ---- Ops lead do dia (check-in) ----

function getOpsLeadsSheet_(ss, create) {
  let sh = ss.getSheetByName(CONFIG.opsLeadsSheet);
  if (!sh && create) {
    sh = ss.insertSheet(CONFIG.opsLeadsSheet);
    sh.getRange(1, 1, 1, 4).setValues([['Name', 'Country (vazio = todos)', 'Active (No = esconde)', 'Notes']])
      .setFontWeight('bold').setBackground('#E0E7FF');
    sh.setFrozenRows(1);
    sh.setColumnWidth(1, 240);
    sh.setColumnWidth(2, 200);
    sh.setColumnWidth(3, 160);
    Logger.log('[Ops Lead] aba "' + CONFIG.opsLeadsSheet + '" criada');
  }
  return sh;
}

/** GET getOpsLeads → { success, leads: [{ name, country }] }. Cache de 10 min. País vazio = vale pra todos. */
function getOpsLeads_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('ops_leads_v601');
  if (hit) return { success: true, leads: JSON.parse(hit), cached: true };
  const sh = getOpsLeadsSheet_(SpreadsheetApp.openById(CONFIG.spreadsheetId), true);
  const leads = [];
  const seen = {};
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(function(r) {
      const name = String(r[0] || '').trim();
      if (!name) return;
      const active = String(r[2] == null ? '' : r[2]).trim().toLowerCase();
      if (/^(no|não|nao|n|false|0|inativo|inactive)$/.test(active)) return;
      const country = String(r[1] || '').trim();
      const k = name.toLowerCase() + '|' + country.toLowerCase();
      if (seen[k]) return;
      seen[k] = 1;
      leads.push({ name: name.slice(0, 120), country: country.slice(0, 120) });
    });
  }
  try { cache.put('ops_leads_v601', JSON.stringify(leads), 600); } catch (e) {}
  return { success: true, leads: leads };
}

/** Coluna "Ops Lead" da aba de check-in (1-based), achada pelo nome; cria no fim se não existe. Cache 6h. */
function checkinOpsLeadCol_(sheet) {
  const cache = CacheService.getScriptCache();
  const hit = Number(cache.get('ckin_opslead_col_v601'));
  if (hit > 0) return hit;
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0]
    .map(function(h) { return String(h || '').trim().toLowerCase(); });
  let col = headers.indexOf('ops lead') + 1;
  if (!col) {
    col = Math.max(36, lastCol + 1);
    sheet.getRange(1, col).setValue('Ops Lead').setFontWeight('bold').setBackground('#E0E7FF');
    Logger.log('[Ops Lead] coluna criada na ' + col + ' da aba de check-in');
  }
  try { cache.put('ckin_opslead_col_v601', String(col), 21600); } catch (e) {}
  return col;
}

/**
 * Rodar UMA vez no editor (opcional — as abas também nascem sozinhas no 1º uso): cria "Ops Leads" e
 * "Driver Pauses" na Mastersheet. Depois é só preencher a lista de ops leads (Nome | País | Ativo).
 */
function setupPausesAndOpsLeads() {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  getOpsLeadsSheet_(ss, true);
  getPausesSheet_(ss, true);
  CacheService.getScriptCache().remove('ops_leads_v601');
  Logger.log('[v6.01] ok: abas "' + CONFIG.opsLeadsSheet + '" e "' + CONFIG.pausesSheet + '" prontas. ' +
    'Destinatários da pausa: LATAM → ' + pauseRecipients_('Brazil') + ' · NA → ' + pauseRecipients_('United States'));
}

// ================================================================
// v5.88: TROCA DE DISCO (botão "Troca de disco" no app dos motoristas)
// ================================================================
/**
 * Aba "Disk Swaps" (auto-criada), uma linha por troca:
 *   A Data/Hora | B E-mail | C Motorista | D País | E Cidade | F VID | G Disco cheio (saiu da câmera) |
 *   H Foto disco cheio | I Disco vazio (entrou na câmera) | J Foto disco vazio | K Observação |
 *   L Hora no celular | M Localização | N Aviso por e-mail | O ID do envio
 * Cada troca também grava 2 linhas na SSD Tracking (cheio / colocou na câmera), que é o que
 * alimenta a página de discos e a lista de discos do formulário semanal.
 * O e-mail vai pra EMAIL_CONFIG.diskSwapRecipients com as duas fotos no corpo.
 */
function getDiskSwapSheet_(ss, create) {
  let sh = ss.getSheetByName(CONFIG.diskSwapSheet);
  if (!sh && create) {
    sh = ss.insertSheet(CONFIG.diskSwapSheet);
    sh.appendRow(['Data/Hora', 'E-mail do motorista', 'Motorista', 'País', 'Cidade', 'VID',
                  'Disco cheio (saiu da câmera)', 'Foto disco cheio', 'Disco vazio (entrou na câmera)', 'Foto disco vazio',
                  'Observação', 'Hora no celular', 'Localização', 'Aviso por e-mail', 'ID do envio']);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, 15).setFontWeight('bold');
    Logger.log('[Disk Swap] aba criada');
  }
  return sh;
}

function getDiskSwapFolder_() {
  const parent = getAssetsPhotoFolder_();
  try {
    const it = parent.getFoldersByName('Trocas de disco');
    return it.hasNext() ? it.next() : parent.createFolder('Trocas de disco');
  } catch (err) {
    Logger.log('[Disk Swap] subpasta "Trocas de disco" falhou, usando a pasta das fotos: ' + err);
    return parent;
  }
}

function saveDiskSwap_(data) {
  const email = String(data.driverEmail || '').trim();
  const name = String(data.driverName || '').trim();
  if (!/@/.test(email)) return { success: false, error: 'driverEmail obrigatório' };
  const full = diskNorm_(data.fullCode);
  const empty = diskNorm_(data.emptyCode);
  if (!diskValid_(full) || !diskValid_(empty)) return { success: false, error: 'Código de disco inválido' };
  if (full === empty) return { success: false, error: 'Os dois discos têm o mesmo código' };
  if (!data.fullPhoto || !data.fullPhoto.base64 || !data.emptyPhoto || !data.emptyPhoto.base64) {
    return { success: false, error: 'Faltam as fotos dos discos' };
  }

  // Toque repetido / retry da rede: mesmo ID → devolve o resultado anterior, sem 2º e-mail.
  const cache = CacheService.getScriptCache();
  const sid = String(data.submissionId || '').slice(0, 80);
  if (sid) {
    const prev = cache.get('diskswap_' + sid);
    if (prev) { const p = JSON.parse(prev); p.duplicate = true; return p; }
  }

  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const tz = ss.getSpreadsheetTimeZone() || 'America/Sao_Paulo';
  const now = new Date();
  const vid = String(data.vid || '').trim();
  const country = String(data.country || '').trim();
  const city = String(data.city || '').trim();
  const notes = String(data.notes || '').trim().slice(0, 1000);
  const loc = (data.location && isFinite(data.location.lat) && isFinite(data.location.lng))
    ? Number(data.location.lat).toFixed(6) + ',' + Number(data.location.lng).toFixed(6) : '';

  const stamp = Utilities.formatDate(now, tz, 'yyyy-MM-dd_HH-mm');
  const safe = name.replace(/[^\w\s-]/g, '').replace(/\s+/g, '_').slice(0, 40) || 'motorista';
  const toBlob = function(p, label, code) {
    const mime = p.mimeType || 'image/jpeg';
    const ext = (mime.split('/')[1] || 'jpg').replace('jpeg', 'jpg');
    return Utilities.newBlob(Utilities.base64Decode(p.base64), mime, safe + '_' + stamp + '_' + label + '_' + code + '.' + ext);
  };
  const fullBlob = toBlob(data.fullPhoto, 'cheio', full);
  const emptyBlob = toBlob(data.emptyPhoto, 'vazio', empty);

  let fullUrl = '', emptyUrl = '';
  try {
    const folder = getDiskSwapFolder_();
    fullUrl = 'https://drive.google.com/open?id=' + folder.createFile(fullBlob.copyBlob()).getId();
    emptyUrl = 'https://drive.google.com/open?id=' + folder.createFile(emptyBlob.copyBlob()).getId();
  } catch (err) {
    Logger.log('[Disk Swap] upload das fotos falhou (seguem só no e-mail): ' + err);
  }

  const sh = getDiskSwapSheet_(ss, true);
  sh.appendRow([now, email, name, country, city, vid, full, fullUrl, empty, emptyUrl, notes,
                String(data.clientTime || '').slice(0, 60), loc, '', sid]);
  const rowNum = sh.getLastRow();

  // SSD Tracking: os dois discos continuam com o motorista — um cheio, o outro na câmera.
  try {
    const led = getDiskLedgerSheet_(ss, true);
    const ref = 'Troca de disco (Disk Swaps, linha ' + rowNum + ')';
    const base = [email, name, country, vid];
    led.appendRow([now].concat(base, [full, DISK_STATUS_LABELS_.swap_out, '', '', ref]));
    led.appendRow([now].concat(base, [empty, DISK_STATUS_LABELS_.swap_in, '', '', ref]));
  } catch (err) {
    Logger.log('[Disk Swap] falha ao gravar na SSD Tracking: ' + err);
  }
  // Dropdown de discos do check-in (cache de 30 min por motorista).
  try { cache.removeAll(['checkin_ssds_' + email, 'checkin_ssds_' + email.toLowerCase()]); } catch (e) {}

  let mailStatus = '';
  try {
    sendDiskSwapEmail_({
      when: Utilities.formatDate(now, tz, 'dd/MM/yyyy HH:mm'), tz: tz, clientTime: String(data.clientTime || ''),
      email: email, name: name, country: country, city: city, vid: vid, full: full, empty: empty, notes: notes,
      fullUrl: fullUrl, emptyUrl: emptyUrl, loc: loc,
    }, fullBlob, emptyBlob);
    mailStatus = 'Enviado ' + Utilities.formatDate(new Date(), tz, 'dd/MM HH:mm') + ' → ' + EMAIL_CONFIG.diskSwapRecipients;
  } catch (err) {
    mailStatus = 'FALHOU: ' + err;
    Logger.log('[Disk Swap] e-mail falhou: ' + err);
  }
  try { sh.getRange(rowNum, 14).setValue(mailStatus); } catch (e) {}
  Logger.log('[Disk Swap] ' + email + ': ' + full + ' (cheio) → ' + empty + ' (câmera) · VID ' + vid + ' · ' + mailStatus);

  const result = { success: true, message: 'Troca registrada', row: rowNum,
                   photoUrls: { full: fullUrl, empty: emptyUrl }, emailed: mailStatus.indexOf('FALHOU') !== 0 };
  if (sid) { try { cache.put('diskswap_' + sid, JSON.stringify(result), 600); } catch (e) {} }
  return result;
}

function sendDiskSwapEmail_(x, fullBlob, emptyBlob) {
  const PT = { Brazil: 'Brasil', Argentina: 'Argentina', Chile: 'Chile', Colombia: 'Colômbia', Mexico: 'México', Peru: 'Peru' };
  const countryPt = PT[x.country] || x.country;
  const where = [countryPt, x.city].filter(Boolean).join(' · ') || '—';
  const e = escapeHtml_;
  const tzLabel = x.tz === 'America/Sao_Paulo' ? 'horário de Brasília' : x.tz;
  const label = 'color:#64748B;padding:7px 14px 7px 0;vertical-align:top;white-space:nowrap';
  const val = 'padding:7px 0;vertical-align:top';
  const mono = 'font-family:Consolas,Menlo,monospace;font-size:15px;font-weight:bold;letter-spacing:.02em';
  const photo = function(cid, title, code, url) {
    return '<td style="padding:0 12px 0 0;vertical-align:top;width:50%">' +
      '<div style="font-size:13px;color:#64748B;margin-bottom:6px">' + title + '</div>' +
      '<img src="cid:' + cid + '" alt="' + e(code) + '" style="width:100%;max-width:290px;border-radius:10px;border:1px solid #E2E8F0;display:block">' +
      '<div style="' + mono + ';margin-top:6px">' + e(code) + '</div>' +
      (url ? '<a href="' + e(url) + '" style="font-size:12px;color:#2C5282">abrir no Drive</a>' : '') + '</td>';
  };
  const html =
    '<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;color:#1A202C;max-width:640px;line-height:1.45">' +
    '<div style="background:#1A365D;color:#fff;border-radius:12px 12px 0 0;padding:16px 20px">' +
      '<div style="font-size:12px;letter-spacing:.06em;opacity:.8">STREET VIEW LATAM · DISCOS</div>' +
      '<div style="font-size:20px;font-weight:bold;margin-top:2px">Troca de disco — ' + e(x.name) + '</div></div>' +
    '<div style="border:1px solid #E2E8F0;border-top:0;border-radius:0 0 12px 12px;padding:16px 20px">' +
    '<table style="border-collapse:collapse;font-size:14px;margin-bottom:16px">' +
      '<tr><td style="' + label + '">Quem trocou</td><td style="' + val + '"><b>' + e(x.name) + '</b><br><span style="color:#64748B">' + e(x.email) + '</span></td></tr>' +
      '<tr><td style="' + label + '">De onde</td><td style="' + val + '">' + e(where) + '</td></tr>' +
      '<tr><td style="' + label + '">VID</td><td style="' + val + '">' + e(x.vid || '—') + '</td></tr>' +
      '<tr><td style="' + label + '">Quando</td><td style="' + val + '">' + e(x.when) + ' (' + e(tzLabel) + ')' +
        (x.clientTime ? '<br><span style="color:#64748B">no celular do motorista: ' + e(x.clientTime) + '</span>' : '') + '</td></tr>' +
      '<tr><td style="' + label + '">Disco cheio<br>(saiu da câmera)</td><td style="' + val + ';' + mono + '">' + e(x.full) + '</td></tr>' +
      '<tr><td style="' + label + '">Disco vazio<br>(entrou na câmera)</td><td style="' + val + ';' + mono + '">' + e(x.empty) + '</td></tr>' +
      (x.loc ? '<tr><td style="' + label + '">Onde trocou</td><td style="' + val + '"><a href="https://www.google.com/maps/search/?api=1&query=' + e(x.loc) + '" style="color:#2C5282">ver no mapa</a></td></tr>' : '') +
      (x.notes ? '<tr><td style="' + label + '">Observação</td><td style="' + val + '">' + e(x.notes).replace(/\n/g, '<br>') + '</td></tr>' : '') +
    '</table>' +
    '<table style="border-collapse:collapse;width:100%"><tr>' +
      photo('full', 'Disco cheio (saiu da câmera)', x.full, x.fullUrl) +
      photo('empty', 'Disco vazio (entrou na câmera)', x.empty, x.emptyUrl) +
    '</tr></table>' +
    '<p style="margin:18px 0 0"><a href="https://latamace.com/disks.html" style="background:#2C5282;color:#fff;text-decoration:none;padding:9px 16px;border-radius:8px;display:inline-block;font-weight:bold">Ver todos os discos</a></p>' +
    '<p style="font-size:12px;color:#94A3B8;margin:14px 0 0">Enviado automaticamente pelo app dos motoristas (botão "Troca de disco"). Registro na aba "' + e(CONFIG.diskSwapSheet) + '" da Mastersheet.</p>' +
    '</div></div>';
  const text = 'Troca de disco — ' + x.name + ' (' + x.email + ')\n' +
    'De onde: ' + where + '\nVID: ' + (x.vid || '—') + '\nQuando: ' + x.when + ' (' + tzLabel + ')\n' +
    'Disco cheio (saiu da câmera): ' + x.full + (x.fullUrl ? ' — ' + x.fullUrl : '') + '\n' +
    'Disco vazio (entrou na câmera): ' + x.empty + (x.emptyUrl ? ' — ' + x.emptyUrl : '') + '\n' +
    (x.loc ? 'Onde trocou: https://www.google.com/maps/search/?api=1&query=' + x.loc + '\n' : '') +
    (x.notes ? 'Observação: ' + x.notes + '\n' : '') + '\nhttps://latamace.com/disks.html';
  MailApp.sendEmail({
    to: EMAIL_CONFIG.diskSwapRecipients,
    subject: 'Troca de disco · ' + x.name + (countryPt ? ' (' + countryPt + ')' : '') + (x.vid ? ' · VID ' + x.vid : ''),
    body: text,
    htmlBody: html,
    inlineImages: { full: fullBlob, empty: emptyBlob },
    name: 'SV LATAM · Discos',
  });
}

/** Trocas pra página de discos, mais nova primeiro. */
function readDiskSwaps_(ss, drv) {
  const sh = getDiskSwapSheet_(ss, false);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 15).getValues()
    .filter(function(r) { return r[0] instanceof Date; })
    .map(function(r) {
      const em = String(r[1] || '').trim().toLowerCase();
      const d = drv && drv[em];
      return {
        at: r[0].toISOString(), email: em, name: (d && d.name) || String(r[2] || ''), country: (d && d.country) || String(r[3] || ''),
        city: String(r[4] || ''), vid: String(r[5] || ''), fullCode: diskNorm_(r[6]), fullPhoto: String(r[7] || ''),
        emptyCode: diskNorm_(r[8]), emptyPhoto: String(r[9] || ''), notes: String(r[10] || ''), loc: String(r[12] || ''),
        mail: String(r[13] || ''),
      };
    })
    .sort(function(a, b) { return a.at < b.at ? 1 : a.at > b.at ? -1 : 0; });
}

/** Última troca do motorista: { at (ms), full, empty } ou null. Aba pequena — lida inteira. */
function lastDiskSwapFor_(email) {
  const target = String(email || '').trim().toLowerCase();
  if (!target) return null;
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sh = getDiskSwapSheet_(ss, false);
  if (!sh || sh.getLastRow() < 2) return null;
  let best = null;
  sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues().forEach(function(r) {
    if (!(r[0] instanceof Date) || String(r[1] || '').trim().toLowerCase() !== target) return;
    if (!best || r[0].getTime() >= best.at) best = { at: r[0].getTime(), full: diskNorm_(r[6]), empty: diskNorm_(r[8]) };
  });
  return best;
}

// ================================================================
// v6.02: ABA "TROCAS" DO APP — troca de disco ENTRE motoristas + VID swap
// ================================================================
// As duas páginas (disk-swap.html e vid-swap.html) são preenchidas por QUALQUER um dos
// dois motoristas: quem está logado escolhe se entregou ou recebeu, e de/para quem.
// "Outra pessoa" (fora da lista: escritório, oficina…) vai só com o nome.

/** Texto da pessoa do outro lado: { email, name } a partir do payload. */
function swapOther_(data) {
  let email = String(data.otherEmail || '').trim().toLowerCase();
  if (email && !/^[^@\s]+@[^@\s]+$/.test(email)) email = '';
  return { email: email, name: String(data.otherName || '').trim().slice(0, 120) };
}

/** "2026-12-02T14:30" (hora do celular) + fuso → "2026-12-02 14:30 (America/New_York)". */
function swapWhenText_(data) {
  const w = String(data.when || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}/.test(w)) return '';
  const tz = String(data.tz || '').trim().slice(0, 60);
  return w.slice(0, 16).replace('T', ' ') + (tz ? ' (' + tz + ')' : '');
}

function swapLoc_(data) {
  return (data.location && isFinite(data.location.lat) && isFinite(data.location.lng))
    ? Number(data.location.lat).toFixed(6) + ',' + Number(data.location.lng).toFixed(6) : '';
}

/** Lista de e-mails sem repetir: junta base + Script Property extra (vírgula/;/espaço). */
function swapRecipients_(base, propKey) {
  let extra = '';
  try { extra = String(PropertiesService.getScriptProperties().getProperty(propKey) || '').trim(); } catch (e) {}
  const seen = {};
  return (String(base || '') + ',' + extra).split(/[,;\s]+/).map(function(s) { return s.trim(); })
    .filter(function(s) { const k = s.toLowerCase(); if (!s || s.indexOf('@') < 0 || seen[k]) return false; seen[k] = 1; return true; })
    .join(', ');
}

function getSwapSubfolder_(name) {
  const parent = getAssetsPhotoFolder_();
  try {
    const it = parent.getFoldersByName(name);
    return it.hasNext() ? it.next() : parent.createFolder(name);
  } catch (err) {
    Logger.log('[Swaps] subpasta "' + name + '" falhou, usando a pasta das fotos: ' + err);
    return parent;
  }
}

// ---------------------------------------------------------------
// TROCA DE DISCO entre motoristas (disk-swap.html)
// ---------------------------------------------------------------
/**
 * Substitui a troca NA CÂMERA da v5.88 (cheio ↔ vazio): agora "troca de disco" = um
 * motorista ENTREGA um ou mais SSDs pra outro.
 * Aba "Disk Handovers" (auto-criada), uma linha por registro:
 *   A Registrado em | B Quando foi | C Quem entregou | D E-mail (entregou) | E Quem recebeu |
 *   F E-mail (recebeu) | G País | H Discos | I Qtde | J Registrado por | K Observação |
 *   L Hora no celular | M Localização | N Aviso por e-mail | O ID do envio
 * SSD Tracking: por disco, "Passou pra outro motorista" (quem entregou) + "Pegou de outro
 * motorista" (quem recebeu). O disco vai direto pra quem recebeu; não conta como confirmação
 * do relatório semanal (ver readDiskLedger_).
 */
const DISK_HANDOVER_HEADERS_ = ['Registrado em', 'Quando foi', 'Quem entregou', 'E-mail (entregou)', 'Quem recebeu',
  'E-mail (recebeu)', 'País', 'Discos', 'Qtde', 'Registrado por', 'Observação', 'Hora no celular', 'Localização',
  'Aviso por e-mail', 'ID do envio'];

function getDiskHandoverSheet_(ss, create) {
  let sh = ss.getSheetByName(CONFIG.diskHandoverSheet);
  if (!sh && create) {
    sh = ss.insertSheet(CONFIG.diskHandoverSheet);
    sh.getRange(1, 1, 1, DISK_HANDOVER_HEADERS_.length).setValues([DISK_HANDOVER_HEADERS_]).setFontWeight('bold');
    sh.setFrozenRows(1);
    Logger.log('[Disk Handover] aba "' + CONFIG.diskHandoverSheet + '" criada');
  }
  return sh;
}

/** E-mail da troca de disco: quem já recebia a troca na câmera (+ turma NA pros EUA/Canadá) + DISK_SWAP_NOTIFY. */
function diskHandoverRecipients_(country) {
  const base = EMAIL_CONFIG.diskSwapRecipients + (isNaCountry_(country) ? ',' + naReportRecipients_() : '');
  return swapRecipients_(base, 'DISK_SWAP_NOTIFY');
}

function saveDiskHandover_(data) {
  const by = String(data.driverEmail || '').trim().toLowerCase();
  if (!/@/.test(by)) return { success: false, error: 'driverEmail obrigatório' };
  const dir = data.direction === 'in' ? 'in' : data.direction === 'out' ? 'out' : '';
  if (!dir) return { success: false, error: 'direction obrigatório (out = entreguei, in = recebi)' };
  const me = { email: by, name: String(data.driverName || '').trim().slice(0, 120) };
  const other = swapOther_(data);
  if (!other.email && !other.name) return { success: false, error: 'Falta quem entregou/recebeu' };
  if (other.email && other.email === me.email) return { success: false, error: 'Quem entregou e quem recebeu são a mesma pessoa' };
  const codes = [];
  (Array.isArray(data.codes) ? data.codes : []).forEach(function(c) {
    const k = diskNorm_(c);
    if (diskValid_(k) && codes.indexOf(k) < 0) codes.push(k);
  });
  if (!codes.length) return { success: false, error: 'Nenhum código de disco válido' };
  if (codes.length > 40) return { success: false, error: 'Disco demais num registro só (máx. 40)' };

  // Toque repetido / retry da rede: mesmo ID → devolve o resultado anterior, sem linha nem e-mail novo.
  const cache = CacheService.getScriptCache();
  const sid = String(data.submissionId || '').slice(0, 80);
  if (sid) {
    const prev = cache.get('diskho_' + sid);
    if (prev) { const p = JSON.parse(prev); p.duplicate = true; return p; }
  }

  const giver = dir === 'out' ? me : other;
  const taker = dir === 'out' ? other : me;
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const tz = ss.getSpreadsheetTimeZone() || 'America/Sao_Paulo';
  const now = new Date();
  const country = String(data.country || '').trim();
  const notes = String(data.notes || '').trim().slice(0, 1000);
  const whenText = swapWhenText_(data);
  const loc = swapLoc_(data);
  const cell = accessReqCell_;   // texto digitado → sempre texto (sem fórmula)
  // v6.08: nome digitado ("Outra pessoa", fora da lista) vira pendente pra revisão. Payload antigo (sem isOther) = igual a antes.
  const isOther = swapIsOther_(data, other, 'person', country);

  const sh = getDiskHandoverSheet_(ss, true);
  sh.appendRow([now, cell(whenText), cell(giver.name), cell(giver.email), cell(taker.name), cell(taker.email), cell(country),
                cell(codes.join(' ')), codes.length, cell(by), cell(notes), cell(String(data.clientTime || '').slice(0, 60)),
                cell(loc), '', cell(sid)]);
  const rowNum = sh.getLastRow();
  if (isOther) {
    // colunas novas SÓ no fim (achadas pelo cabeçalho) — as 15 de sempre não mudam de lugar
    try { swapWriteExtraCols_(sh, rowNum, 1, DISK_HANDOVER_HEADERS_, DISK_HANDOVER_EXTRA_HEADERS_, { 'Fora da lista': 'Sim' }); }
    catch (err) { Logger.log('[Disk Handover] colunas novas falharam: ' + err); }
  }

  // SSD Tracking: o disco passa pra quem recebeu.
  try {
    const led = getDiskLedgerSheet_(ss, true);
    const ref = 'Troca entre motoristas (' + CONFIG.diskHandoverSheet + ', linha ' + rowNum + ')';
    const rows = [];
    codes.forEach(function(code) {
      if (giver.email) rows.push([now, giver.email, giver.name, country, '', code, DISK_STATUS_LABELS_.give, taker.email, taker.name, ref]);
      if (taker.email) rows.push([now, taker.email, taker.name, country, '', code, DISK_STATUS_LABELS_.take, giver.email, giver.name, ref]);
    });
    if (rows.length) led.getRange(led.getLastRow() + 1, 1, rows.length, 10).setValues(rows.map(function(r) {
      return r.map(function(v, i) { return i === 0 ? v : cell(v); });
    }));
  } catch (err) {
    Logger.log('[Disk Handover] falha ao gravar na SSD Tracking: ' + err);
  }
  // Dropdown de discos do check-in (cache de 30 min por motorista) dos DOIS lados.
  try { cache.removeAll([giver.email, taker.email].filter(Boolean).map(function(e) { return 'checkin_ssds_' + e; })); } catch (e) {}

  const recipients = diskHandoverRecipients_(country);
  let mailStatus = '';
  try {
    sendDiskHandoverEmail_({
      to: recipients, en: isNaCountry_(country), when: Utilities.formatDate(now, tz, 'dd/MM/yyyy HH:mm'), tz: tz,
      whenText: whenText, by: me, giver: giver, taker: taker, country: country, codes: codes, notes: notes, loc: loc,
    });
    mailStatus = 'Enviado ' + Utilities.formatDate(new Date(), tz, 'dd/MM HH:mm') + ' → ' + recipients;
  } catch (err) {
    mailStatus = 'FALHOU: ' + err;
    Logger.log('[Disk Handover] e-mail falhou: ' + err);
  }
  try { sh.getRange(rowNum, 14).setValue(cell(mailStatus)); } catch (e) {}
  Logger.log('[Disk Handover] ' + (giver.email || giver.name) + ' → ' + (taker.email || taker.name) + ': ' + codes.join(' ') + ' · ' + mailStatus);

  const result = { success: true, message: 'Troca de disco registrada', row: rowNum, codes: codes,
                   giver: giver, taker: taker, emailed: mailStatus.indexOf('FALHOU') !== 0 };
  // v6.08: nome fora da lista → pendente na "Swap Others" + e-mail pro admin. NUNCA derruba a troca (já gravada).
  if (isOther) {
    result.other = swapOtherAfterSave_(ss, {
      kind: 'person', typed: other.name, country: country, source: 'diskHandover', mode: dir,
      summary: codes.length + ' disco(s): ' + codes.join(', '), whenText: whenText, by: me, sid: sid, row: rowNum, at: now,
    }, sh, rowNum, 1, DISK_HANDOVER_HEADERS_, DISK_HANDOVER_EXTRA_HEADERS_);
  }
  if (sid) { try { cache.put('diskho_' + sid, JSON.stringify(result), 600); } catch (e) {} }
  return result;
}

function sendDiskHandoverEmail_(x) {
  const e = escapeHtml_;
  const L = x.en
    ? { kicker: 'STREET VIEW · DISKS', title: 'Disk swap', from: 'Handed over by', to: 'Received by', disks: 'Disk(s)',
        when: 'When', logged: 'Logged', by: 'Logged by', notes: 'Notes', map: 'see on map', where: 'Where',
        btn: 'See all disks', foot: 'Sent automatically by the drivers app ("Disk swap"). Logged in the "' + CONFIG.diskHandoverSheet + '" tab of the Mastersheet.' }
    : { kicker: 'STREET VIEW LATAM · DISCOS', title: 'Troca de disco', from: 'Quem entregou', to: 'Quem recebeu', disks: 'Disco(s)',
        when: 'Quando foi', logged: 'Registrado', by: 'Registrado por', notes: 'Observação', map: 'ver no mapa', where: 'Onde',
        btn: 'Ver todos os discos', foot: 'Enviado automaticamente pelo app dos motoristas ("Troca de disco"). Registro na aba "' + CONFIG.diskHandoverSheet + '" da Mastersheet.' };
  const person = function(p) {
    return '<b>' + e(p.name || p.email || '—') + '</b>' + (p.email && p.name ? '<br><span style="color:#64748B">' + e(p.email) + '</span>' : '');
  };
  const label = 'color:#64748B;padding:7px 14px 7px 0;vertical-align:top;white-space:nowrap';
  const val = 'padding:7px 0;vertical-align:top';
  const mono = 'font-family:Consolas,Menlo,monospace;font-size:15px;font-weight:bold;letter-spacing:.02em';
  const html =
    '<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;color:#1A202C;max-width:640px;line-height:1.45">' +
    '<div style="background:#1A365D;color:#fff;border-radius:12px 12px 0 0;padding:16px 20px">' +
      '<div style="font-size:12px;letter-spacing:.06em;opacity:.8">' + L.kicker + '</div>' +
      '<div style="font-size:20px;font-weight:bold;margin-top:2px">' + L.title + ' — ' + e(x.giver.name || x.giver.email) + ' → ' + e(x.taker.name || x.taker.email) + '</div></div>' +
    '<div style="border:1px solid #E2E8F0;border-top:0;border-radius:0 0 12px 12px;padding:16px 20px">' +
    '<table style="border-collapse:collapse;font-size:14px">' +
      '<tr><td style="' + label + '">' + L.from + '</td><td style="' + val + '">' + person(x.giver) + '</td></tr>' +
      '<tr><td style="' + label + '">' + L.to + '</td><td style="' + val + '">' + person(x.taker) + '</td></tr>' +
      '<tr><td style="' + label + '">' + L.disks + ' (' + x.codes.length + ')</td><td style="' + val + ';' + mono + '">' + x.codes.map(e).join('<br>') + '</td></tr>' +
      '<tr><td style="' + label + '">' + L.when + '</td><td style="' + val + '">' + e(x.whenText || x.when) + '</td></tr>' +
      '<tr><td style="' + label + '">' + L.logged + '</td><td style="' + val + '">' + e(x.when) + ' (' + e(x.tz) + ')</td></tr>' +
      '<tr><td style="' + label + '">' + L.by + '</td><td style="' + val + '">' + e(x.by.name || x.by.email) + '</td></tr>' +
      (x.loc ? '<tr><td style="' + label + '">' + L.where + '</td><td style="' + val + '"><a href="https://www.google.com/maps/search/?api=1&query=' + e(x.loc) + '" style="color:#2C5282">' + L.map + '</a></td></tr>' : '') +
      (x.notes ? '<tr><td style="' + label + '">' + L.notes + '</td><td style="' + val + '">' + e(x.notes).replace(/\n/g, '<br>') + '</td></tr>' : '') +
    '</table>' +
    '<p style="margin:18px 0 0"><a href="https://latamace.com/disks.html" style="background:#2C5282;color:#fff;text-decoration:none;padding:9px 16px;border-radius:8px;display:inline-block;font-weight:bold">' + L.btn + '</a></p>' +
    '<p style="font-size:12px;color:#94A3B8;margin:14px 0 0">' + e(L.foot) + '</p>' +
    '</div></div>';
  const text = L.title + ': ' + (x.giver.name || x.giver.email) + ' → ' + (x.taker.name || x.taker.email) + '\n' +
    L.disks + ': ' + x.codes.join(', ') + '\n' + L.when + ': ' + (x.whenText || x.when) + '\n' +
    L.by + ': ' + (x.by.name || x.by.email) + '\n' + (x.notes ? L.notes + ': ' + x.notes + '\n' : '') + '\nhttps://latamace.com/disks.html';
  MailApp.sendEmail({
    to: x.to,
    subject: L.title + ' · ' + (x.giver.name || x.giver.email) + ' → ' + (x.taker.name || x.taker.email) + ' · ' + x.codes.length + (x.en ? ' disk(s)' : ' disco(s)'),
    body: text,
    htmlBody: html,
    name: x.en ? 'SV · Disks' : 'SV LATAM · Discos',
  });
}

// ---------------------------------------------------------------
// VID SWAP (vid-swap.html) — carro muda de mão
// ---------------------------------------------------------------
/**
 * Um motorista entrega o carro (VID) pra outro, recebe um carro, ou os dois trocam de carro.
 * Aba "VID Swaps" (auto-criada), UMA LINHA POR CARRO que mudou de mão (troca = 2 linhas, mesmo ID):
 *   A Registrado em | B Quando foi | C Tipo | D VID | E Placa | F Odômetro | G Unidade | H Combustível |
 *   I Avarias | J Descrição das avarias | K Foi junto com o carro | L Quem entregou | M E-mail (entregou) |
 *   N Quem recebeu | O E-mail (recebeu) | P País | Q Foto frente | R Foto lateral direita |
 *   S Foto lateral esquerda | T Foto traseira | U Observação | V Registrado por | W Hora no celular |
 *   X Localização | Y Aviso por e-mail | Z ID do envio
 * Placa: EUA/Canadá não informam (fica vazio). Odômetro: milhas nos EUA, km no resto.
 */
const VID_SWAP_HEADERS_ = ['Registrado em', 'Quando foi', 'Tipo', 'VID', 'Placa', 'Odômetro', 'Unidade', 'Combustível',
  'Avarias', 'Descrição das avarias', 'Foi junto com o carro', 'Quem entregou', 'E-mail (entregou)', 'Quem recebeu',
  'E-mail (recebeu)', 'País', 'Foto frente', 'Foto lateral direita', 'Foto lateral esquerda', 'Foto traseira',
  'Observação', 'Registrado por', 'Hora no celular', 'Localização', 'Aviso por e-mail', 'ID do envio'];
const VID_SWAP_SIDES_ = ['front', 'right', 'left', 'back'];
const VID_SWAP_FUEL_ = { empty: 'Reserva', q1: '1/4', half: '1/2', q3: '3/4', full: 'Cheio' };
const VID_SWAP_ITEMS_ = { keys: 'Chave(s)', docs: 'Documentos do carro', camera: 'Câmera / equipamento', phone: 'Celular do projeto', breath: 'Bafômetro' };

function getVidSwapSheet_(ss, create) {
  let sh = ss.getSheetByName(CONFIG.vidSwapSheet);
  if (!sh && create) {
    sh = ss.insertSheet(CONFIG.vidSwapSheet);
    sh.getRange(1, 1, 1, VID_SWAP_HEADERS_.length).setValues([VID_SWAP_HEADERS_]).setFontWeight('bold');
    sh.setFrozenRows(1);
    Logger.log('[VID Swap] aba "' + CONFIG.vidSwapSheet + '" criada');
  }
  return sh;
}

/** E-mail do VID swap: mesma turma da pausa (EUA/Canadá → NA; resto → recipients) + VID_SWAP_NOTIFY. */
function vidSwapRecipients_(country) {
  return swapRecipients_(isNaCountry_(country) ? naReportRecipients_() : EMAIL_CONFIG.recipients, 'VID_SWAP_NOTIFY');
}

function saveVidSwap_(data) {
  const by = String(data.driverEmail || '').trim().toLowerCase();
  if (!/@/.test(by)) return { success: false, error: 'driverEmail obrigatório' };
  const mode = ({ give: 1, take: 1, swap: 1 })[data.mode] ? data.mode : '';
  if (!mode) return { success: false, error: 'mode obrigatório (give | take | swap)' };
  const me = { email: by, name: String(data.driverName || '').trim().slice(0, 120) };
  const other = swapOther_(data);
  if (!other.email && !other.name) return { success: false, error: 'Falta com quem foi a troca' };
  if (other.email && other.email === me.email) return { success: false, error: 'Quem entregou e quem recebeu são a mesma pessoa' };
  const country = String(data.country || '').trim();
  const na = isNaCountry_(country);

  const want = mode === 'swap' ? ['out', 'in'] : [mode === 'give' ? 'out' : 'in'];
  const cars = [];
  for (let i = 0; i < want.length; i++) {
    const c = (Array.isArray(data.cars) ? data.cars : []).filter(function(x) { return x && x.role === want[i]; })[0];
    if (!c) return { success: false, error: 'Faltam os dados do carro (' + want[i] + ')' };
    const vid = String(c.vid || '').replace(/\D/g, '');
    if (!/^\d{4,6}$/.test(vid)) return { success: false, error: 'VID inválido: ' + c.vid };
    const odo = swapOdometer_(c.odometer);
    if (odo == null) return { success: false, error: 'Falta o odômetro do VID ' + vid };
    const photos = c.photos || {};
    const missing = VID_SWAP_SIDES_.filter(function(s) { return !(photos[s] && photos[s].base64); });
    if (missing.length) return { success: false, error: 'Faltam fotos do VID ' + vid + ': ' + missing.join(', ') };
    cars.push({
      role: want[i], vid: vid, odometer: odo, photos: photos,
      plate: na ? '' : String(c.plate || '').toUpperCase().replace(/\s+/g, ' ').trim().slice(0, 20),
      fuel: VID_SWAP_FUEL_[c.fuel] || '',
      damage: c.damage === 'yes' ? 'yes' : c.damage === 'no' ? 'no' : '',
      damageNotes: String(c.damageNotes || '').trim().slice(0, 1000),
      items: (Array.isArray(c.items) ? c.items : []).filter(function(k) { return VID_SWAP_ITEMS_[k]; }),
    });
  }
  if (cars.length === 2 && cars[0].vid === cars[1].vid) return { success: false, error: 'Os dois carros têm o mesmo VID' };

  const cache = CacheService.getScriptCache();
  const sid = String(data.submissionId || '').slice(0, 80);
  if (sid) {
    const prev = cache.get('vidswap_' + sid);
    if (prev) { const p = JSON.parse(prev); p.duplicate = true; return p; }
  }

  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const tz = ss.getSpreadsheetTimeZone() || 'America/Sao_Paulo';
  const now = new Date();
  const whenText = swapWhenText_(data);
  const loc = swapLoc_(data);
  const notes = String(data.notes || '').trim().slice(0, 1000);
  const unit = countryKeyIsUs_(country) ? 'mi' : 'km';
  const cell = accessReqCell_;
  const typeLabel = { give: 'Entrega', take: 'Entrega', swap: 'Troca (os dois trocaram de carro)' }[mode];
  // v6.08: com quem foi (motorista | warehouse) + nome digitado fora da lista. Payload antigo (sem esses
  // campos) não escreve nada a mais — a linha fica exatamente igual a antes.
  const ctype = data.counterpartType === 'warehouse' ? 'warehouse' : data.counterpartType === 'driver' ? 'driver' : '';
  const whId = ctype === 'warehouse' ? accessReqLine_(data.warehouseId).slice(0, 60) : '';
  const isOther = swapIsOther_(data, other, ctype === 'warehouse' ? 'warehouse' : 'person', country);

  // Fotos → Drive (falhou? seguem só no e-mail, o registro não pode se perder).
  const stamp = Utilities.formatDate(now, tz, 'yyyy-MM-dd_HH-mm');
  const safe = (me.name || me.email).replace(/[^\w\s-]/g, '').replace(/\s+/g, '_').slice(0, 40) || 'motorista';
  let folder = null;
  try { folder = getSwapSubfolder_('Trocas de VID'); } catch (err) { Logger.log('[VID Swap] pasta falhou: ' + err); }
  const blobs = {};
  cars.forEach(function(c, ci) {
    c.urls = {};
    VID_SWAP_SIDES_.forEach(function(side) {
      const p = c.photos[side];
      const mime = p.mimeType || 'image/jpeg';
      const ext = (mime.split('/')[1] || 'jpg').replace('jpeg', 'jpg');
      const blob = Utilities.newBlob(Utilities.base64Decode(String(p.base64).replace(/^data:[^;]+;base64,/, '')), mime,
        safe + '_' + stamp + '_VID' + c.vid + '_' + side + '.' + ext);
      blobs['c' + ci + side] = blob;
      if (!folder) return;
      try { c.urls[side] = 'https://drive.google.com/open?id=' + folder.createFile(blob.copyBlob()).getId(); }
      catch (err) { Logger.log('[VID Swap] upload ' + side + ' falhou: ' + err); }
    });
  });

  const sh = getVidSwapSheet_(ss, true);
  const firstRow = sh.getLastRow() + 1;
  const rows = cars.map(function(c) {
    const giver = c.role === 'out' ? me : other;
    const taker = c.role === 'out' ? other : me;
    c.giver = giver; c.taker = taker;
    return [now, cell(whenText), cell(typeLabel), cell(c.vid), cell(c.plate), c.odometer, unit, cell(c.fuel),
      c.damage === 'yes' ? 'Sim' : c.damage === 'no' ? 'Não' : '', cell(c.damageNotes),
      cell(c.items.map(function(k) { return VID_SWAP_ITEMS_[k]; }).join(', ')),
      cell(giver.name), cell(giver.email), cell(taker.name), cell(taker.email), cell(country),
      c.urls.front || '', c.urls.right || '', c.urls.left || '', c.urls.back || '',
      cell(notes), cell(by), cell(String(data.clientTime || '').slice(0, 60)), cell(loc), '', cell(sid)];
  });
  sh.getRange(firstRow, 1, rows.length, VID_SWAP_HEADERS_.length).setValues(rows);
  if (ctype || whId || isOther) {
    // colunas novas SÓ no fim (achadas pelo cabeçalho) — as 26 de sempre não mudam de lugar
    try {
      swapWriteExtraCols_(sh, firstRow, rows.length, VID_SWAP_HEADERS_, VID_SWAP_EXTRA_HEADERS_, {
        'Com quem (tipo)': ctype === 'warehouse' ? 'Warehouse'
          : ctype === 'driver' ? (!isOther && !String(other.email || '').trim() ? 'Pessoa (lista do time)' : 'Motorista') : '',
        'ID da warehouse': cell(whId), 'Fora da lista': isOther ? 'Sim' : '',
      });
    } catch (err) { Logger.log('[VID Swap] colunas novas falharam: ' + err); }
  }

  const recipients = vidSwapRecipients_(country);
  let mailStatus = '';
  try {
    sendVidSwapEmail_({ to: recipients, en: na, mode: mode, when: Utilities.formatDate(now, tz, 'dd/MM/yyyy HH:mm'), tz: tz,
      whenText: whenText, by: me, cars: cars, unit: unit, country: country, notes: notes, loc: loc }, blobs);
    mailStatus = 'Enviado ' + Utilities.formatDate(new Date(), tz, 'dd/MM HH:mm') + ' → ' + recipients;
  } catch (err) {
    mailStatus = 'FALHOU: ' + err;
    Logger.log('[VID Swap] e-mail falhou: ' + err);
  }
  try { sh.getRange(firstRow, 25, rows.length, 1).setValues(rows.map(function() { return [cell(mailStatus)]; })); } catch (e) {}
  Logger.log('[VID Swap] ' + mode + ' · ' + cars.map(function(c) { return 'VID ' + c.vid + ': ' + (c.giver.email || c.giver.name) + ' → ' + (c.taker.email || c.taker.name); }).join(' | ') + ' · ' + mailStatus);

  const result = { success: true, message: 'VID swap registrado', rows: rows.length, firstRow: firstRow,
    cars: cars.map(function(c) { return { role: c.role, vid: c.vid, giver: c.giver, taker: c.taker, photoUrls: c.urls }; }),
    emailed: mailStatus.indexOf('FALHOU') !== 0 };
  // v6.08: nome fora da lista → pendente na "Swap Others" + e-mail pro admin. NUNCA derruba a troca (já gravada).
  if (isOther) {
    result.other = swapOtherAfterSave_(ss, {
      kind: ctype === 'warehouse' ? 'warehouse' : 'person', typed: other.name, country: country, source: 'vidSwap', mode: mode,
      summary: cars.map(function(c) { return 'VID ' + c.vid + (c.role === 'out' ? ' (entregue)' : ' (recebido)'); }).join(' · '),
      whenText: whenText, by: me, sid: sid, row: firstRow, at: now,
    }, sh, firstRow, rows.length, VID_SWAP_HEADERS_, VID_SWAP_EXTRA_HEADERS_);
  }
  if (sid) { try { cache.put('vidswap_' + sid, JSON.stringify(result), 600); } catch (e) {} }
  return result;
}

/** Odômetro digitado → inteiro ("12.345" / "12,345" = milhar; "12345,6" → 12346). null se vazio/inválido. */
function swapOdometer_(v) {
  const s = String(v == null ? '' : v).trim().replace(/\s+/g, '');
  if (!s) return null;
  if (/^\d{1,3}([.,]\d{3})+$/.test(s)) return Number(s.replace(/[.,]/g, ''));
  const n = Number(s.replace(',', '.'));
  return isFinite(n) && n >= 0 ? Math.round(n) : null;
}

/** EUA (milhas) × resto. Canadá marca km. */
function countryKeyIsUs_(country) {
  return isNaCountry_(country) && normCountry_(country) !== 'canada';
}

function sendVidSwapEmail_(x, blobs) {
  const e = escapeHtml_;
  const L = x.en
    ? { kicker: 'STREET VIEW · FLEET', give: 'Car handed over', swap: 'Car swap', from: 'Handed over by', to: 'Received by',
        plate: 'Plate', odo: 'Odometer', fuel: 'Fuel', dmg: 'Damage', dmgYes: 'YES', dmgNo: 'None', items: 'Went with the car',
        when: 'When', logged: 'Logged', by: 'Logged by', notes: 'Notes', map: 'see on map', where: 'Where', drive: 'open in Drive',
        sides: { front: 'Front', right: 'Right side', left: 'Left side', back: 'Back' },
        fuelL: { Reserva: 'Empty', '1/4': '1/4', '1/2': '1/2', '3/4': '3/4', Cheio: 'Full' },
        itemsL: { 'Chave(s)': 'Key(s)', 'Documentos do carro': 'Car documents', 'Câmera / equipamento': 'Camera / equipment', 'Celular do projeto': 'Project phone', 'Bafômetro': 'Breathalyzer' },
        foot: 'Sent automatically by the drivers app ("VID swap"). Logged in the "' + CONFIG.vidSwapSheet + '" tab of the Mastersheet.' }
    : { kicker: 'STREET VIEW LATAM · FROTA', give: 'Entrega de carro', swap: 'Troca de carro', from: 'Quem entregou', to: 'Quem recebeu',
        plate: 'Placa', odo: 'Odômetro', fuel: 'Combustível', dmg: 'Avarias', dmgYes: 'SIM', dmgNo: 'Nenhuma', items: 'Foi junto com o carro',
        when: 'Quando foi', logged: 'Registrado', by: 'Registrado por', notes: 'Observação', map: 'ver no mapa', where: 'Onde', drive: 'abrir no Drive',
        sides: { front: 'Frente', right: 'Lateral direita', left: 'Lateral esquerda', back: 'Traseira' },
        fuelL: {}, itemsL: {},
        foot: 'Enviado automaticamente pelo app dos motoristas ("VID swap"). Registro na aba "' + CONFIG.vidSwapSheet + '" da Mastersheet.' };
  const title = x.mode === 'swap' ? L.swap : L.give;
  const label = 'color:#64748B;padding:6px 14px 6px 0;vertical-align:top;white-space:nowrap';
  const val = 'padding:6px 0;vertical-align:top';
  const who = function(p) { return '<b>' + e(p.name || p.email || '—') + '</b>' + (p.email && p.name ? ' <span style="color:#64748B">' + e(p.email) + '</span>' : ''); };
  const inline = {};
  let carsHtml = '';
  x.cars.forEach(function(c, ci) {
    const odo = (x.en ? naNum_(c.odometer) : String(c.odometer)) + ' ' + x.unit;
    carsHtml += '<div style="border:1px solid #E2E8F0;border-radius:10px;padding:12px 14px;margin-top:14px">' +
      '<div style="font-size:16px;font-weight:bold;margin-bottom:6px">VID ' + e(c.vid) + ' — ' + e(c.giver.name || c.giver.email) + ' → ' + e(c.taker.name || c.taker.email) + '</div>' +
      '<table style="border-collapse:collapse;font-size:14px">' +
        '<tr><td style="' + label + '">' + L.from + '</td><td style="' + val + '">' + who(c.giver) + '</td></tr>' +
        '<tr><td style="' + label + '">' + L.to + '</td><td style="' + val + '">' + who(c.taker) + '</td></tr>' +
        (c.plate ? '<tr><td style="' + label + '">' + L.plate + '</td><td style="' + val + '">' + e(c.plate) + '</td></tr>' : '') +
        '<tr><td style="' + label + '">' + L.odo + '</td><td style="' + val + '">' + e(odo) + '</td></tr>' +
        (c.fuel ? '<tr><td style="' + label + '">' + L.fuel + '</td><td style="' + val + '">' + e(L.fuelL[c.fuel] || c.fuel) + '</td></tr>' : '') +
        '<tr><td style="' + label + '">' + L.dmg + '</td><td style="' + val + '">' + (c.damage === 'yes'
          ? '<b style="color:#B91C1C">' + L.dmgYes + '</b>' + (c.damageNotes ? ' — ' + e(c.damageNotes).replace(/\n/g, '<br>') : '')
          : L.dmgNo) + '</td></tr>' +
        (c.items.length ? '<tr><td style="' + label + '">' + L.items + '</td><td style="' + val + '">' + e(c.items.map(function(k) { const pt = VID_SWAP_ITEMS_[k]; return L.itemsL[pt] || pt; }).join(', ')) + '</td></tr>' : '') +
      '</table><table style="border-collapse:collapse;width:100%;margin-top:8px"><tr>' +
      VID_SWAP_SIDES_.map(function(side) {
        const cid = 'c' + ci + side;
        if (blobs[cid]) inline[cid] = blobs[cid];
        return '<td style="padding:0 6px 0 0;vertical-align:top;width:25%">' +
          '<div style="font-size:12px;color:#64748B;margin-bottom:4px">' + L.sides[side] + '</div>' +
          (blobs[cid] ? '<img src="cid:' + cid + '" alt="" style="width:100%;max-width:150px;border-radius:8px;border:1px solid #E2E8F0;display:block">' : '') +
          (c.urls[side] ? '<a href="' + e(c.urls[side]) + '" style="font-size:11px;color:#2C5282">' + L.drive + '</a>' : '') + '</td>';
      }).join('') + '</tr></table></div>';
  });
  const html =
    '<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;color:#1A202C;max-width:680px;line-height:1.45">' +
    '<div style="background:#1A365D;color:#fff;border-radius:12px 12px 0 0;padding:16px 20px">' +
      '<div style="font-size:12px;letter-spacing:.06em;opacity:.8">' + L.kicker + '</div>' +
      '<div style="font-size:20px;font-weight:bold;margin-top:2px">' + title + ' · ' + x.cars.map(function(c) { return 'VID ' + e(c.vid); }).join(' ⇄ ') + '</div></div>' +
    '<div style="border:1px solid #E2E8F0;border-top:0;border-radius:0 0 12px 12px;padding:16px 20px">' +
    '<table style="border-collapse:collapse;font-size:14px">' +
      '<tr><td style="' + label + '">' + L.when + '</td><td style="' + val + '">' + e(x.whenText || x.when) + '</td></tr>' +
      '<tr><td style="' + label + '">' + L.logged + '</td><td style="' + val + '">' + e(x.when) + ' (' + e(x.tz) + ')</td></tr>' +
      '<tr><td style="' + label + '">' + L.by + '</td><td style="' + val + '">' + e(x.by.name || x.by.email) + '</td></tr>' +
      (x.loc ? '<tr><td style="' + label + '">' + L.where + '</td><td style="' + val + '"><a href="https://www.google.com/maps/search/?api=1&query=' + e(x.loc) + '" style="color:#2C5282">' + L.map + '</a></td></tr>' : '') +
      (x.notes ? '<tr><td style="' + label + '">' + L.notes + '</td><td style="' + val + '">' + e(x.notes).replace(/\n/g, '<br>') + '</td></tr>' : '') +
    '</table>' + carsHtml +
    '<p style="font-size:12px;color:#94A3B8;margin:14px 0 0">' + e(L.foot) + '</p>' +
    '</div></div>';
  const text = title + ' — ' + x.cars.map(function(c) {
    return 'VID ' + c.vid + ': ' + (c.giver.name || c.giver.email) + ' → ' + (c.taker.name || c.taker.email) +
      (c.plate ? ' · ' + L.plate + ' ' + c.plate : '') + ' · ' + L.odo + ' ' + c.odometer + ' ' + x.unit +
      (c.damage === 'yes' ? ' · ' + L.dmg + ': ' + L.dmgYes + (c.damageNotes ? ' (' + c.damageNotes + ')' : '') : '');
  }).join('\n') + '\n' + L.when + ': ' + (x.whenText || x.when) + '\n' + L.by + ': ' + (x.by.name || x.by.email) +
    (x.notes ? '\n' + L.notes + ': ' + x.notes : '');
  MailApp.sendEmail({
    to: x.to,
    subject: title + ' · ' + x.cars.map(function(c) { return 'VID ' + c.vid + ' ' + (c.giver.name || c.giver.email) + ' → ' + (c.taker.name || c.taker.email); }).join(' | '),
    body: text,
    htmlBody: html,
    inlineImages: inline,
    name: x.en ? 'SV · Fleet' : 'SV LATAM · Frota',
  });
}

// ================================================================
// v6.08: TROCAS — "com quem foi" (motorista | warehouse) + "Outro" (fora da lista) com revisão
// ================================================================
/**
 * vid-swap.html pergunta "Com quem foi?" (outro motorista | warehouse) antes da lista; disk-swap.html só
 * lista motoristas. As listas mostram SÓ o país do motorista + os extras aprovados + "Outro" (nome digitado).
 *
 *  • GET getSwapPlaces&country=X (PÚBLICO) → warehouses do país + extras aprovados (aba "Swap Extras").
 *    Warehouses vêm da "ACERTUS WH List" — planilha de TERCEIROS, só compartilhada pra leitura: aqui só
 *    LEMOS, e só id/nome/cidade/estado/país/lat/lng saem (contato, telefone, e-mail e comentário NUNCA
 *    saem daqui nem vão pro log). Cache de 6h + última cópia boa na aba "Warehouses (cópia)": se a
 *    planilha deixar de abrir (mudou o compartilhamento), o app segue com a cópia.
 *    Script Property WAREHOUSE_SHEET_ID troca a planilha sem reimplantar.
 *  • vidSwap/diskHandover com isOther (nome digitado) → linha "pending" na aba "Swap Others" + e-mail
 *    (EMAIL_CONFIG.recipients + Script Property SWAP_OTHER_NOTIFY, vírgulas) com link pro swap-review.html.
 *    Falha aqui NUNCA derruba a troca (ela já está gravada). Payload antigo (sem isOther) grava igual a antes.
 *  • swap-review.html (super admin) → POST getSwapOthers / resolveSwapOther {id, action, replaceWith}:
 *      add     → entra na "Swap Extras" (sem repetir tipo+país+nome) e passa a aparecer na lista do país;
 *      replace → reescreve o nome (e o e-mail, se for motorista) na linha original da VID Swaps / Disk
 *                Handovers; na troca de disco corrige também a SSD Tracking QUANDO dá pra achar as linhas
 *                com segurança (mesma hora + quem registrou + nome digitado + cada disco exatamente 1 vez).
 *    NUNCA escreve na planilha da ACERTUS nem na HR. Linha manual na "Swap Extras" também vale
 *    (Tipo = person | warehouse, País, Nome; ID pode ficar vazio; País vazio = aparece em todos).
 * ▶ Depois de implantar: criar a Script Property WAREHOUSE_SHEET_ID (ID da "ACERTUS WH List") e rodar
 *   testSwapWarehouses() no editor (confere se a conta consegue ler a lista).
 */
const SWAP_PLACES = {
  whSheetId: '',             // ⚠ o ID da "ACERTUS WH List" fica SÓ na Script Property WAREHOUSE_SHEET_ID: o repo é público
                             //   e a planilha (de terceiros, com contatos) abre pra qualquer um com o link
  whSheetProp: 'WAREHOUSE_SHEET_ID',
  whTab: 'Sheet1',
  whCacheKey: 'swap_wh_v1',
  whCacheSec: 21600,         // 6h (máximo do CacheService)
  whFailCacheSec: 1800,      // planilha não abriu: segue com a cópia e só tenta de novo em 30 min
  whDigestProp: 'SWAP_WH_DIGEST',
  extrasCacheKey: 'swap_extras_v1',
  extrasCacheSec: 600,
  notifyProp: 'SWAP_OTHER_NOTIFY',
  mailCountProp: 'SWAP_OTHER_MAIL_COUNT',
  maxMailsPerDay: 60,
  reviewUrl: 'https://latamace.com/swap-review.html',
  listDays: 60,              // getSwapOthers: resolvidos dos últimos N dias (pendentes vêm todos)
};
const SWAP_EXTRAS_HEADERS_ = ['ID', 'Tipo', 'País', 'Nome', 'Adicionado em', 'Adicionado por', 'Origem'];
const SWAP_OTHERS_HEADERS_ = ['ID', 'Criado em', 'Status', 'Tipo', 'Nome digitado', 'País', 'Origem', 'Modo', 'Resumo',
  'Quando foi', 'Quem registrou', 'E-mail de quem registrou', 'ID do envio', 'Linha', 'Registrado em (troca)',
  'Aviso por e-mail', 'Resolvido em', 'Resolvido por', 'Trocado por', 'Trocado por (e-mail/ID)', 'Observação'];
const SWAP_WH_COPY_HEADERS_ = ['ID', 'Nome', 'Cidade', 'Estado', 'País', 'Lat', 'Lng'];
// Colunas que a v6.08 acrescenta NO FIM das abas (achadas pelo cabeçalho; as de sempre não mudam de lugar).
const VID_SWAP_EXTRA_HEADERS_ = ['Com quem (tipo)', 'ID da warehouse', 'Fora da lista', 'Revisão (Swap Others)'];
const DISK_HANDOVER_EXTRA_HEADERS_ = ['Fora da lista', 'Revisão (Swap Others)'];
const SWAP_OTHER_ID_RE_ = /^SO-\d{8}-[a-z0-9]{4,12}$/i;
// O que aconteceu, pro e-mail: [verbo, preposição]
const SWAP_MODE_PT_ = {
  vidSwap: { give: ['entregou o carro', 'pra'], take: ['recebeu o carro', 'de'], swap: ['trocou de carro', 'com'] },
  diskHandover: { out: ['entregou disco(s)', 'pra'], in: ['recebeu disco(s)', 'de'] },
};

// ---------- chaves ----------

/** Cabeçalho → chave sem acento/caixa/pontuação ('País' → 'pais'). */
function swapHeaderKey_(h) {
  let s = String(h == null ? '' : h).toLowerCase();
  try { s = s.normalize('NFD'); } catch (e) {}
  return s.replace(/[̀-ͯ]/g, '').replace(/[^a-z0-9]/g, '');
}

/** País → chave ('Brasil' → 'brazil', 'USA'/'EUA' → 'united states', 'Canadá' → 'canada'). */
function swapCountryKey_(c) {
  const k = accessReqCountryKey_(c);
  if (k && k !== 'canada' && isNaCountry_(c)) return 'united states';
  return k;
}

/** Nome → chave de comparação (sem acento, caixa, espaços extras). */
function swapNameKey_(s) {
  let v = accessReqLine_(s).toLowerCase();
  try { v = v.normalize('NFD'); } catch (e) {}
  return v.replace(/[̀-ͯ]/g, '');
}

function swapNewId_(prefix, now) {
  const day = Utilities.formatDate(now || new Date(), Session.getScriptTimeZone(), 'yyyyMMdd');
  return prefix + '-' + day + '-' + Utilities.getUuid().replace(/[^a-f0-9]/gi, '').slice(0, 6).toLowerCase();
}

// ---------- abas próprias (Mastersheet), lidas pelo NOME das colunas ----------

/** → { sheet, headers, col } (col = chave → índice 0-based) | null. write=true cria aba/cabeçalho que faltar. */
function swapTab_(ss, name, headers, write) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    if (!write) return null;
    sheet = ss.insertSheet(name);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sheet.setFrozenRows(1);
    Logger.log('[Swaps] aba "' + name + '" criada');
  }
  const lastCol = sheet.getLastColumn();
  let head = lastCol ? sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) { return String(h == null ? '' : h).trim(); }) : [];
  if (write) {
    const have = {};
    head.forEach(function (h) { if (h) have[swapHeaderKey_(h)] = true; });
    const add = headers.filter(function (h) { return !have[swapHeaderKey_(h)]; });
    if (add.length) {
      const need = head.length + add.length;
      if (sheet.getMaxColumns() < need) sheet.insertColumnsAfter(sheet.getMaxColumns(), need - sheet.getMaxColumns());
      sheet.getRange(1, head.length + 1, 1, add.length).setValues([add]).setFontWeight('bold');
      head = head.concat(add);
    }
  }
  const col = {};
  head.forEach(function (h, i) { const k = swapHeaderKey_(h); if (k && col[k] == null) col[k] = i; });
  return { sheet: sheet, headers: head, col: col };
}

/** Linhas da aba → [{ row, get(cabeçalho) }]. */
function swapTabRows_(ctx) {
  const last = ctx.sheet.getLastRow();
  if (last < 2 || !ctx.headers.length) return [];
  return ctx.sheet.getRange(2, 1, last - 1, ctx.headers.length).getValues().map(function (r, i) {
    return { row: i + 2, get: function (h) { const c = ctx.col[swapHeaderKey_(h)]; return c == null ? '' : r[c]; } };
  });
}

/** Acrescenta uma linha ({ 'Cabeçalho': valor }); cabeçalho que a aba não tem é ignorado. */
function swapTabAppend_(ctx, values) {
  const byKey = {};
  Object.keys(values).forEach(function (h) { byKey[swapHeaderKey_(h)] = values[h]; });
  ctx.sheet.appendRow(ctx.headers.map(function (h) {
    const k = swapHeaderKey_(h);
    return Object.prototype.hasOwnProperty.call(byKey, k) ? byKey[k] : '';
  }));
}

/** Grava células da linha `row` ({ 'Cabeçalho': valor }). */
function swapTabSet_(ctx, row, values) {
  Object.keys(values).forEach(function (h) {
    const c = ctx.col[swapHeaderKey_(h)];
    if (c != null) ctx.sheet.getRange(row, c + 1).setValue(values[h]);
  });
}

// ---------- colunas novas no fim da VID Swaps / Disk Handovers ----------

/** chave do cabeçalho → nº da coluna (1-based). Cria no FIM da aba as colunas extras que faltam. */
function swapExtraCols_(sh, base, extra) {
  const lastCol = Math.max(sh.getLastColumn(), base.length);
  const head = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  const col = {};
  head.forEach(function (h, i) { const k = swapHeaderKey_(h); if (k && !col[k]) col[k] = i + 1; });
  const add = extra.filter(function (h) { return !col[swapHeaderKey_(h)]; });
  if (add.length) {
    const start = lastCol + 1;   // depois de tudo (coluna manual de alguém fica antes das novas, nunca por cima)
    const need = lastCol + add.length;
    if (sh.getMaxColumns() < need) sh.insertColumnsAfter(sh.getMaxColumns(), need - sh.getMaxColumns());
    sh.getRange(1, start, 1, add.length).setValues([add]).setFontWeight('bold');
    add.forEach(function (h, i) { col[swapHeaderKey_(h)] = start + i; });
    Logger.log('[Swaps] colunas novas no fim de "' + sh.getName() + '": ' + add.join(', '));
  }
  return col;
}

/** Grava { 'Cabeçalho extra': valor } nas linhas row..row+n-1 (uma coluna por vez — não encosta em mais nada). */
function swapWriteExtraCols_(sh, row, n, base, extra, values) {
  const col = swapExtraCols_(sh, base, extra);
  Object.keys(values).forEach(function (h) {
    const c = col[swapHeaderKey_(h)];
    if (!c) return;
    const vals = [];
    for (let i = 0; i < n; i++) vals.push([values[h]]);
    sh.getRange(row, c, n, 1).setValues(vals);
  });
  return col;
}

// ---------- "Outro" (nome digitado) na hora da troca ----------

/** Payload marcou nome digitado (isOther), sem e-mail, e ele ainda não é um extra aprovado do país? */
function swapIsOther_(data, other, kind, country) {
  if (!data || data.isOther !== true || other.email || !other.name) return false;
  try {
    const hit = swapFindExtra_(kind, country, other.name);
    if (hit) { Logger.log('[Swaps] nome digitado já é extra aprovado (' + hit.id + ') — não vira pendente'); return false; }
  } catch (err) { Logger.log('[Swaps] extras ilegíveis — segue como pendente: ' + err); }
  return true;
}

/**
 * Troca JÁ gravada: registra o pendente + e-mail e marca a coluna "Revisão" da(s) linha(s).
 * Nunca lança — devolve { pending:true, id, mailed } | { pending:false, error }.
 */
function swapOtherAfterSave_(ss, rec, sh, row, n, base, extra) {
  const tag = rec.source === 'vidSwap' ? '[VID Swap]' : '[Disk Handover]';
  let out;
  try {
    rec.typed = accessReqLine_(rec.typed).slice(0, 120);
    rec.id = swapNewId_('SO', rec.at);
    out = { pending: true, id: rec.id, mailed: swapRecordOther_(ss, rec) };
  } catch (err) {
    Logger.log(tag + ' ⚠ não consegui registrar o nome fora da lista: ' + err);
    out = { pending: false, error: String(err && err.message || err) };
  }
  try {
    swapWriteExtraCols_(sh, row, n, base, extra, {
      'Revisão (Swap Others)': accessReqCell_(out.pending ? 'Pendente · ' + out.id : 'FALHOU registrar: ' + String(out.error).slice(0, 200)),
    });
  } catch (err) { Logger.log(tag + ' coluna Revisão falhou: ' + err); }
  return out;
}

/** Linha "pending" na Swap Others + e-mail. Retorna true se o e-mail saiu (falha de e-mail não lança). */
function swapRecordOther_(ss, rec) {
  const cell = accessReqCell_;
  const ctx = swapTab_(ss, CONFIG.swapOthersSheet, SWAP_OTHERS_HEADERS_, true);
  swapTabAppend_(ctx, {
    'ID': rec.id, 'Criado em': rec.at, 'Status': 'pending', 'Tipo': rec.kind, 'Nome digitado': cell(rec.typed),
    'País': cell(rec.country), 'Origem': rec.source, 'Modo': rec.mode, 'Resumo': cell(rec.summary),
    'Quando foi': cell(rec.whenText), 'Quem registrou': cell(rec.by.name), 'E-mail de quem registrou': cell(rec.by.email),
    'ID do envio': cell(rec.sid), 'Linha': rec.row, 'Registrado em (troca)': rec.at,
  });
  Logger.log('[Swaps] pendente ' + rec.id + ' (' + rec.source + ' · ' + rec.kind + ')');
  let mailed = false, status = '';
  try {
    mailed = sendSwapOtherEmail_(rec);
    status = mailed ? 'Enviado ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM HH:mm')
                    : 'Não enviado (sem destinatário ou limite do dia)';
  } catch (err) {
    status = 'FALHOU: ' + err;
    Logger.log('[Swaps] ⚠ e-mail do pendente ' + rec.id + ' falhou: ' + err);
  }
  try {
    const hit = swapTabRows_(ctx).filter(function (r) { return String(r.get('ID')).trim() === rec.id; })[0];
    if (hit) swapTabSet_(ctx, hit.row, { 'Aviso por e-mail': cell(status) });
  } catch (e) {}
  return mailed;
}

function swapOtherNotifyTo_() { return swapRecipients_(EMAIL_CONFIG.recipients, SWAP_PLACES.notifyProp); }

/** Conta 1 aviso do dia; false = já mandou maxMailsPerDay hoje (o pendente fica só na planilha). */
function swapOtherMailBudget_() {
  const props = PropertiesService.getScriptProperties();
  const day = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd');
  let st = {};
  try { st = JSON.parse(props.getProperty(SWAP_PLACES.mailCountProp) || '{}') || {}; } catch (e) { st = {}; }
  const n = st.d === day ? (Number(st.n) || 0) : 0;
  if (n >= SWAP_PLACES.maxMailsPerDay) return false;
  props.setProperty(SWAP_PLACES.mailCountProp, JSON.stringify({ d: day, n: n + 1 }));
  return true;
}

/** Aviso pro admin (PT): o que foi digitado, quem, qual troca, país + botão pro swap-review.html?id=. */
function sendSwapOtherEmail_(rec) {
  const to = swapOtherNotifyTo_();
  if (!to) { Logger.log('[Swaps] ⚠ sem destinatário pro aviso de ' + rec.id); return false; }
  if (!swapOtherMailBudget_()) {
    Logger.log('[Swaps] ⚠ limite de ' + SWAP_PLACES.maxMailsPerDay + ' avisos/dia — ' + rec.id + ' ficou só na planilha');
    return false;
  }
  const m = (SWAP_MODE_PT_[rec.source] || {})[rec.mode] || ['registrou uma troca', 'com'];
  const kindPt = rec.kind === 'warehouse' ? 'Warehouse' : 'Pessoa';
  const what = (rec.by.name || rec.by.email) + ' ' + m[0] + ' ' + m[1] + ' "' + rec.typed + '"';
  const link = SWAP_PLACES.reviewUrl + '?id=' + encodeURIComponent(rec.id);
  const rows = [
    ['Digitado', '"' + rec.typed + '"'],
    ['Tipo', kindPt + ' — não está na lista'],
    ['O que aconteceu', (rec.source === 'vidSwap' ? 'Troca de VID' : 'Troca de disco') + ': ' + what],
    ['Detalhes', rec.summary || '—'],
    ['País', rec.country || '—'],
    ['Quando foi', rec.whenText || '—'],
    ['Quem registrou', (rec.by.name || '—') + (rec.by.email ? ' (' + rec.by.email + ')' : '')],
    ['ID', rec.id],
  ];
  const table = '<table style="border-collapse:collapse;width:100%;font-size:14px;">' + rows.map(function (kv) {
    return '<tr><td style="padding:6px 10px 6px 0;color:#4A5568;vertical-align:top;white-space:nowrap;border-bottom:1px solid #EDF2F7;">' +
      escapeHtml_(kv[0]) + '</td><td style="padding:6px 0;vertical-align:top;border-bottom:1px solid #EDF2F7;">' +
      accessReqHtmlText_(kv[1]) + '</td></tr>';
  }).join('') + '</table>';
  const inner = '<p style="margin:0 0 12px;">Numa troca do app, o motorista digitou um nome que <b>não está na lista</b>. ' +
    'Dá pra <b>adicionar à lista</b> (passa a aparecer pra todo mundo do país) ou <b>trocar</b> por um motorista/warehouse ' +
    'que já existe — aí a troca é corrigida na planilha.</p>' + table +
    accessReqMailButton_(link, 'Revisar: adicionar ou trocar') +
    '<p style="margin:8px 0 0;color:#718096;font-size:12px;">Enviado automaticamente pelo app dos motoristas. Registro na aba "' +
    escapeHtml_(CONFIG.swapOthersSheet) + '" da Mastersheet.</p>';
  const text = 'Nome fora da lista numa troca\n\n' + rows.map(function (kv) { return kv[0] + ': ' + kv[1]; }).join('\n') +
    '\n\nRevisar (adicionar à lista ou trocar): ' + link;
  MailApp.sendEmail({
    to: to,
    subject: '[Trocas] Fora da lista: "' + rec.typed + '" · ' + kindPt + (rec.country ? ' · ' + rec.country : ''),
    body: text,
    htmlBody: accessReqMailShell_('Nome fora da lista numa troca', inner),
    name: 'SV LATAM · Trocas',
  });
  return true;
}

// ---------- warehouses (planilha de terceiros — SÓ LEITURA) ----------

function swapWarehouseSheetId_() {
  let p = '';
  try { p = String(PropertiesService.getScriptProperties().getProperty(SWAP_PLACES.whSheetProp) || '').trim(); } catch (e) {}
  return p || SWAP_PLACES.whSheetId;
}

/**
 * Valores crus da planilha → [{ id, name, city, state, country, lat, lng }] | null (cabeçalho não achado).
 * O cabeçalho NÃO é a linha 1: é a linha com STORAGE_PARENT. Só as colunas públicas são lidas aqui.
 * País: Canada quando Region é CANADA (ou o ID começa com CAN-); senão United States.
 */
function swapParseWarehouses_(values) {
  if (!Array.isArray(values)) return null;
  let h = -1, cId = -1;
  for (let i = 0; i < Math.min(values.length, 40) && h < 0; i++) {
    const r = values[i] || [];
    for (let j = 0; j < r.length; j++) {
      if (String(r[j] == null ? '' : r[j]).trim().toUpperCase() === 'STORAGE_PARENT') { h = i; cId = j; break; }
    }
  }
  if (h < 0) return null;
  const head = (values[h] || []).map(swapHeaderKey_);
  const at = function (k) { return head.indexOf(k); };
  const cRegion = at('region'), cCity = at('city'), cState = at('state'), cLat = at('latitude'), cLng = at('longitude');
  const txt = function (r, c) { return c < 0 ? '' : accessReqLine_(r[c]).slice(0, 80); };
  const num = function (r, c) {
    if (c < 0 || r[c] === '' || r[c] == null) return null;
    const n = Number(r[c]);
    return isFinite(n) ? Math.round(n * 1e5) / 1e5 : null;
  };
  const out = [], seen = {};
  for (let i = h + 1; i < values.length; i++) {
    const r = values[i] || [];
    const id = txt(r, cId);
    const k = id.toUpperCase();
    if (!id || k === 'STORAGE_PARENT' || seen[k]) continue;
    seen[k] = true;
    const city = txt(r, cCity), state = txt(r, cState);
    const place = [city, state].filter(String).join(', ');
    out.push({
      id: id, name: place ? place + ' (' + id + ')' : id, city: city, state: state,
      country: (/canada/i.test(txt(r, cRegion)) || /^CAN-/i.test(id)) ? 'Canada' : 'United States',
      lat: num(r, cLat), lng: num(r, cLng),
    });
  }
  out.sort(function (a, b) { return a.name < b.name ? -1 : a.name > b.name ? 1 : 0; });
  return out;
}

function swapPutWhCache_(cache, list, source, seconds) {
  try {
    const s = JSON.stringify({ list: list, source: source });
    if (s.length < 95000) cache.put(SWAP_PLACES.whCacheKey, s, seconds);
    else Logger.log('[Swap Places] lista de warehouses grande demais pro cache (' + s.length + 'B)');
  } catch (e) { Logger.log('[Swap Places] cache falhou: ' + e); }
}

/**
 * Lista de warehouses → { list, source: 'cache' | 'live' | 'last-good' | 'none' }.
 * Planilha não abriu / formato mudou / veio vazia → última cópia boa (aba "Warehouses (cópia)").
 */
function getSwapWarehouses_(force) {
  const cache = CacheService.getScriptCache();
  if (!force) {
    try {
      const hit = cache.get(SWAP_PLACES.whCacheKey);
      if (hit) { const p = JSON.parse(hit); if (p && Array.isArray(p.list)) return { list: p.list, source: p.source === 'live' ? 'cache' : p.source }; }
    } catch (e) {}
  }
  let list = null, why = '';
  try {
    const whSheet = swapWarehouseSheetId_();
    if (!whSheet) throw new Error('Script Property ' + SWAP_PLACES.whSheetProp + ' não configurada');
    const wss = SpreadsheetApp.openById(whSheet);
    const sh = wss.getSheetByName(SWAP_PLACES.whTab) || wss.getSheets()[0];
    list = swapParseWarehouses_(sh.getDataRange().getValues());
    if (!list) why = 'cabeçalho STORAGE_PARENT não encontrado';
    else if (!list.length) { why = 'nenhuma warehouse na planilha'; list = null; }
  } catch (err) {
    why = String(err && err.message || err);
  }
  if (list) {
    swapPutWhCache_(cache, list, 'live', SWAP_PLACES.whCacheSec);
    try { swapSaveWarehouseCopy_(list); } catch (err) { Logger.log('[Swap Places] cópia das warehouses falhou: ' + err); }
    return { list: list, source: 'live' };
  }
  Logger.log('[Swap Places] ⚠ lista de warehouses indisponível (' + why + ') — usando a última cópia');
  let copy = [];
  try { copy = swapReadWarehouseCopy_(); } catch (err) { Logger.log('[Swap Places] cópia ilegível: ' + err); }
  const source = copy.length ? 'last-good' : 'none';
  swapPutWhCache_(cache, copy, source, SWAP_PLACES.whFailCacheSec);
  return { list: copy, source: source };
}

/** Última cópia boa (só colunas públicas) — regrava a aba só quando a lista muda. */
function swapSaveWarehouseCopy_(list) {
  const json = JSON.stringify(list);
  const digest = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, json, Utilities.Charset.UTF_8));
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty(SWAP_PLACES.whDigestProp) === digest) return false;
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sh = ss.getSheetByName(CONFIG.swapWarehouseCopySheet) || ss.insertSheet(CONFIG.swapWarehouseCopySheet);
  const cell = accessReqCell_;
  const rows = [SWAP_WH_COPY_HEADERS_].concat(list.map(function (w) {
    return [cell(w.id), cell(w.name), cell(w.city), cell(w.state), w.country, w.lat == null ? '' : w.lat, w.lng == null ? '' : w.lng];
  }));
  sh.clearContents();
  if (sh.getMaxRows() < rows.length) sh.insertRowsAfter(sh.getMaxRows(), rows.length - sh.getMaxRows());
  sh.getRange(1, 1, rows.length, SWAP_WH_COPY_HEADERS_.length).setValues(rows);
  sh.getRange(1, 1, 1, SWAP_WH_COPY_HEADERS_.length).setFontWeight('bold');
  sh.setFrozenRows(1);
  props.setProperty(SWAP_PLACES.whDigestProp, digest);
  Logger.log('[Swap Places] cópia das warehouses atualizada: ' + list.length);
  return true;
}

function swapReadWarehouseCopy_() {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sh = ss.getSheetByName(CONFIG.swapWarehouseCopySheet);
  if (!sh || sh.getLastRow() < 2) return [];
  const n = function (v) { return v === '' || v == null || !isFinite(Number(v)) ? null : Number(v); };
  return sh.getRange(2, 1, sh.getLastRow() - 1, SWAP_WH_COPY_HEADERS_.length).getValues()
    .filter(function (r) { return String(r[0] == null ? '' : r[0]).trim(); })
    .map(function (r) {
      const s = function (v) { return String(v == null ? '' : v).trim(); };
      return { id: s(r[0]), name: s(r[1]) || s(r[0]), city: s(r[2]), state: s(r[3]), country: s(r[4]) || 'United States', lat: n(r[5]), lng: n(r[6]) };
    });
}

// ---------- extras aprovados (aba "Swap Extras") ----------

/** → [{ id, kind: 'person'|'warehouse', country, name }] (cache de 10 min; noCache=true lê a aba). */
function readSwapExtras_(noCache) {
  const cache = CacheService.getScriptCache();
  if (!noCache) {
    try { const hit = cache.get(SWAP_PLACES.extrasCacheKey); if (hit) return JSON.parse(hit); } catch (e) {}
  }
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const ctx = swapTab_(ss, CONFIG.swapExtrasSheet, SWAP_EXTRAS_HEADERS_, false);
  const out = [];
  if (ctx) swapTabRows_(ctx).forEach(function (r) {
    const name = accessReqLine_(r.get('Nome')).slice(0, 120);
    if (!name) return;
    out.push({
      id: accessReqLine_(r.get('ID')).slice(0, 40) || ('SX-L' + r.row),
      kind: /ware|dep[oó]sito|almac|bodega/i.test(String(r.get('Tipo'))) ? 'warehouse' : 'person',
      country: accessReqLine_(r.get('País')).slice(0, 60), name: name,
    });
  });
  try { const s = JSON.stringify(out); if (s.length < 95000) cache.put(SWAP_PLACES.extrasCacheKey, s, SWAP_PLACES.extrasCacheSec); } catch (e) {}
  return out;
}

/** Extra do mesmo tipo + nome no país (extra sem país vale pra todos). */
function swapFindExtra_(kind, country, name, list) {
  const ck = swapCountryKey_(country), nk = swapNameKey_(name);
  if (!nk) return null;
  return (list || readSwapExtras_(false)).filter(function (x) {
    return x.kind === kind && swapNameKey_(x.name) === nk && (!x.country || !ck || swapCountryKey_(x.country) === ck);
  })[0] || null;
}

// ---------- GET getSwapPlaces (PÚBLICO) ----------

/** country vazio = todos os países (o swap-review.html usa assim). */
function getSwapPlaces_(country) {
  try {
    const key = country ? swapCountryKey_(country) : '';
    const inC = function (c) { return !key || swapCountryKey_(c) === key; };
    const naKeys = [swapCountryKey_('United States'), swapCountryKey_('Canada')];
    const wh = (!key || naKeys.indexOf(key) >= 0) ? getSwapWarehouses_(false) : { list: [], source: 'n/a' };
    let extras = [];
    try { extras = readSwapExtras_(false); } catch (err) { Logger.log('[Swap Places] extras falharam: ' + err); }
    const pubX = function (x) { return { id: x.id, name: x.name, country: x.country }; };
    const xIn = function (x) { return !x.country || inC(x.country); };
    return {
      success: true, country: String(country || ''), source: wh.source,
      warehouses: wh.list.filter(function (w) { return inC(w.country); }).map(function (w) {
        return { id: w.id, name: w.name, city: w.city, state: w.state, country: w.country, lat: w.lat, lng: w.lng };
      }),
      extras: {
        people: extras.filter(function (x) { return x.kind === 'person' && xIn(x); }).map(pubX),
        warehouses: extras.filter(function (x) { return x.kind === 'warehouse' && xIn(x); }).map(pubX),
      },
    };
  } catch (err) {
    Logger.log('[Swap Places] getSwapPlaces erro: ' + (err && err.stack || err));
    return { success: false, error: 'erro no servidor — tente de novo mais tarde' };   // público: detalhe só no log
  }
}

/** ▶ Rodar no editor depois de implantar: lê a planilha de warehouses AGORA e loga só as contagens. */
function testSwapWarehouses() {
  const r = getSwapWarehouses_(true);
  const by = {};
  r.list.forEach(function (w) { by[w.country] = (by[w.country] || 0) + 1; });
  Logger.log('[Swap Places] fonte: ' + r.source + ' · ' + r.list.length + ' warehouse(s) · ' + JSON.stringify(by));
  return { source: r.source, total: r.list.length, byCountry: by };
}

// ---------- revisão (swap-review.html — super admin, checado no doPost) ----------

function swapOtherRows_(ctx) {
  return swapTabRows_(ctx).map(function (r) {
    const s = function (h) { const v = r.get(h); return String(v == null ? '' : v).trim(); };
    const d = function (h) { return accessReqDate_(r.get(h)); };
    const id = s('ID');
    if (!id) return null;
    return {
      row: r.row, id: id, createdAt: d('Criado em'), status: s('Status').toLowerCase() || 'pending',
      kind: /ware/i.test(s('Tipo')) ? 'warehouse' : 'person', typed: s('Nome digitado'), country: s('País'),
      source: s('Origem'), mode: s('Modo'), summary: s('Resumo'), whenText: s('Quando foi'),
      byName: s('Quem registrou'), byEmail: s('E-mail de quem registrou').toLowerCase(), sid: s('ID do envio'),
      firstRow: Number(r.get('Linha')) || 0, swapAt: d('Registrado em (troca)'), mail: s('Aviso por e-mail'),
      resolvedAt: d('Resolvido em'), resolvedBy: s('Resolvido por'), replacedWith: s('Trocado por'),
      replacedKey: s('Trocado por (e-mail/ID)'), note: s('Observação'),
    };
  }).filter(Boolean);
}

function swapOtherPublic_(r) {
  const iso = function (d) { return d ? d.toISOString() : ''; };
  return {
    id: r.id, createdAt: iso(r.createdAt), status: r.status, kind: r.kind, typed: r.typed, country: r.country,
    source: r.source, mode: r.mode, summary: r.summary, whenText: r.whenText, byName: r.byName, byEmail: r.byEmail,
    mail: r.mail, resolvedAt: iso(r.resolvedAt), resolvedBy: r.resolvedBy, replacedWith: r.replacedWith,
    replacedKey: r.replacedKey, note: r.note,
  };
}

/** POST getSwapOthers → { success, pending:N, items:[…] } — pendentes + resolvidos dos últimos 60 dias (+ o ?id= pedido). */
function getSwapOthers_(data) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
    const ctx = swapTab_(ss, CONFIG.swapOthersSheet, SWAP_OTHERS_HEADERS_, false);
    if (!ctx) return { success: true, pending: 0, items: [], configured: false };
    const rows = swapOtherRows_(ctx);
    const t = function (d) { return d ? d.getTime() : 0; };
    const cutoff = Date.now() - SWAP_PLACES.listDays * 86400000;
    const want = String((data && data.id) || '').trim().toUpperCase();
    const list = rows.filter(function (r) {
      return r.status === 'pending' || t(r.resolvedAt || r.createdAt) >= cutoff || (want && r.id.toUpperCase() === want);
    }).sort(function (a, b) { return t(b.createdAt) - t(a.createdAt); });
    return {
      success: true,
      pending: rows.filter(function (r) { return r.status === 'pending'; }).length,
      items: list.map(swapOtherPublic_),
    };
  } catch (err) {
    Logger.log('[Swaps] getSwapOthers erro: ' + (err && err.stack || err));
    return { success: false, error: String(err && err.message || err) };
  }
}

/**
 * POST resolveSwapOther {id, action:'add'|'replace', replaceWith, name?, actorUsername}.
 *   add     → aba Swap Extras (sem repetir) — `name` opcional corrige a grafia;
 *   replace → replaceWith = e-mail/nome do motorista (ou ID/nome de um extra) | ID/nome da warehouse.
 */
function resolveSwapOther_(data) {
  try {
    data = data || {};
    const action = String(data.action == null ? '' : data.action).trim().toLowerCase();
    if (action !== 'add' && action !== 'replace') return { success: false, code: 'INVALID', error: 'ação inválida (add | replace)' };
    const id = accessReqLine_(data.id);
    if (!SWAP_OTHER_ID_RE_.test(id)) return { success: false, code: 'INVALID', error: 'id inválido' };
    const actor = accessReqLine_(data.actorUsername || data.by).toLowerCase().slice(0, 60);
    return accessReqWithLock_(function () {
      const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
      const ctx = swapTab_(ss, CONFIG.swapOthersSheet, SWAP_OTHERS_HEADERS_, true);
      const r = swapOtherRows_(ctx).filter(function (x) { return x.id.toUpperCase() === id.toUpperCase(); })[0];
      if (!r) return { success: false, code: 'NOT_FOUND', error: 'não encontrado: ' + id };
      if (r.status !== 'pending') return { success: false, code: 'ALREADY', error: id + ' já foi resolvido (' + r.status + ')' };
      return action === 'add' ? swapResolveAdd_(ss, ctx, r, data, actor) : swapResolveReplace_(ss, ctx, r, data, actor);
    });
  } catch (err) {
    Logger.log('[Swaps] resolveSwapOther erro: ' + (err && err.stack || err));
    return { success: false, error: String(err && err.message || err) };
  }
}

function swapResolveAdd_(ss, ctx, r, data, actor) {
  const cell = accessReqCell_;
  const name = accessReqLine_(data.name || r.typed).slice(0, 120);
  if (name.length < 2) return { success: false, code: 'INVALID', error: 'nome curto demais' };
  const dup = swapFindExtra_(r.kind, r.country, name, readSwapExtras_(true));
  let extraId = dup ? dup.id : '';
  if (!dup) {
    const xctx = swapTab_(ss, CONFIG.swapExtrasSheet, SWAP_EXTRAS_HEADERS_, true);
    extraId = swapNewId_('SX', new Date());
    swapTabAppend_(xctx, {
      'ID': extraId, 'Tipo': r.kind, 'País': cell(r.country), 'Nome': cell(name),
      'Adicionado em': new Date(), 'Adicionado por': cell(actor), 'Origem': r.id,
    });
  }
  try { CacheService.getScriptCache().remove(SWAP_PLACES.extrasCacheKey); } catch (e) {}
  swapTabSet_(ctx, r.row, {
    'Status': 'added', 'Resolvido em': new Date(), 'Resolvido por': cell(actor),
    'Observação': cell(dup ? 'já estava na lista (' + dup.id + ')' : 'adicionado à lista (' + extraId + ')'),
  });
  let rowsMarked = 0;
  try {
    const src = swapLocateSourceRows_(ss, r);
    if (!src.error) rowsMarked = swapMarkReview_(src, 'Adicionado à lista · ' + r.id);
  } catch (err) { Logger.log('[Swaps] marcar a troca de ' + r.id + ' falhou: ' + err); }
  Logger.log('[Swaps] ' + r.id + ' → lista (' + (dup ? 'já estava: ' + dup.id : extraId) + ') por ' + actor);
  return { success: true, id: r.id, status: 'added', extraId: extraId, alreadyListed: !!dup, rowsMarked: rowsMarked };
}

function swapResolveReplace_(ss, ctx, r, data, actor) {
  const cell = accessReqCell_;
  const target = swapFindReplacement_(r.kind, data.replaceWith);
  if (target.error) return { success: false, code: 'INVALID', error: target.error };
  if (target.email && target.email === r.byEmail) return { success: false, code: 'INVALID', error: 'é a mesma pessoa que registrou a troca' };
  const src = swapLocateSourceRows_(ss, r);
  if (src.error) return { success: false, code: 'NOT_FOUND', error: src.error };

  const H = src.headers;
  src.rows.forEach(function (x) {
    const nameCol = H.indexOf(x.side === 'giver' ? 'Quem entregou' : 'Quem recebeu') + 1;
    const emailCol = H.indexOf(x.side === 'giver' ? 'E-mail (entregou)' : 'E-mail (recebeu)') + 1;
    src.sheet.getRange(x.row, nameCol).setValue(cell(target.name));
    src.sheet.getRange(x.row, emailCol).setValue(cell(target.email));
    if (src.isVid && r.kind === 'warehouse') {
      swapWriteExtraCols_(src.sheet, x.row, 1, VID_SWAP_HEADERS_, VID_SWAP_EXTRA_HEADERS_, { 'ID da warehouse': cell(target.id) });
    }
  });

  // Troca de disco: SSD Tracking (o disco tem que ir pra/vir de quem é de verdade)
  let ledger = null;
  if (!src.isVid && r.kind === 'person') {
    try { ledger = swapFixDiskLedger_(ss, src.rows[0], r, target); }
    catch (err) { ledger = { fixed: false, reason: 'SSD Tracking não corrigida (erro: ' + err + ') — confira à mão' }; }
  }
  const note = 'trocado: "' + r.typed + '" → "' + target.name + '"' + (ledger ? ' · ' + (ledger.fixed
    ? 'SSD Tracking corrigida (' + ledger.rows + ' linha(s)' + (ledger.added ? ' + ' + ledger.added + ' nova(s)' : '') + ')'
    : ledger.reason) : '');
  swapTabSet_(ctx, r.row, {
    'Status': 'replaced', 'Resolvido em': new Date(), 'Resolvido por': cell(actor),
    'Trocado por': cell(target.name), 'Trocado por (e-mail/ID)': cell(target.email || target.id), 'Observação': cell(note),
  });
  try { swapMarkReview_(src, 'Trocado · "' + r.typed + '" → "' + target.name + '" · ' + r.id); }
  catch (err) { Logger.log('[Swaps] coluna Revisão de ' + r.id + ' falhou: ' + err); }
  Logger.log('[Swaps] ' + r.id + ' trocado por ' + (target.email || target.id || target.name) + ' (' + src.rows.length + ' linha(s)) por ' + actor);
  return { success: true, id: r.id, status: 'replaced', replacedWith: target, rowsUpdated: src.rows.length, ledger: ledger };
}

/** Motoristas pra trocar: a lista do getDrivers (cache de 30 min) ou a HR. */
function swapDriversList_() {
  try { const c = CacheService.getScriptCache().get('checkin_drivers_v3'); if (c) return JSON.parse(c); } catch (e) {}
  return getActiveDrivers(true, true);
}

/** replaceWith → { name, email, id } | { error }. Pessoa: e-mail/nome do motorista ou extra; warehouse: ID/nome. */
function swapFindReplacement_(kind, raw) {
  const v = accessReqLine_(raw).slice(0, 160);
  if (!v) return { error: 'escolha por quem trocar' };
  const vk = swapNameKey_(v), vu = v.toUpperCase();
  const extras = readSwapExtras_(true).filter(function (x) { return x.kind === kind; });
  const extra = extras.filter(function (x) { return x.id.toUpperCase() === vu; })[0] ||
                extras.filter(function (x) { return swapNameKey_(x.name) === vk; })[0];
  if (kind === 'warehouse') {
    const wh = getSwapWarehouses_(false).list;
    const w = wh.filter(function (x) { return x.id.toUpperCase() === vu; })[0] || wh.filter(function (x) { return swapNameKey_(x.name) === vk; })[0];
    if (w) return { name: w.name, email: '', id: w.id };
    if (extra) return { name: extra.name, email: '', id: extra.id };
    return { error: 'warehouse não encontrada: ' + v };
  }
  const drivers = swapDriversList_();
  const d = /@/.test(v)
    ? drivers.filter(function (x) { return String(x.email || '').trim().toLowerCase() === v.toLowerCase(); })[0]
    : drivers.filter(function (x) { return swapNameKey_(x.name) === vk; })[0];
  if (d) return { name: String(d.name || '').trim() || String(d.email).trim().toLowerCase(), email: String(d.email || '').trim().toLowerCase(), id: '' };
  if (extra) return { name: extra.name, email: '', id: extra.id };
  return { error: 'motorista não encontrado: ' + v };
}

/**
 * Linha(s) originais do pendente: mesma "ID do envio" (sem ela: a linha gravada), mesma hora, mesmo
 * "Registrado por" e o nome digitado ainda no lado sem e-mail. → { sheet, headers, isVid, rows:[{row, side, values}] } | { error }.
 */
function swapLocateSourceRows_(ss, r) {
  const isVid = r.source === 'vidSwap';
  const sh = isVid ? getVidSwapSheet_(ss, false) : getDiskHandoverSheet_(ss, false);
  const tabName = isVid ? CONFIG.vidSwapSheet : CONFIG.diskHandoverSheet;
  if (!sh || sh.getLastRow() < 2) return { error: 'a aba "' + tabName + '" está vazia ou não existe — nada foi alterado' };
  const H = isVid ? VID_SWAP_HEADERS_ : DISK_HANDOVER_HEADERS_;
  const ci = function (h) { return H.indexOf(h); };
  const vals = sh.getRange(2, 1, sh.getLastRow() - 1, H.length).getValues();
  const typedK = swapNameKey_(r.typed);
  const at = r.swapAt ? r.swapAt.getTime() : 0;
  const rows = [];
  vals.forEach(function (v, i) {
    const row = i + 2;
    const sidOk = r.sid ? String(v[ci('ID do envio')] || '').trim() === r.sid : (r.firstRow && row >= r.firstRow && row <= r.firstRow + 1);
    if (!sidOk) return;
    const ts = v[0] instanceof Date ? v[0].getTime() : 0;
    if (at && ts && Math.abs(ts - at) > 5000) return;
    if (String(v[ci('Registrado por')] || '').trim().toLowerCase() !== r.byEmail) return;
    let side = '';
    if (swapNameKey_(v[ci('Quem entregou')]) === typedK && !String(v[ci('E-mail (entregou)')] || '').trim()) side = 'giver';
    else if (swapNameKey_(v[ci('Quem recebeu')]) === typedK && !String(v[ci('E-mail (recebeu)')] || '').trim()) side = 'taker';
    if (side) rows.push({ row: row, side: side, values: v });
  });
  if (!rows.length) return { error: 'não achei a linha original em "' + tabName + '" (apagada ou editada à mão?) — nada foi alterado' };
  return { sheet: sh, headers: H, isVid: isVid, rows: rows };
}

function swapMarkReview_(src, text) {
  src.rows.forEach(function (x) {
    swapWriteExtraCols_(src.sheet, x.row, 1, src.headers, src.isVid ? VID_SWAP_EXTRA_HEADERS_ : DISK_HANDOVER_EXTRA_HEADERS_,
      { 'Revisão (Swap Others)': accessReqCell_(text) });
  });
  return src.rows.length;
}

/**
 * Troca de disco com alguém de fora: a SSD Tracking só tem as linhas de quem registrou (o de fora não tinha
 * e-mail). Trocou por um motorista → corrige "Outro motorista" nessas linhas e cria as do motorista (Pegou /
 * Passou), com a MESMA hora — a máquina de estados (readDiskLedger_) ordena por hora, então o disco fica
 * com quem é de verdade. Só mexe se achar exatamente 1 linha por disco (hora ±5s + quem registrou + status +
 * nome digitado + sem e-mail); senão não toca em nada e devolve o motivo.
 */
function swapFixDiskLedger_(ss, src, r, target) {
  const cell = accessReqCell_;
  const H = DISK_HANDOVER_HEADERS_;
  const v = src.values;
  const at = v[0] instanceof Date ? v[0].getTime() : 0;
  const by = String(v[H.indexOf('Registrado por')] || '').trim().toLowerCase();
  const codes = String(v[H.indexOf('Discos')] || '').split(/\s+/).map(diskNorm_).filter(Boolean);
  const otherWasTaker = src.side === 'taker';             // quem registrou ENTREGOU pro de fora
  const wantSt = otherWasTaker ? 'give' : 'take';
  const mirrorSt = otherWasTaker ? 'take' : 'give';
  const byName = String(v[H.indexOf(otherWasTaker ? 'Quem entregou' : 'Quem recebeu')] || '').trim();
  if (!at || !by || !codes.length) return { fixed: false, reason: 'SSD Tracking não corrigida: a linha da troca não tem hora/quem registrou/discos — confira à mão' };
  const led = getDiskLedgerSheet_(ss, false);
  if (!led || led.getLastRow() < 2) return { fixed: false, reason: 'SSD Tracking não corrigida: aba vazia — confira à mão' };
  const vals = led.getRange(2, 1, led.getLastRow() - 1, 10).getValues();
  const typedK = swapNameKey_(r.typed);
  const hits = {}, mirrors = {};
  vals.forEach(function (x, i) {
    const ts = x[0] instanceof Date ? x[0].getTime() : 0;
    if (!ts || Math.abs(ts - at) > 5000) return;
    const code = diskNorm_(x[5]);
    if (codes.indexOf(code) < 0) return;
    const em = String(x[1] || '').trim().toLowerCase();
    const st = diskStatusCode_(x[6]);
    if (target.email && em === target.email && st === mirrorSt) { mirrors[code] = true; return; }
    if (em !== by || st !== wantSt) return;
    if (String(x[7] || '').trim() || swapNameKey_(x[8]) !== typedK) return;
    (hits[code] = hits[code] || []).push({ row: i + 2, values: x });
  });
  const bad = codes.filter(function (c) { return !hits[c] || hits[c].length !== 1; });
  if (bad.length) {
    return { fixed: false, reason: 'SSD Tracking NÃO corrigida: não achei exatamente 1 linha de ' + bad.join(', ') + ' — confira à mão' };
  }
  codes.forEach(function (c) {
    const h = hits[c][0];
    led.getRange(h.row, 8).setValue(cell(target.email));
    led.getRange(h.row, 9).setValue(cell(target.name));
  });
  let added = 0;
  if (target.email) {
    const add = codes.filter(function (c) { return !mirrors[c]; }).map(function (c) {
      const x = hits[c][0].values;
      return [x[0], cell(target.email), cell(target.name), cell(x[3]), '', cell(c), cell(DISK_STATUS_LABELS_[mirrorSt]),
              cell(by), cell(String(x[2] || '').trim() || byName), cell(x[9])];
    });
    // appendRow é atômico: o formulário semanal/outra troca gravando ao mesmo tempo não sobrescreve a linha
    add.forEach(function (row) { led.appendRow(row); });
    added = add.length;
  }
  try { CacheService.getScriptCache().removeAll([by, target.email].filter(Boolean).map(function (e) { return 'checkin_ssds_' + e; })); } catch (e) {}
  Logger.log('[Swaps] SSD Tracking: ' + codes.length + ' linha(s) corrigida(s), ' + added + ' nova(s) (' + r.id + ')');
  return { fixed: true, rows: codes.length, added: added };
}

// ================================================================
// v6.06: check-ins de TESTE — ficam na planilha, mas o portal ignora
// ================================================================
/**
 * O Lucas decidiu (03/12/2026) NÃO apagar os check-ins de teste da América do Norte (01–02/12).
 * Eles continuam na "Driver Daily Check-in", mas saem de TUDO que é leitura: relatórios, dashboard,
 * histórico do app, perfil, folha, payroll, mapa. Gravação (check-in/checkout) não usa isto.
 * Identificação pelo carimbo da coluna A (segundo exato), sem nome nem e-mail no código.
 * Pra marcar outro teste sem mexer no código: Script Property TEST_CHECKIN_TS = carimbos ISO
 * separados por vírgula (ex.: 2026-12-02T22:15:43Z).
 */
const TEST_CHECKIN_TS_ = [
  '2026-12-01T17:31:03Z',   // 01/12 12:31 NY
  '2026-12-01T18:02:19Z',   // 01/12 13:02 NY
  '2026-12-02T19:59:39Z',   // 02/12 14:59 NY
  '2026-12-02T22:15:43Z',   // 02/12 17:15 NY
];
let testCheckinSecs_ = null;

/** true se o carimbo (Date ou texto) é de um check-in de teste. Compara pelo segundo. */
function isTestCheckinTs_(v) {
  if (!testCheckinSecs_) {
    testCheckinSecs_ = {};
    let extra = '';
    try { extra = String(PropertiesService.getScriptProperties().getProperty('TEST_CHECKIN_TS') || ''); } catch (e) {}
    TEST_CHECKIN_TS_.concat(extra.split(/[,;\s]+/)).forEach(function (s) {
      if (!s) return;
      const t = new Date(s).getTime();
      if (!isNaN(t)) testCheckinSecs_[Math.floor(t / 1000)] = true;
    });
  }
  if (v === null || v === undefined || v === '') return false;
  const t = (v instanceof Date ? v : new Date(v)).getTime();
  return !isNaN(t) && testCheckinSecs_[Math.floor(t / 1000)] === true;
}

// ================================================================
// v6.02: LIMPEZA — check-ins de TESTE da América do Norte (pedido de 2026-12-02)
// ================================================================
/**
 * Tudo que os motoristas dos EUA/Canadá registraram na aba "Driver Daily Check-in" até
 * NA_TEST_PURGE_BEFORE_ foi teste.
 * ⛔ 03/12/2026: o Lucas decidiu NÃO apagar — os testes ficam e o portal ignora (isTestCheckinTs_, v6.06).
 *    Não rodar o purge sem ele pedir de novo. Rodar NO EDITOR, nesta ordem:
 *   1) previewNaTestCheckins() — só LISTA o que vai sair (Registros de execução). Não mexe em nada.
 *   2) purgeNaTestCheckins()   — copia as linhas pra aba NA_TEST_PURGE_BACKUP_ e tira elas da
 *                                Driver Daily Check-in. A cópia fica: dá pra devolver se precisar.
 * Linha NA = país da linha (col E) é EUA/Canadá, OU a col E está vazia e o e-mail (col D) é de
 * motorista EUA/Canadá na RH. Linha com país da LATAM nunca sai (mesmo de quem foi pra NA depois).
 * Check-in a partir de NA_TEST_PURGE_BEFORE_ (operação de verdade) não é tocado.
 * Melhor rodar fora do horário de checkout da LATAM (ex.: de manhã): o checkout grava na linha
 * achada por número, e apagar linhas no meio do caminho mudaria esse número.
 */
// v6.05: era 03/12 00:00 NY, mas um checkout de verdade (sem check-in) entrou às 19h22 NY de 02/12.
// Agora corta logo depois do último teste (02/12 17h15 NY) — nada da operação real sai.
const NA_TEST_PURGE_BEFORE_ = new Date('2026-12-02T22:16:00Z');   // 02/12/2026 17:16 em Nova York
const NA_TEST_PURGE_BACKUP_ = 'Check-ins NA (teste) apagados';

function naTestCheckinRows_() {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = ss.getSheetByName(CONFIG.checkinSheet);
  const out = { ss: ss, sheet: sheet, header: [], rows: [] };
  if (!sheet || sheet.getLastRow() < 2) return out;
  const naEmails = {};
  try {
    const hr = getHrValues_();
    const h = hr[0] || [];
    const iE = h.indexOf('Corporate E-mail'), iC = h.indexOf('Country');
    if (iE >= 0 && iC >= 0) {
      for (let i = 1; i < hr.length; i++) {
        const em = String(hr[i][iE] || '').trim().toLowerCase();
        if (em && isNaCountry_(hr[i][iC])) naEmails[em] = 1;
      }
    }
  } catch (err) {
    Logger.log('[NA purge] RH indisponível — só o país da linha vale: ' + err);
  }
  const values = sheet.getRange(1, 1, sheet.getLastRow(), sheet.getLastColumn()).getValues();
  out.header = values[0];
  const limit = NA_TEST_PURGE_BEFORE_.getTime();
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (!(r[0] instanceof Date) || r[0].getTime() >= limit) continue;
    const em = String(r[3] || '').trim().toLowerCase();
    const c = String(r[4] || '').trim();
    if (!(isNaCountry_(c) || (!c && naEmails[em]))) continue;
    out.rows.push({ rowNum: i + 1, values: r, ts: r[0], email: em, name: String(r[2] || ''), country: c });
  }
  return out;
}

function naTestCheckinsSummary_(rows, tz) {
  const by = {};
  rows.forEach(function(x) {
    const k = x.email || x.name;
    const b = by[k] || (by[k] = { name: x.name, email: x.email, country: x.country, n: 0, first: x.ts, last: x.ts });
    b.n++;
    if (x.ts < b.first) b.first = x.ts;
    if (x.ts > b.last) b.last = x.ts;
  });
  return Object.keys(by).map(function(k) {
    const b = by[k];
    return b.n + '× ' + (b.name || '?') + ' <' + b.email + '> ' + b.country + ' · ' +
      Utilities.formatDate(b.first, tz, 'dd/MM HH:mm') + ' → ' + Utilities.formatDate(b.last, tz, 'dd/MM HH:mm');
  });
}

/** PASSO 1 — só lista. */
function previewNaTestCheckins() {
  const x = naTestCheckinRows_();
  const tz = x.ss.getSpreadsheetTimeZone() || 'America/Sao_Paulo';
  Logger.log('[NA purge] PRÉVIA — ' + x.rows.length + ' linha(s) de teste da América do Norte antes de ' +
    Utilities.formatDate(NA_TEST_PURGE_BEFORE_, tz, 'dd/MM/yyyy HH:mm') + ' (' + tz + '). Nada foi apagado.');
  naTestCheckinsSummary_(x.rows, tz).forEach(function(l) { Logger.log('  ' + l); });
  x.rows.slice(0, 300).forEach(function(r) {
    Logger.log('  linha ' + r.rowNum + ' · ' + Utilities.formatDate(r.ts, tz, 'dd/MM/yyyy HH:mm') + ' · ' + r.name + ' · ' + r.country +
      ' · mapear=' + (r.values[32] || '') + (r.values[20] instanceof Date ? ' · checkout ' + Utilities.formatDate(r.values[20], tz, 'dd/MM HH:mm') : ''));
  });
  if (x.rows.length > 300) Logger.log('  … e mais ' + (x.rows.length - 300));
  Logger.log('[NA purge] Pra apagar de verdade: rode purgeNaTestCheckins().');
  return { count: x.rows.length };
}

/** PASSO 2 — copia pra aba de backup e apaga da Driver Daily Check-in. */
function purgeNaTestCheckins() {
  const x = naTestCheckinRows_();
  const tz = x.ss.getSpreadsheetTimeZone() || 'America/Sao_Paulo';
  if (!x.rows.length) { Logger.log('[NA purge] nada pra apagar.'); return { deleted: 0 }; }

  // 1) Backup (mesmas colunas + quando apagou + linha original).
  let bk = x.ss.getSheetByName(NA_TEST_PURGE_BACKUP_);
  const width = x.header.length + 2;
  if (!bk) {
    bk = x.ss.insertSheet(NA_TEST_PURGE_BACKUP_);
    bk.getRange(1, 1, 1, width).setValues([x.header.concat(['Apagada em', 'Linha original'])]).setFontWeight('bold');
    bk.setFrozenRows(1);
  }
  const now = new Date();
  bk.getRange(bk.getLastRow() + 1, 1, x.rows.length, width)
    .setValues(x.rows.map(function(r) { return r.values.concat([now, r.rowNum]); }));
  SpreadsheetApp.flush();

  // 2) Apaga de baixo pra cima, em blocos de linhas seguidas. Antes de cada bloco confere
  //    que a linha ainda é a mesma (hora + e-mail) — se a aba mexeu, para sem apagar errado.
  const nums = x.rows.map(function(r) { return r.rowNum; }).sort(function(a, b) { return b - a; });
  const byNum = {};
  x.rows.forEach(function(r) { byNum[r.rowNum] = r; });
  let deleted = 0;
  let i = 0;
  while (i < nums.length) {
    let start = nums[i], count = 1;
    while (i + count < nums.length && nums[i + count] === start - 1) { start--; count++; }
    const check = x.sheet.getRange(start, 1, count, 4).getValues();
    const same = check.every(function(v, k) {
      const r = byNum[start + k];
      return r && v[0] instanceof Date && v[0].getTime() === r.ts.getTime() && String(v[3] || '').trim().toLowerCase() === r.email;
    });
    if (!same) {
      Logger.log('[NA purge] ⚠ a aba mudou durante a limpeza (linha ' + start + ') — parei. Apagadas: ' + deleted +
        '. Rode purgeNaTestCheckins() de novo (o backup pode repetir linhas já copiadas).');
      return { deleted: deleted, stopped: true };
    }
    x.sheet.deleteRows(start, count);
    deleted += count;
    i += count;
  }
  Logger.log('[NA purge] ✓ ' + deleted + ' check-in(s) de teste da América do Norte apagados da "' + CONFIG.checkinSheet +
    '". Cópia na aba "' + NA_TEST_PURGE_BACKUP_ + '".');
  naTestCheckinsSummary_(x.rows, tz).forEach(function(l) { Logger.log('  ' + l); });
  return { deleted: deleted };
}

function uploadAssetPhotoToDrive_(photo, safeDriverName, timestamp, label, folder) {
  const mime = photo.mimeType || 'image/jpeg';
  const ext = (mime.split('/')[1] || 'jpg').replace('jpeg', 'jpg');
  const filename = safeDriverName + '_' + timestamp + '_' + label + '.' + ext;
  const blob = Utilities.newBlob(Utilities.base64Decode(photo.base64), mime, filename);
  const file = folder.createFile(blob);
  return 'https://drive.google.com/open?id=' + file.getId();
}

function getAssetsPhotoFolder_() {
  // Se CONFIG.assetsPhotoFolderId estiver setado, usa ele
  if (CONFIG.assetsPhotoFolderId) {
    try {
      return DriveApp.getFolderById(CONFIG.assetsPhotoFolderId);
    } catch (e) {
      Logger.log('[getAssetsPhotoFolder_] folder ID inválido, fallback pro parent. Erro: ' + e);
    }
  }
  // Senão usa pasta pai da spreadsheet (próximo do Forms original)
  try {
    const ssFile = DriveApp.getFileById(CONFIG.spreadsheetId);
    const parents = ssFile.getParents();
    if (parents.hasNext()) return parents.next();
  } catch (e) {
    Logger.log('[getAssetsPhotoFolder_] não achou parent: ' + e);
  }
  return DriveApp.getRootFolder();
}

/**
 * Lê todas as multas de um driver pela coluna "Driver Responsible" da
 * aba Fines LATAM. Match é por nome normalizado (lowercase, sem acentos).
 *
 * Retorna array de:
 *   { month, country, plate, code, localAmount, usdAmount, issueDate,
 *     receivedDate, location, responsibleOfPayment, status, reason,
 *     paymentDate, totalDeduction, copyLink }
 *
 * Estrutura da aba:
 *   Col 0: Month       Col 7: Issue Date       Col 14: Comment
 *   Col 1: Country     Col 8: Received Date    Col 15: Fine Copy Link
 *   Col 2: Car Plate   Col 9: Issue Location   Col 18: Total Deduction
 *   Col 3: Fine Code   Col 10: Resp. Payment   Col 19: Driver Responsible
 *   Col 4: Local Amt   Col 11: Status
 *   Col 6: USD Amount  Col 12: Fine Reason
 *                      Col 13: Payment Date
 */
function getDriverFines_(driverName) {
  if (!driverName) return [];
  const ss = masterSs_();   // v5.99
  const sheet = getSheetWithFallback_(ss, CONFIG.finesSheet, ['Fines LATAM', 'Fines']);
  if (!sheet || sheet.getLastRow() < 2) return [];

  const data = sheet.getDataRange().getValues();
  const targetKey = nameKey_(driverName);
  if (!targetKey) return [];

  const fines = [];
  for (let i = 1; i < data.length; i++) {
    const responsible = data[i][19];
    if (!responsible) continue;
    const respKey = nameKey_(String(responsible));
    if (!respKey) continue;

    // Match exato OU substring (pra cobrir nomes parciais tipo "João Silva" vs "João da Silva")
    const isMatch = respKey === targetKey ||
      respKey.includes(targetKey) ||
      targetKey.includes(respKey);
    if (!isMatch) continue;

    const issueDate = data[i][7];
    const receivedDate = data[i][8];
    const paymentDate = data[i][13];

    fines.push({
      month: data[i][0] ? String(data[i][0]) : '',
      country: data[i][1] || '',
      plate: data[i][2] || '',
      code: data[i][3] || '',
      localAmount: safeNumber(data[i][4]),
      usdAmount: safeNumber(data[i][6]),
      issueDate: (issueDate instanceof Date) ? issueDate.toISOString() : null,
      receivedDate: (receivedDate instanceof Date) ? receivedDate.toISOString() : null,
      location: data[i][9] || '',
      responsibleOfPayment: data[i][10] || '',
      status: data[i][11] || '',
      reason: data[i][12] || '',
      paymentDate: (paymentDate instanceof Date) ? paymentDate.toISOString() : null,
      comment: data[i][14] || '',
      copyLink: data[i][15] || '',
      totalDeduction: safeNumber(data[i][18]),
    });
  }

  // Ordena por issue date desc (mais recente primeiro)
  fines.sort((a, b) => {
    if (!a.issueDate) return 1;
    if (!b.issueDate) return -1;
    return b.issueDate.localeCompare(a.issueDate);
  });

  return fines;
}


// ================================================================
// v5.15: MONTHLY BUSINESS REVIEW — dados consolidados pro PPTX
// ================================================================

/**
 * Retorna TODOS os dados pra montar o Monthly Business Review (PPTX) em uma chamada.
 *
 * @param {number} month - 1-12
 * @param {number} year - ex: 2026
 * @returns {Object} {
 *   month, year, monthName,
 *   tkmReport: [{ country, ctsGoal, achievementPct, tkmDone, kmDriven, efficiency, baselinePct, qcScore }, ...],
 *   tkmReportSum: { ... totals ... },
 *   topDrivers: [{ name, country, email, tkm, km, efficiency, baseline, qcScore, mappingDays }, ...] (top 10 by baseline%),
 *   vidManagement: [{ country, fleet, baseline, activeVids, halfActive, notActive, floatingCars, avgTkmPerDay, avgKmPerDay, avgEfficiency, avgQcScore, fleetBaselinePct }, ...],
 *   vidManagementTotals: { fleet, activeVids, halfActive, notActive, floatingCars, avgTkmPerDay, avgKmPerDay, avgEfficiency, avgQcScore, fleetBaselinePct },
 *   idleness: [{ country, personal, disks, mech, tech, weather }, ...],
 *   idlenessTotals: { personal, disks, mech, tech, weather }
 * }
 *
 * Note: o relatório do mês selecionado precisa **estar visível** na VID Monthly CALENDAR
 * (ela só tem o mês corrente). Se o mês solicitado não bater com o mês corrente da aba,
 * retorna o que está disponível.
 */
function getMonthlyReportData_(month, year) {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);

  const monthNames = ['January', 'February', 'March', 'April', 'May', 'June',
                      'July', 'August', 'September', 'October', 'November', 'December'];
  const monthName = monthNames[month - 1] || ('Month ' + month);

  // ---- 1) TKM Report (slide 4) — aba "TKM Monthly Drivers Report" ----
  // Cabeçalho linha 10, dados 11-16 (6 países), SUM linha 17. Lido POR NOME de
  // cabeçalho (a aba ganhou colunas Swarm/Churn no meio — a leitura por posição
  // fixa antiga pegava as colunas erradas).
  const tkmReport = [];
  let tkmReportSum = null;
  try {
    const tkmSheet = ss.getSheetByName('TKM Monthly Drivers Report');
    if (tkmSheet && tkmSheet.getLastRow() >= 17) {
      const lastCol = tkmSheet.getLastColumn();
      const head = tkmSheet.getRange(10, 1, 1, lastCol).getValues()[0];
      const ix = {
        country: findHeader_(head, ['country']),
        ctsGoal: findHeader_(head, ['cts goal (target)', 'cts goal']),
        achievement: findHeader_(head, ['cts goal achievement %', 'cts goal achievement', 'achievement']),
        tkm: findHeader_(head, ['tkm (done by drivers)', 'tkm done', 'tkm']),
        km: findHeader_(head, ['km driven', 'km']),
        eff: findHeader_(head, ['overall efficiency', 'efficiency', 'eff']),
        baseline: findHeader_(head, ['% overall baseline', 'overall baseline', 'baseline']),
        qc: findHeader_(head, ['qc score', 'qc']),
      };
      const data = tkmSheet.getRange(11, 1, 7, lastCol).getValues();  // 6 países + SUM
      for (let i = 0; i < data.length; i++) {
        const row = data[i];
        const country = ix.country >= 0 ? String(row[ix.country] || '').trim() : '';
        if (!country) continue;
        const obj = {
          country: country,
          ctsGoal: safeNumber(row[ix.ctsGoal]),
          achievementPct: safeNumber(row[ix.achievement]),
          tkmDone: safeNumber(row[ix.tkm]),
          kmDriven: safeNumber(row[ix.km]),
          efficiency: safeNumber(row[ix.eff]),
          baselinePct: safeNumber(row[ix.baseline]),
          qcScore: safeNumber(row[ix.qc]),
        };
        if (country.toUpperCase() === 'SUM') {
          tkmReportSum = obj;
        } else {
          tkmReport.push(obj);
        }
      }
    }
  } catch (e) {
    Logger.log('Erro lendo TKM Report: ' + e);
  }

  // ---- 2) Top 10 Best Drivers (slide 5) — mesma aba, cabeçalho linha 20, dados 21+ ----
  // Lido por nome de cabeçalho. Ordenado por Baseline% desc.
  const allDrivers = [];
  try {
    const tkmSheet = ss.getSheetByName('TKM Monthly Drivers Report');
    if (tkmSheet) {
      const lastRow = tkmSheet.getLastRow();
      const lastCol = tkmSheet.getLastColumn();
      if (lastRow >= 21) {
        const head = tkmSheet.getRange(20, 1, 1, lastCol).getValues()[0];
        const ix = {
          name: findHeader_(head, ['driver name', 'name']),
          country: findHeader_(head, ['country']),
          email: findHeader_(head, ['corporate e-mail', 'corporate email', 'email', 'e-mail']),
          tkm: findHeader_(head, ['tkm sum', 'tkm']),
          km: findHeader_(head, ['km driven', 'km']),
          eff: findHeader_(head, ['efficiency', 'eff']),
          baseline: findHeader_(head, ['baseline%', 'baseline %', 'baseline']),
          qc: findHeader_(head, ['qc score', 'qc']),
          mappingDays: findHeader_(head, ['mapping days', 'mapping']),
        };
        const data = tkmSheet.getRange(21, 1, lastRow - 20, lastCol).getValues();
        for (let i = 0; i < data.length; i++) {
          const row = data[i];
          const name = ix.name >= 0 ? String(row[ix.name] || '').trim() : '';
          const email = ix.email >= 0 ? String(row[ix.email] || '').trim() : '';
          if (!name || !email) continue;  // sem nome ou email
          allDrivers.push({
            name: name,
            country: ix.country >= 0 ? String(row[ix.country] || '').trim() : '',
            email: email,
            tkm: safeNumber(row[ix.tkm]),
            km: safeNumber(row[ix.km]),
            efficiency: safeNumber(row[ix.eff]),
            baseline: safeNumber(row[ix.baseline]),
            qcScore: safeNumber(row[ix.qc]),
            mappingDays: safeNumber(row[ix.mappingDays]),
          });
        }
      }
    }
  } catch (e) {
    Logger.log('Erro lendo Top Drivers: ' + e);
  }

  // v5.81: números da CTS (espelho) no mês PEDIDO — a aba só reflete o mês
  // que estiver selecionado nela. Meta da Targets, TKM/KM/dias do KMS, QC da
  // aba QC. Baseline% (TKM / baseline do país) e o resto continuam da aba.
  try {
    applyMirrorToMbr_(month, year, tkmReport, tkmReportSum, allDrivers);
  } catch (e) { Logger.log('[CTS Mirror] MBR: overlay falhou, ficando com a aba: ' + e); }

  // Ordena por baseline% desc e pega top 10
  allDrivers.sort((a, b) => (b.baseline || 0) - (a.baseline || 0));
  const topDrivers = allDrivers.slice(0, 10);

  // ---- 3) VID Management (slide 6) + Idleness (slide 7) — aba "VID Monthly CALENDAR" ----
  // Headers linha 3 (idx 2): Country | Fleet | Baseline | Active VIDs | Half Active | Not Active |
  //   Floating Cars | Avg TKM/Day | Avg KM/Day | Avg Efficiency | Avg QC | Fleet Baseline% |
  //   Personal | Disks | Mech | Tech | Weather
  // Dados linha 4-9 (6 países)
  const vidManagement = [];
  let vidManagementTotals = null;
  const idleness = [];
  let idlenessTotals = null;

  try {
    const vidSheet = getSheetWithFallback_(ss, CONFIG.vidCalendarSheet, ['VID CALENDAR', 'VID Calendar']);
    if (vidSheet && vidSheet.getLastRow() >= 9) {
      // 6 países (linhas 4-9) + 1 linha SUM se tiver (linha 10?)
      const lastRowToRead = Math.min(vidSheet.getLastRow(), 11);
      const data = vidSheet.getRange(4, 1, lastRowToRead - 3, 17).getValues();

      for (let i = 0; i < data.length; i++) {
        const row = data[i];
        const countryRaw = row[0];
        // Linha vazia ou linha de "totals" sem country
        if (!countryRaw && i < 6) continue;

        const country = countryRaw ? String(countryRaw).trim() : '';
        const isTotalRow = !country || country.toUpperCase() === 'SUM' || country.toUpperCase() === 'TOTAL';

        const vidObj = {
          country: country,
          fleet: safeNumber(row[1]),
          baseline: safeNumber(row[2]),
          activeVids: safeNumber(row[3]),
          halfActive: safeNumber(row[4]),
          notActive: safeNumber(row[5]),
          floatingCars: safeNumber(row[6]),
          avgTkmPerDay: safeNumber(row[7]),
          avgKmPerDay: safeNumber(row[8]),
          avgEfficiency: safeNumber(row[9]),
          avgQcScore: safeNumber(row[10]),
          fleetBaselinePct: safeNumber(row[11]),
        };

        const idleObj = {
          country: country,
          personal: safeNumber(row[12]),
          disks: safeNumber(row[13]),
          mech: safeNumber(row[14]),
          tech: safeNumber(row[15]),
          weather: safeNumber(row[16]),
        };

        if (isTotalRow) {
          vidManagementTotals = vidObj;
          idlenessTotals = idleObj;
        } else {
          vidManagement.push(vidObj);
          idleness.push(idleObj);
        }
      }

      // Se a planilha não tem linha SUM, calcula manualmente
      if (!vidManagementTotals && vidManagement.length > 0) {
        vidManagementTotals = computeVidManagementTotals_(vidManagement);
      }
      if (!idlenessTotals && idleness.length > 0) {
        idlenessTotals = computeIdlenessTotals_(idleness);
      }
    }
  } catch (e) {
    Logger.log('Erro lendo VID Calendar: ' + e);
  }

  // v5.81: dias parados por país do mês pedido, da CTS (espelho)
  try {
    applyMirrorIdlenessToMbr_(month, year, idleness, idlenessTotals);
  } catch (e) { Logger.log('[CTS Mirror] MBR idleness: overlay falhou: ' + e); }

  return {
    month: month,
    year: year,
    monthName: monthName,
    ctsSource: _rawCtsSourceUsed,   // v5.81
    tkmReport: tkmReport,
    tkmReportSum: tkmReportSum,
    topDrivers: topDrivers,
    vidManagement: vidManagement,
    vidManagementTotals: vidManagementTotals,
    idleness: idleness,
    idlenessTotals: idlenessTotals,
  };
}


/**
 * v5.81: MBR com números da CTS no mês pedido. Mexe nos objetos no lugar.
 * País sem linha na CTS no mês → fica como veio da aba.
 */
function applyMirrorToMbr_(month, year, tkmReport, tkmReportSum, allDrivers) {
  const mk = month + '.' + year;
  const idx = buildRawCtsIndex_();
  const targets = getMirrorCtsTargets_();

  // Σ por país + QC (aceitas/rejeitadas) por país
  const byC = {};
  for (const em in idx) {
    const md = idx[em][mk];
    if (!md) continue;
    const k = normCountry_(clientCountryName_(md.country));
    const c = byC[k] || (byC[k] = { tkm: 0, km: 0, acc: 0, rej: 0 });
    c.tkm += md.tkm;
    c.km += md.km;
    const q = getMirrorQc_()[mk + '|' + em];
    if (q) { c.acc += q.acc; c.rej += q.rej; }
  }

  const apply = function (o, live, goal) {
    if (goal) o.ctsGoal = goal;
    if (live) {
      o.tkmDone = live.tkm;
      o.kmDriven = live.km;
      o.efficiency = live.km > 0 ? live.tkm / live.km : 0;
      if (live.acc + live.rej > 0) o.qcScore = live.acc / (live.acc + live.rej);
    }
    if (goal || live) o.achievementPct = o.ctsGoal > 0 ? o.tkmDone / o.ctsGoal : 0;
  };
  const tot = { tkm: 0, km: 0, acc: 0, rej: 0 };
  let goalTot = 0, any = false;
  tkmReport.forEach(function (o) {
    const k = normCountry_(clientCountryName_(o.country));
    // CTS vence: país sem linha no KMS do mês = 0 feito (não o número velho da aba)
    const live = byC[k] || (_rawCtsSourceUsed === 'mirror' ? { tkm: 0, km: 0, acc: 0, rej: 0 } : null);
    const tg = targets[mk + '|' + k];
    apply(o, live, tg ? tg.overall : 0);
    if (live || tg) any = true;
    goalTot += o.ctsGoal || 0;
    tot.tkm += o.tkmDone || 0;
    tot.km += o.kmDriven || 0;
    if (live) { tot.acc += live.acc; tot.rej += live.rej; }
  });
  if (tkmReportSum && any) apply(tkmReportSum, tot, goalTot);

  // Motoristas: TKM/KM/eficiência/dias/QC do mês; baseline% reescalado
  // mantendo o baseline absoluto que a aba usou (tkm / baseline% antigo).
  allDrivers.forEach(function (d) {
    const md = idx[String(d.email).trim().toLowerCase()];
    const cur = md && md[mk];
    if (!cur) return;
    const baseAbs = d.baseline > 0 && d.tkm > 0 ? d.tkm / d.baseline : 0;
    d.tkm = cur.tkm;
    d.km = cur.km;
    d.efficiency = cur.km > 0 ? cur.tkm / cur.km : 0;
    d.mappingDays = cur.mappingDays;
    if (baseAbs > 0) d.baseline = cur.tkm / baseAbs;
    const qc = getMirrorQcScore_(d.email, mk);
    if (qc !== null) d.qcScore = qc;
  });
}

/** v5.81: dias parados por país (Personal/Disks/Mech/Tech/Weather) do mês, da CTS. */
function applyMirrorIdlenessToMbr_(month, year, idleness, idlenessTotals) {
  const mk = month + '.' + year;
  const idx = buildRawCtsIndex_();
  const byC = {};
  for (const em in idx) {
    const md = idx[em][mk];
    if (!md) continue;
    const k = normCountry_(clientCountryName_(md.country));
    const c = byC[k] || (byC[k] = { personal: 0, disks: 0, mech: 0, tech: 0, weather: 0 });
    c.personal += md.idleDays.Personal || 0;
    c.disks += md.idleDays.Disks || 0;
    c.mech += md.idleDays['Mech.'] || 0;
    c.tech += md.idleDays['Tech.'] || 0;
    c.weather += md.idleDays.Weather || 0;
  }
  if (!Object.keys(byC).length) return;
  const F = ['personal', 'disks', 'mech', 'tech', 'weather'];
  const tot = { personal: 0, disks: 0, mech: 0, tech: 0, weather: 0 };
  idleness.forEach(function (o) {
    const c = byC[normCountry_(clientCountryName_(o.country))];
    F.forEach(function (f) { if (c) o[f] = c[f]; tot[f] += o[f] || 0; });
  });
  if (idlenessTotals) F.forEach(function (f) { idlenessTotals[f] = tot[f]; });
}

// ================================================================
// v5.43: TKM Monthly Report — export PDF (dashboard)
// Lê a aba "TKM Monthly Drivers Report":
//   - bloco de país (cabeçalho linha 10, dados 11-16, SUM 17) → big numbers
//   - bloco de motoristas (cabeçalho linha 20, dados 21+)
// O mês/ano é dirigido pelos seletores B9 (mês) e D9 (ano) da aba. Pra exportar
// um mês específico a gente grava B9/D9, força recalc (flush) e DEPOIS restaura
// os valores originais. Serializado por LockService pra dois exports simultâneos
// não brigarem pela mesma célula. Colunas lidas POR NOME do cabeçalho (não por
// posição fixa) — a aba já foi reestruturada uma vez e quebrou o MBR.
// ================================================================

var TKM_REPORT_SHEET_ = 'TKM Monthly Drivers Report';

// Active Cars (v5.49): um carro conta como "ativo" se mapeou MAIS de 10 dias no mês
// (engloba Active + Half Active da terminologia da planilha — "carros que efetivamente
// mapearam por mais de 10 dias"). Contado por VID distinto direto da RAW CTS (sempre
// fresco), em vez do "Fleet Active %" da aba (que é percentual e desatualiza).
var ACTIVE_CAR_MIN_MAPPING_DAYS_ = 10;

/**
 * Conta carros ativos por país no mês: VIDs distintos da RAW CTS com MAIS de
 * ACTIVE_CAR_MIN_MAPPING_DAYS_ dias de mapeamento (status produtivo). Uma linha
 * por VID-dia; agrupa por vehicle_id, soma os dias de Mapping, e conta os que
 * passam do limite. Retorna { normCountry: count }. Fail-safe: {} se não ler.
 */
// v5.64: cache por-requisição (mesma ideia do _rawCtsCache). Sem isso, o
// endpoint batch releria a RAW CTS inteira uma vez por país.
let _activeCarsCache = {};
function getActiveCarCountByCountry_(monthKey) {
  if (_activeCarsCache[monthKey]) return _activeCarsCache[monthKey];
  const out = {};
  try {
    const data = getRawCtsValues_();   // v5.81: CTS Mirror, fallback RAW CTS DATA
    if (data.length < 2) return out;
    const h = data[0];
    const monthIdx = findHeader_(h, ['Month']);
    const vidIdx = findHeader_(h, ['VID', 'vehicle_id']);
    const countryIdx = findHeader_(h, ['country', 'country_code']);
    const statusIdx = findHeader_(h, ['Status', 'status']);
    const dateIdx = findHeader_(h, ['drive_date']);
    const tkmIdx = findHeader_(h, ['TKM']);
    const hoursIdx = findHeader_(h, ['Billable Hours', 'Billable CTS Hours']);
    if (monthIdx < 0 || vidIdx < 0) return out;
    const byVid = {}; // vid → { country, days, _dates }
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][monthIdx] || '') !== monthKey) continue;
      const vid = String(data[i][vidIdx] || '').trim();
      if (!vid) continue;
      if (!byVid[vid]) byVid[vid] = { country: countryIdx >= 0 ? String(data[i][countryIdx] || '').trim() : '', days: 0, _dates: {} };
      // v5.74: status vem com seta ('⬆Mapping') e pode haver 2 linhas por dia
      // (swarm + churn) — decide com isCtsMappingDay_ e conta o DIA uma vez só.
      const dk = dateIdx >= 0 ? String(data[i][dateIdx] || ('row-' + i)) : ('row-' + i);
      if (byVid[vid]._dates[dk]) continue;
      const mapped = isCtsMappingDay_(
        data[i][statusIdx],
        hoursIdx >= 0 ? data[i][hoursIdx] : 0,
        tkmIdx >= 0 ? data[i][tkmIdx] : 0
      );
      if (mapped) {
        byVid[vid]._dates[dk] = true;
        byVid[vid].days++;
      }
    }
    for (const v in byVid) {
      if (byVid[v].days > ACTIVE_CAR_MIN_MAPPING_DAYS_) {
        const k = normCountry_(byVid[v].country);
        if (k) out[k] = (out[k] || 0) + 1;
      }
    }
  } catch (e) { Logger.log('getActiveCarCountByCountry_ erro: ' + e); }
  _activeCarsCache[monthKey] = out;
  return out;
}

/**
 * Opções pros dropdowns do modal de export: meses/anos válidos (data-validation
 * dos seletores B9/D9) + lista de países do bloco de país. NÃO mexe na planilha.
 */
function getTkmReportOptions_() {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = ss.getSheetByName(TKM_REPORT_SHEET_);
  if (!sheet) return { success: false, error: 'aba "' + TKM_REPORT_SHEET_ + '" não encontrada' };

  const months = readValidationList_(sheet.getRange('B9'));
  const years = readValidationList_(sheet.getRange('D9'));

  // Países = coluna A do bloco de país (linhas 11-16), ignorando SUM/vazio
  const countries = [];
  const block = sheet.getRange(11, 1, 6, 1).getValues();
  for (let i = 0; i < block.length; i++) {
    const c = String(block[i][0] || '').trim();
    if (c && c.toUpperCase() !== 'SUM') countries.push(c);
  }

  return {
    success: true,
    months: months.length ? months.map(function (m) { return safeNumber(m); }).filter(Boolean) : [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12],
    years: years.length ? years.map(function (y) { return safeNumber(y); }).filter(Boolean) : [safeNumber(sheet.getRange('D9').getValue())],
    countries: countries,
    currentMonth: safeNumber(sheet.getRange('B9').getValue()),
    currentYear: safeNumber(sheet.getRange('D9').getValue()),
  };
}

/**
 * Lê os valores permitidos de uma data-validation (lista direta ou intervalo).
 * Retorna [] se não houver validação reconhecível.
 */
function readValidationList_(range) {
  try {
    const dv = range.getDataValidation();
    if (!dv) return [];
    const type = dv.getCriteriaType();
    const vals = dv.getCriteriaValues();
    if (type === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) {
      return (vals[0] || []).slice();
    }
    if (type === SpreadsheetApp.DataValidationCriteria.VALUE_IN_RANGE) {
      const r = vals[0];
      const flat = r.getValues().reduce(function (a, row) { return a.concat(row); }, []);
      return flat.filter(function (v) { return v !== '' && v !== null; });
    }
    return [];
  } catch (e) {
    Logger.log('readValidationList_ erro: ' + e);
    return [];
  }
}

/**
 * Gera os dados do TKM Monthly Report pro mês/ano/país pedidos.
 * Grava B9 (mês) e D9 (ano), força recalc, lê, e SEMPRE restaura os originais.
 * @param {number} month 1-12
 * @param {number} year  ex 2026
 * @param {string} country  nome do país, ou 'ALL'/'' pra todos
 */
function getTkmReport_(month, year, country) {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = ss.getSheetByName(TKM_REPORT_SHEET_);
  if (!sheet) return { success: false, error: 'aba "' + TKM_REPORT_SHEET_ + '" não encontrada' };

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
  } catch (e) {
    return { success: false, error: 'sistema ocupado gerando outro relatório, tenta de novo em instantes' };
  }

  const wantAll = !country || String(country).toUpperCase() === 'ALL' || String(country).trim() === '';
  const monthKey = String(month) + '.' + String(year); // formato da RAW CTS / getCurrentMonthKey_ (ex '6.2026')
  let prevMonth = null, prevYear = null, restored = false;

  try {
    const mCell = sheet.getRange('B9');
    const yCell = sheet.getRange('D9');
    prevMonth = mCell.getValue();
    prevYear = yCell.getValue();

    // Só escreve se mudou (evita recalc desnecessário)
    let changed = false;
    if (month && safeNumber(prevMonth) !== month) { mCell.setValue(month); changed = true; }
    if (year && safeNumber(prevYear) !== year) { yCell.setValue(year); changed = true; }
    if (changed) SpreadsheetApp.flush();

    // ============================================================
    // FONTES VIVAS (v5.48): a aba "TKM Monthly Drivers Report" é um rollup
    // que fica desatualizado (QC/VID/timestamps de update manuais). Em vez de
    // confiar 100% nela, recalcula o que dá direto da FONTE:
    //   • TKM done / Km Driven / Efficiency / Baseline% ← RAW CTS DATA (buildRawCtsIndex_)
    //   • CTS Goal (Target) / Baseline-alvo            ← CTS Goal Management (getCtsGoals)
    // FAIL-SAFE: se a fonte viva não tiver o dado (motorista/país/mês sem linha,
    // ou erro de leitura), MANTÉM o valor da aba — nunca fica pior que hoje.
    // FICAM da aba (não dá pra re-sourcear com segurança): QC Score e VID Active
    // SUM (por motorista) + "% Overall Baseline" do bloco de país.
    // ============================================================
    const goalsByCountry = {};   // normCountry → { ctsGoal, baseline } (do período pedido)
    const liveByCountry = {};    // normCountry → { tkm, km } (Σ da RAW CTS no mês)
    let ctsIndex = {};
    try {
      const goals = getCtsGoals();
      for (let i = 0; i < goals.length; i++) {
        const g = goals[i];
        if (!periodMatches_(g.period, month, year)) continue;
        goalsByCountry[normCountry_(g.country)] = { ctsGoal: g.ctsGoal, baseline: g.baseline };
      }
    } catch (e) { Logger.log('getTkmReport_: getCtsGoals falhou (fallback p/ aba): ' + e); }
    try {
      ctsIndex = buildRawCtsIndex_();
      for (const em in ctsIndex) {
        const md = ctsIndex[em][monthKey];
        if (!md) continue;
        const k = normCountry_(md.country);
        if (!k) continue;
        if (!liveByCountry[k]) liveByCountry[k] = { tkm: 0, km: 0, tkmSwarm: 0, tkmChurn: 0 };
        liveByCountry[k].tkm += safeNumber(md.tkm);
        liveByCountry[k].km += safeNumber(md.km);
        liveByCountry[k].tkmSwarm += safeNumber(md.tkmSwarm);   // v5.81
        liveByCountry[k].tkmChurn += safeNumber(md.tkmChurn);
      }
    } catch (e) { Logger.log('getTkmReport_: buildRawCtsIndex_ falhou (fallback p/ aba): ' + e); }

    // Active Cars por país (RAW CTS, VIDs com > 10 dias de mapeamento no mês)
    const activeCarsByCountry = getActiveCarCountByCountry_(monthKey);

    const lastCol = sheet.getLastColumn();

    // ---- Bloco de país (cabeçalho linha 10, dados 11-16, SUM 17) ----
    const cHead = sheet.getRange(10, 1, 1, lastCol).getValues()[0];
    const cIx = {
      country: findHeader_(cHead, ['country']),
      ctsGoal: findHeader_(cHead, ['cts goal (target)', 'cts goal']),
      achievement: findHeader_(cHead, ['cts goal achievement %', 'cts goal achievement', 'achievement']),
      tkm: findHeader_(cHead, ['tkm (done by drivers)', 'tkm done', 'tkm']),
      baseline: findHeader_(cHead, ['% overall baseline', 'overall baseline', 'baseline']),
      avgHours: findHeader_(cHead, ['avg system on hours', 'average mapping hours', 'avg mapping hours', 'system on hours', 'avg system']),
      // v5.58: blocos "Swarm Productivity" / "Churn Management" da aba
      swarmAchieved: findHeader_(cHead, ['swarm achieved']),
      swarmGoal: findHeader_(cHead, ['swarm goal']),
      churnAchieved: findHeader_(cHead, ['churn achieved']),
      churnGoal: findHeader_(cHead, ['churn goal']),
    };
    const cRows = sheet.getRange(11, 1, 7, lastCol).getValues(); // 6 países + SUM
    const perCountry = [];
    let sumRow = null;
    for (let i = 0; i < cRows.length; i++) {
      const row = cRows[i];
      const name = cIx.country >= 0 ? String(row[cIx.country] || '').trim() : '';
      if (!name) continue;
      const obj = {
        country: name,
        ctsGoal: safeNumber(row[cIx.ctsGoal]),
        achievementPct: safeNumber(row[cIx.achievement]),
        tkmDone: safeNumber(row[cIx.tkm]),
        baselinePct: safeNumber(row[cIx.baseline]),   // "% Overall Baseline" — FICA da aba
        avgHours: safeNumber(row[cIx.avgHours]),       // "AVG System on Hours" (col N) — FICA da aba
        // v5.58: swarm/churn são TIPOS DE MAPA distintos, com meta própria.
        // Não existem na RAW CTS (não há coluna Map Type) — só nesta aba.
        swarmAchieved: cIx.swarmAchieved >= 0 ? safeNumber(row[cIx.swarmAchieved]) : 0,
        swarmGoal: cIx.swarmGoal >= 0 ? safeNumber(row[cIx.swarmGoal]) : 0,
        churnAchieved: cIx.churnAchieved >= 0 ? safeNumber(row[cIx.churnAchieved]) : 0,
        churnGoal: cIx.churnGoal >= 0 ? safeNumber(row[cIx.churnGoal]) : 0,
      };
      if (name.toUpperCase() === 'SUM') sumRow = obj; else perCountry.push(obj);
    }

    let bigNumbers;
    if (wantAll) {
      bigNumbers = sumRow || { country: 'SUM', ctsGoal: 0, achievementPct: 0, tkmDone: 0, baselinePct: 0 };
    } else {
      bigNumbers = null;
      for (let i = 0; i < perCountry.length; i++) {
        if (matchCountry_(perCountry[i].country, country)) { bigNumbers = perCountry[i]; break; }
      }
      if (!bigNumbers) bigNumbers = { country: country, ctsGoal: 0, achievementPct: 0, tkmDone: 0, baselinePct: 0 };
    }

    // ---- Override do bloco de país com fontes vivas (CTS Goal + Σ TKM RAW CTS) ----
    // Mantém "% Overall Baseline" (baselinePct) da aba. Recalcula achievement só
    // quando ctsGoal ou tkmDone foram efetivamente trocados (evita drift de arredondamento).
    // Nota: CTS Goal (Target) vem do CTS Goal Management (getCtsGoals) — pode divergir
    // um pouco do nº na aba (a aba às vezes não é atualizada); o mgmt é o mais fresco.
    const cmpCountry = [];
    let anyCountryTouched = false;
    const overrideCountry = function (obj) {
      const k = normCountry_(obj.country);
      const g = goalsByCountry[k];
      // v5.81: CTS vence — país sem linha no KMS do mês = 0 feito
      const live = liveByCountry[k] ||
        (_rawCtsSourceUsed === 'mirror' ? { tkm: 0, km: 0, tkmSwarm: 0, tkmChurn: 0 } : null);
      const sheetVals = { tkmDone: obj.tkmDone, ctsGoal: obj.ctsGoal, achievementPct: obj.achievementPct };
      let touched = false;
      if (g && g.ctsGoal) { obj.ctsGoal = g.ctsGoal; touched = true; }
      if (live) { obj.tkmDone = live.tkm; touched = true; }
      // v5.81: swarm/churn — meta da Targets da CTS, feito pelo season_name do KMS
      const tg = getMirrorCtsTargets_()[monthKey + '|' + k];
      if (tg) { obj.swarmGoal = tg.swarm; obj.churnGoal = tg.churn; }
      if (live && _rawCtsSourceUsed === 'mirror') { obj.swarmAchieved = live.tkmSwarm; obj.churnAchieved = live.tkmChurn; }
      if (touched) {
        anyCountryTouched = true;
        obj.achievementPct = obj.ctsGoal > 0 ? obj.tkmDone / obj.ctsGoal : sheetVals.achievementPct;
      }
      cmpCountry.push({
        country: obj.country,
        tkmDone: { sheet: sheetVals.tkmDone, live: obj.tkmDone },
        ctsGoal: { sheet: sheetVals.ctsGoal, live: obj.ctsGoal },
        achievementPct: { sheet: sheetVals.achievementPct, live: obj.achievementPct },
      });
    };
    perCountry.forEach(overrideCountry);
    if (wantAll && anyCountryTouched) {
      // SUM/LATAM: soma os países (já com valores vivos quando disponíveis)
      let sg = 0, st = 0;
      for (let i = 0; i < perCountry.length; i++) { sg += perCountry[i].ctsGoal || 0; st += perCountry[i].tkmDone || 0; }
      const sheetSum = { tkmDone: bigNumbers.tkmDone, ctsGoal: bigNumbers.ctsGoal, achievementPct: bigNumbers.achievementPct };
      if (sg) bigNumbers.ctsGoal = sg;
      if (st) bigNumbers.tkmDone = st;
      // v5.81: swarm/churn do SUM = soma dos países (já vindos da CTS)
      ['swarmGoal', 'churnGoal', 'swarmAchieved', 'churnAchieved'].forEach(function (f) {
        let t = 0;
        for (let i = 0; i < perCountry.length; i++) t += perCountry[i][f] || 0;
        bigNumbers[f] = t;
      });
      bigNumbers.achievementPct = bigNumbers.ctsGoal > 0 ? bigNumbers.tkmDone / bigNumbers.ctsGoal : sheetSum.achievementPct;
      cmpCountry.push({
        country: 'SUM',
        tkmDone: { sheet: sheetSum.tkmDone, live: bigNumbers.tkmDone },
        ctsGoal: { sheet: sheetSum.ctsGoal, live: bigNumbers.ctsGoal },
        achievementPct: { sheet: sheetSum.achievementPct, live: bigNumbers.achievementPct },
      });
    }

    // ---- Bloco de motoristas (cabeçalho linha 20, dados 21+) ----
    // Só entram motoristas ATIVOS (Situation=Active na HR Database, cruzado por email).
    // Fail-open: se a HR não puder ser lida (set vazio), não filtra — melhor mostrar
    // todos do que um relatório vazio por divergência de email.
    const activeSet = getActiveDriverEmailSet_();
    const hasActiveSet = Object.keys(activeSet).length > 0;

    const dHead = sheet.getRange(20, 1, 1, lastCol).getValues()[0];
    const dIx = {
      name: findHeader_(dHead, ['driver name', 'name']),
      country: findHeader_(dHead, ['country']),
      email: findHeader_(dHead, ['corporate e-mail', 'corporate email', 'email', 'e-mail']),
      qc: findHeader_(dHead, ['qc score', 'qc']),
      km: findHeader_(dHead, ['km driven', 'km']),
      eff: findHeader_(dHead, ['efficiency', 'eff']),
      vidActive: findHeader_(dHead, ['vid active sum', 'vid active']),
      baseline: findHeader_(dHead, ['baseline%', 'baseline %', 'baseline']),
      // v5.52: TKM por motorista (fallback da aba; fonte viva é a RAW CTS),
      // AVG System on Hours por motorista, e o VID atual (fallback quando não há RAW CTS)
      tkm: findHeader_(dHead, ['tkm sum', 'tkm (done by drivers)', 'tkm done']),
      avgHours: findHeader_(dHead, ['avg system on hours', 'average mapping hours', 'avg mapping hours', 'system on hours', 'avg system']),
      currentVid: findHeader_(dHead, ['current/last vid', 'current vid', 'last vid']),
      // v5.58: blocos "Swarm Productivity" / "Churn Maps" por motorista
      tkmSwarm: findHeader_(dHead, ['tkm swarm']),
      kmSwarm: findHeader_(dHead, ['km driven swarm']),
      swarmDays: findHeader_(dHead, ['swarm days']),
      tkmChurn: findHeader_(dHead, ['tkm churn']),
      kmChurn: findHeader_(dHead, ['km driven churn']),
      churnDays: findHeader_(dHead, ['churn days']),
    };
    const drivers = [];
    const driverDiffs = [];
    let driversWithLive = 0;
    const lastRow = sheet.getLastRow();
    if (lastRow >= 21 && dIx.name >= 0) {
      const dRows = sheet.getRange(21, 1, lastRow - 20, lastCol).getValues();
      for (let i = 0; i < dRows.length; i++) {
        const row = dRows[i];
        const dName = String(row[dIx.name] || '').trim();
        if (!dName) continue;
        const dCountry = dIx.country >= 0 ? String(row[dIx.country] || '').trim() : '';
        if (!wantAll && !matchCountry_(dCountry, country)) continue;
        const dEmail = dIx.email >= 0 ? String(row[dIx.email] || '').trim().toLowerCase() : '';
        // filtro de ativo (por email)
        if (hasActiveSet && (!dEmail || !activeSet[dEmail])) continue;

        // valores da aba (fallback)
        const sheetKm = safeNumber(row[dIx.km]);
        const sheetEff = safeNumber(row[dIx.eff]);
        const sheetBaseline = safeNumber(row[dIx.baseline]);
        const sheetTkm = dIx.tkm >= 0 ? safeNumber(row[dIx.tkm]) : 0;

        // override com RAW CTS + CTS Goal (só se houver linha viva do motorista no mês)
        let kmDriven = sheetKm, efficiency = sheetEff, baselinePct = sheetBaseline, tkm = sheetTkm;
        let vids = [];
        const liveMd = (dEmail && ctsIndex[dEmail]) ? ctsIndex[dEmail][monthKey] : null;
        if (liveMd) {
          driversWithLive++;
          const lTkm = safeNumber(liveMd.tkm), lKm = safeNumber(liveMd.km);
          kmDriven = lKm;
          tkm = lTkm;
          efficiency = lKm > 0 ? lTkm / lKm : sheetEff;
          if (liveMd.vids && liveMd.vids.length) vids = liveMd.vids.slice();
          const cb = goalsByCountry[normCountry_(dCountry)];
          baselinePct = (cb && cb.baseline > 0) ? lTkm / cb.baseline : sheetBaseline;
          if (driverDiffs.length < 12) {
            driverDiffs.push({
              name: dName,
              km: { sheet: sheetKm, live: kmDriven },
              eff: { sheet: sheetEff, live: efficiency },
              baselinePct: { sheet: sheetBaseline, live: baselinePct },
            });
          }
        }

        // Sem linha viva na RAW CTS: usa o "Current/Last VID" da aba como número único
        if (!vids.length && dIx.currentVid >= 0 && row[dIx.currentVid] != null && row[dIx.currentVid] !== '') {
          vids = [String(row[dIx.currentVid]).trim()];
        }

        // v5.81: QC e swarm/churn da CTS (espelho) quando há linha viva do motorista
        const ctsQc = dEmail ? getMirrorQcScore_(dEmail, monthKey) : null;
        const sc = (liveMd && _rawCtsSourceUsed === 'mirror') ? liveMd : null;
        const col = function (ix) { return ix >= 0 ? safeNumber(row[ix]) : 0; };

        drivers.push({
          name: dName,
          country: dCountry,
          email: dEmail,   // v5.75: uso interno (lookup de base) — NÃO expor no portal
          qcScore: ctsQc !== null ? ctsQc : safeNumber(row[dIx.qc]),   // v5.81: QC da CTS, fallback aba
          tkm: tkm,                                      // v5.52: TKM (RAW CTS, fallback aba)
          kmDriven: kmDriven,
          efficiency: efficiency,
          avgHours: dIx.avgHours >= 0 ? safeNumber(row[dIx.avgHours]) : 0,  // v5.52: AVG System on Hours — da aba
          vidActiveSum: safeNumber(row[dIx.vidActive]),  // VID Active SUM — FICA da aba
          vids: vids,                                    // v5.52: VIDs distintos rodados (RAW CTS)
          baselinePct: baselinePct,
          // v5.58: swarm vs churn por motorista (só existem nesta aba)
          // v5.81: da CTS (season_name do KMS) quando houver; senão, da aba
          tkmSwarm: sc ? sc.tkmSwarm : col(dIx.tkmSwarm),
          kmSwarm: sc ? sc.kmSwarm : col(dIx.kmSwarm),
          swarmDays: sc ? sc.swarmDays : col(dIx.swarmDays),
          tkmChurn: sc ? sc.tkmChurn : col(dIx.tkmChurn),
          kmChurn: sc ? sc.kmChurn : col(dIx.kmChurn),
          churnDays: sc ? sc.churnDays : col(dIx.churnDays),
          // v5.74: dias distintos mapeados no mês (RAW CTS); null sem linha viva
          mappingDaysLive: liveMd ? safeNumber(liveMd.mappingDays) : null,
        });
      }
    }
    // ordena por baseline% desc (igual a aba)
    drivers.sort(function (a, b) { return (b.baselinePct || 0) - (a.baselinePct || 0); });

    // restaura ANTES de retornar (e marca pra não restaurar de novo no finally)
    if (changed) {
      mCell.setValue(prevMonth);
      yCell.setValue(prevYear);
      SpreadsheetApp.flush();
    }
    restored = true;

    // Baseline (valor absoluto alvo) por país, da CTS Goal Management, do período pedido.
    try {
      let baseTotal = 0;
      for (const k in goalsByCountry) baseTotal += goalsByCountry[k].baseline || 0;
      for (let i = 0; i < perCountry.length; i++) {
        const gb = goalsByCountry[normCountry_(perCountry[i].country)];
        perCountry[i].baseline = gb ? (gb.baseline || 0) : 0;
      }
      bigNumbers.baseline = wantAll ? baseTotal : ((goalsByCountry[normCountry_(country)] || {}).baseline || 0);
    } catch (e) {
      Logger.log('Erro montando baseline-alvo: ' + e);
    }

    // Active Cars por país (RAW CTS, > 10 dias de mapeamento) + total LATAM
    try {
      let carsTotal = 0;
      for (let i = 0; i < perCountry.length; i++) {
        const ac = activeCarsByCountry[normCountry_(perCountry[i].country)] || 0;
        perCountry[i].activeCars = ac;
        carsTotal += ac;
      }
      bigNumbers.activeCars = wantAll ? carsTotal : (activeCarsByCountry[normCountry_(country)] || 0);
    } catch (e) {
      Logger.log('Erro montando activeCars: ' + e);
    }

    // v5.52: # motoristas + VIDs (com motoristas / ativos) por país e total LATAM.
    // Calculado do próprio array de motoristas já filtrado por ativo (consistente com a tabela).
    // - driversActive  = quantos motoristas ativos
    // - vidsWithDrivers = nº de VIDs distintos rodados por motoristas (RAW CTS)
    // - vidsActive      = soma do "VID Active SUM" da aba (ativos as per Google)
    try {
      const perC = {};
      let totVidActive = 0;
      const totVidSet = {};
      drivers.forEach(function (d) {
        const k = normCountry_(d.country);
        if (!perC[k]) perC[k] = { drivers: 0, vidActive: 0, vidSet: {} };
        perC[k].drivers++;
        const va = safeNumber(d.vidActiveSum);
        perC[k].vidActive += va;
        totVidActive += va;
        (d.vids || []).forEach(function (v) { if (v) { perC[k].vidSet[v] = true; totVidSet[v] = true; } });
      });
      for (let i = 0; i < perCountry.length; i++) {
        const pc = perC[normCountry_(perCountry[i].country)] || { drivers: 0, vidActive: 0, vidSet: {} };
        perCountry[i].driversActive = pc.drivers;
        perCountry[i].vidsActive = pc.vidActive;
        perCountry[i].vidsWithDrivers = Object.keys(pc.vidSet).length;
      }
      bigNumbers.driversActive = drivers.length;
      bigNumbers.vidsActive = totVidActive;
      bigNumbers.vidsWithDrivers = Object.keys(totVidSet).length;
    } catch (e) {
      Logger.log('Erro montando driversActive/vids: ' + e);
    }

    return {
      success: true,
      month: month,
      year: year,
      country: wantAll ? 'ALL' : country,
      bigNumbers: bigNumbers,   // país escolhido (ou SUM/LATAM quando ALL); .baseline vem da CTS Goal Mgmt
      perCountry: perCountry,   // big numbers de cada país (pro PDF seccionado de ALL)
      drivers: drivers,
      // v5.48: auditoria live-vs-aba pra validar o re-sourcing (pode remover depois)
      comparison: {
        monthKey: monthKey,
        perCountry: cmpCountry,
        drivers: { total: drivers.length, withLiveData: driversWithLive, sampleDiffs: driverDiffs },
      },
    };
  } catch (err) {
    Logger.log('getTkmReport_ erro: ' + err);
    return { success: false, error: String(err) };
  } finally {
    if (!restored && prevMonth !== null) {
      try {
        sheet.getRange('B9').setValue(prevMonth);
        sheet.getRange('D9').setValue(prevYear);
        SpreadsheetApp.flush();
      } catch (e) { Logger.log('restore B9/D9 erro: ' + e); }
    }
    lock.releaseLock();
  }
}

// ================================================================
// v5.58 — CLIENT METRICS (portal público do cliente)
// ================================================================
// Alimenta o client-metrics.html: escolhe país + mês e vê KPIs no topo
// e a lista de motoristas embaixo. Fonte = RAW CTS DATA (1 linha por
// VID-dia, com Map Type = Swarm/Churn), CTS Goal Management (meta),
// VID Monthly CALENDAR (status per Google) e HR (nome do motorista).
//
// NADA financeiro entra aqui — a página é pública.

/** Códigos de país da RAW CTS → nome cheio (o export às vezes manda ISO2). */
const CLIENT_COUNTRY_NAMES_ = {
  ar: 'Argentina', arg: 'Argentina',
  br: 'Brazil', bra: 'Brazil', brasil: 'Brazil',
  cl: 'Chile', chl: 'Chile',
  co: 'Colombia', col: 'Colombia',
  mx: 'Mexico', mex: 'Mexico',
  pe: 'Peru', per: 'Peru',
};

/** Normaliza país vindo da RAW CTS: aceita 'AR', 'Argentina', 'argentina'. */
function clientCountryName_(raw) {
  const s = String(raw == null ? '' : raw).trim();
  if (!s) return '';
  const k = normCountry_(s);
  if (CLIENT_COUNTRY_NAMES_[k]) return CLIENT_COUNTRY_NAMES_[k];
  return s.charAt(0).toUpperCase() + s.slice(1);
}


/**
 * Status da frota per Google por país, da aba VID Monthly CALENDAR
 * (bloco de país, linhas 4-9): Active VIDs | Half Active | Not Active | Fleet.
 * ⚠ A aba é do MÊS CORRENTE dela — devolve também qual mês ela representa
 * pro frontend avisar quando o usuário pedir um mês diferente.
 */
function getClientFleetStatus_() {
  const out = { byCountry: {}, month: null, year: null };
  try {
    const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
    const sheet = getSheetWithFallback_(ss, CONFIG.vidCalendarSheet, ['VID CALENDAR', 'VID Calendar']);
    if (!sheet || sheet.getLastRow() < 4) return out;
    out.month = safeNumber(sheet.getRange(2, 2).getValue()) || null;
    out.year = safeNumber(sheet.getRange(2, 3).getValue()) || null;
    const lastRow = Math.min(sheet.getLastRow(), 11);
    const data = sheet.getRange(4, 1, lastRow - 3, 7).getValues();
    for (let i = 0; i < data.length; i++) {
      const name = String(data[i][0] || '').trim();
      if (!name) continue;
      if (name.toUpperCase() === 'SUM' || name.toUpperCase() === 'TOTAL') continue;
      out.byCountry[normCountry_(clientCountryName_(name))] = {
        fleet: safeNumber(data[i][1]),
        active: safeNumber(data[i][3]),
        halfActive: safeNumber(data[i][4]),
        notActive: safeNumber(data[i][5]),
        floating: safeNumber(data[i][6]),
      };
    }
  } catch (e) {
    Logger.log('getClientFleetStatus_ erro: ' + e);
  }
  return out;
}

/** Soma os buckets de frota de vários países num objeto só. */
function sumFleet_(list) {
  const t = { fleet: 0, active: 0, halfActive: 0, notActive: 0, floating: 0 };
  list.forEach(function (f) {
    t.fleet += f.fleet || 0;
    t.active += f.active || 0;
    t.halfActive += f.halfActive || 0;
    t.notActive += f.notActive || 0;
    t.floating += f.floating || 0;
  });
  return t;
}

/** Adiciona activePct/halfPct/notActivePct (0-1) ao objeto de frota. */
function withFleetPcts_(f) {
  const base = (f.active || 0) + (f.halfActive || 0) + (f.notActive || 0);
  const denom = base > 0 ? base : (f.fleet || 0);
  f.statusTotal = denom;
  f.activePct = denom > 0 ? f.active / denom : 0;
  f.halfActivePct = denom > 0 ? f.halfActive / denom : 0;
  f.notActivePct = denom > 0 ? f.notActive / denom : 0;
  return f;
}

/**
 * KPIs + lista de motoristas pro portal do cliente (/cts-data).
 *
 * FONTE: a aba "TKM Monthly Drivers Report" (via getTkmReport_), que é
 * exatamente o que a CTS enxerga — inclui swarm e churn, que são TIPOS DE
 * MAPA com meta própria e NÃO existem na RAW CTS DATA (não há coluna
 * Map Type lá). Status da frota vem do VID Monthly CALENDAR.
 *
 * ⚠ getTkmReport_ só escreve em B9/D9 quando o mês/ano pedido é diferente
 * do que já está lá (e restaura sempre, sob lock). Como o portal usa por
 * padrão o período corrente da aba, o caso normal é leitura pura.
 *
 * @param {number} month  1-12 (default: período corrente da aba)
 * @param {number} year   ex 2026
 * @param {string} country nome do país, ou 'ALL'
 */
/**
 * v5.63: lê o bloco de RITMO/PROJEÇÃO da aba CTS Goal Management (colunas
 * J–Q) por país, do período pedido. Leitura POR NOME de cabeçalho — o schema
 * dessa aba já mudou uma vez, então posição fixa não é confiável.
 * Retorna { normCountry: { daysLeft, avgRequired, monthAvgMappingDays,
 *   avgSystemOnHoursCts, tkmPerHour, projection, lastDayAvg, lastDayDrivers } }
 */
function getCtsPaceByCountry_(month, year) {
  const out = {};
  try {
    const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
    const sheet = ss.getSheetByName(CONFIG.ctsGoalSheet);
    if (!sheet || sheet.getLastRow() < 2) return out;
    const data = sheet.getDataRange().getValues();
    const h = data[0];
    const ix = {
      period: findHeader_(h, ['Period']),
      country: findHeader_(h, ['Country']),
      activeDrivers: findHeader_(h, ['Active Drivers']),
      daysLeft: findHeader_(h, ['Days Left']),
      avgRequired: findHeader_(h, ['Average Required']),
      monthAvgMappingDays: findHeader_(h, ['MONTH AVERAGE MAPPING DAY', 'Month Average Mapping Day']),
      avgSystemOnHoursCts: findHeader_(h, ['AVG SYSTEM ON HOURS (CTS)', 'Avg System on Hours (CTS)']),
      tkmPerHour: findHeader_(h, ['TKM Per Hour']),
      projection: findHeader_(h, ['Projection']),
      lastDayAvg: findHeader_(h, ['Last Mapping Day Average']),
      lastDayDrivers: findHeader_(h, ['Last Mapping Day Active Drivers', 'Last Mapping Day Drivers Active']),
    };
    if (ix.period < 0 || ix.country < 0) return out;
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (!periodMatches_(row[ix.period], month, year)) continue;
      const cname = clientCountryName_(row[ix.country]);
      if (!cname) continue;
      const g = function (idx) { return idx >= 0 ? safeNumber(row[idx]) : null; };
      out[normCountry_(cname)] = {
        country: cname,
        activeDrivers: g(ix.activeDrivers),   // "Active Drivers" (col G)
        daysLeft: g(ix.daysLeft),
        avgRequired: g(ix.avgRequired),
        monthAvgMappingDays: g(ix.monthAvgMappingDays),
        avgSystemOnHoursCts: g(ix.avgSystemOnHoursCts),
        tkmPerHour: g(ix.tkmPerHour),
        projection: g(ix.projection),   // fração (0.87 = 87%)
        lastDayAvg: g(ix.lastDayAvg),
        lastDayDrivers: g(ix.lastDayDrivers),
      };
    }
  } catch (e) {
    Logger.log('getCtsPaceByCountry_ erro: ' + e);
  }
  return out;
}

/**
 * v5.67: contagem de VIDs por país a partir da CURADORIA MANUAL (aba "VID
 * Status", editada na aba Admin do ops-map).
 *
 * A curadoria passou a ser a fonte de verdade do número de VIDs no portal do
 * cliente e no dashboard: inativou um VID no mapa de operações → o número cai
 * nos dois lugares no próximo carregamento.
 *
 * Conta só quem está explicitamente marcado 'active'. VID que aparece no RAW
 * CTS mas nunca foi curado NÃO entra (fail-closed) — é proposital: a lista do
 * ops-map inclui todo VID que já rodou algum dia, e contar tudo por padrão
 * inflaria o número. O ops-map mostra quantos estão sem curadoria pra esses
 * não sumirem em silêncio.
 *
 * @return {Object} normCountry → { active, inactive, cancelled, curated }
 */
function getVidStatusCountsByCountry_() {
  const out = {};
  getVidStatus_().forEach(function (v) {
    const k = normCountry_(clientCountryName_(v.country));
    if (!k) return;
    if (!out[k]) out[k] = { active: 0, inactive: 0, cancelled: 0, curated: 0 };
    out[k].curated++;
    if (v.status === 'active') out[k].active++;
    else if (v.status === 'cancelled') out[k].cancelled++;
    else out[k].inactive++;
  });
  return out;
}

/**
 * v5.66: contagem de motoristas por país direto da HR and Vendors Database.
 *
 * includeOffboarding=true conta também quem está com Situation='Offboarding'
 * — pessoa que já pediu pra sair mas ainda está rodando. É esse o número que
 * o portal do cliente mostra; a coluna "Active Drivers" da CTS Goal Management
 * ignora esse pessoal.
 *
 * @param {boolean} includeOffboarding
 * @return {Object} normCountry → contagem
 */
function getHrDriverCountsByCountry_(includeOffboarding) {
  const out = {};
  getActiveDrivers(!!includeOffboarding).forEach(function (d) {
    const k = normCountry_(clientCountryName_(d.country));
    if (!k) return;
    out[k] = (out[k] || 0) + 1;
  });
  return out;
}

/**
 * v5.75: tipo de base ATUAL por motorista (Driver Base Location, linha mais
 * recente por email). "Em modo hotel" = type 'Hotel' — mesma definição do
 * card EM HOTEL MODE do weekly email. Cache por request (aba cresce sempre).
 * @return {Object} emailLower → 'Home' | 'Hotel' | 'Mixed' | ''
 */
let _baseTypeCache = null;
function getBaseTypeByEmail_() {
  if (_baseTypeCache) return _baseTypeCache;
  const out = {};
  try {
    const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
    const sheet = ss.getSheetByName(CONFIG.baseSheet);
    if (sheet && sheet.getLastRow() > 1) {
      const data = sheet.getDataRange().getValues();
      const latestTs = {};
      for (let i = 1; i < data.length; i++) {
        const email = String(data[i][1] || '').trim().toLowerCase();
        if (!email) continue;
        const ts = data[i][0];
        if (!latestTs[email] || ts > latestTs[email]) {
          latestTs[email] = ts;
          out[email] = String(data[i][3] || '').trim();
        }
      }
    }
  } catch (e) { Logger.log('getBaseTypeByEmail_ erro: ' + e); }
  _baseTypeCache = out;
  return out;
}

function getClientMetrics_(month, year, country) {
  try {
    // Sem mês/ano explícito: usa o período que a aba já está mostrando
    // (evita qualquer escrita na planilha no acesso padrão do cliente).
    let opts = null;
    try { opts = getTkmReportOptions_(); } catch (e) { Logger.log('getClientMetrics_: options falhou: ' + e); }
    if (!month) month = (opts && opts.currentMonth) || (new Date().getMonth() + 1);
    if (!year) year = (opts && opts.currentYear) || (new Date().getFullYear());

    const wantAll = !country || String(country).toUpperCase() === 'ALL' || String(country).trim() === '';

    const rep = getTkmReport_(month, year, wantAll ? 'ALL' : country);
    if (!rep || rep.success === false) {
      return { success: false, error: (rep && rep.error) || 'falha lendo o relatório mensal' };
    }

    const big = rep.bigNumbers || {};
    const repDrivers = rep.drivers || [];

    // ---- motoristas ----
    const baseTypes = getBaseTypeByEmail_();   // v5.75: coluna Hotel mode
    const vidSetAll = {};
    const drivers = repDrivers.map(function (d) {
      (d.vids || []).forEach(function (v) { if (v) vidSetAll[v] = true; });
      const tkmSwarm = safeNumber(d.tkmSwarm);
      const tkmChurn = safeNumber(d.tkmChurn);
      const kmSwarm = safeNumber(d.kmSwarm);
      const kmChurn = safeNumber(d.kmChurn);
      const typed = tkmSwarm + tkmChurn;
      const typedKm = kmSwarm + kmChurn;

      // v5.61: "TKM SUM" e "Km Driven SUM" da aba são o total do MOTORISTA no
      // mês. Quem roda em 2 países aparece em 2 linhas com esse mesmo total
      // repetido — somar a coluna contava o motorista duas vezes. Swarm e
      // churn, por outro lado, são POR LINHA (por país), então a soma deles
      // é o valor daquele país. Fallback pro valor da aba se as colunas de
      // tipo não existirem (nunca fica pior que antes).
      const rowTkm = typed > 0 ? typed : safeNumber(d.tkm);
      const rowKm = typedKm > 0 ? typedKm : safeNumber(d.kmDriven);

      return {
        name: d.name,
        country: clientCountryName_(d.country),
        tkm: rowTkm,
        kmDriven: rowKm,
        efficiency: rowKm > 0 ? rowTkm / rowKm : safeNumber(d.efficiency),
        tkmDriverTotal: safeNumber(d.tkm),   // total do motorista (todos os países)
        avgSystemOnHours: safeNumber(d.avgHours),   // "AVG System on Hours" da aba
        qcScore: safeNumber(d.qcScore),
        baselinePct: safeNumber(d.baselinePct),
        tkmSwarm: tkmSwarm,
        kmSwarm: safeNumber(d.kmSwarm),
        swarmDays: safeNumber(d.swarmDays),
        tkmChurn: tkmChurn,
        kmChurn: safeNumber(d.kmChurn),
        churnDays: safeNumber(d.churnDays),
        swarmPct: typed > 0 ? tkmSwarm / typed : 0,
        churnPct: typed > 0 ? tkmChurn / typed : 0,
        // v5.74: dias distintos do RAW CTS. A soma "Swarm Days"+"Churn Days"
        // da aba conta dobrado o dia com os dois tipos (dava 22 no dia 19).
        mappingDays: d.mappingDaysLive != null ? d.mappingDaysLive : safeNumber(d.swarmDays) + safeNumber(d.churnDays),
        // v5.75: base atual do tipo Hotel (Driver Base Location). O email do
        // motorista fica de fora do payload de propósito — o portal é público.
        hotelMode: baseTypes[String(d.email || '').toLowerCase()] === 'Hotel',
        vids: d.vids || [],
        vidCount: (d.vids || []).length,
      };
    });

    // ---- frota per Google (VID Monthly CALENDAR) ----
    const fleetSrc = getClientFleetStatus_();
    let fleet;
    if (wantAll) {
      const list = [];
      for (const k in fleetSrc.byCountry) list.push(fleetSrc.byCountry[k]);
      fleet = sumFleet_(list);
    } else {
      fleet = fleetSrc.byCountry[normCountry_(clientCountryName_(country))] ||
              { fleet: 0, active: 0, halfActive: 0, notActive: 0, floating: 0 };
    }
    withFleetPcts_(fleet);
    fleet.sourceMonth = fleetSrc.month;
    fleet.sourceYear = fleetSrc.year;
    fleet.isCurrentPeriod = (fleetSrc.month === month && fleetSrc.year === year);

    // ---- KPIs ----
    // AVG System on Hours: usa o da aba (país). No ALL, média ponderada pelos
    // motoristas — a linha SUM da aba às vezes traz média simples dos países.
    let avgHours = safeNumber(big.avgHours);
    if (drivers.length) {
      let sum = 0, n = 0;
      drivers.forEach(function (d) { if (d.avgSystemOnHours > 0) { sum += d.avgSystemOnHours; n++; } });
      if (n > 0) avgHours = sum / n;
    }

    const swarmAch = safeNumber(big.swarmAchieved);
    const churnAch = safeNumber(big.churnAchieved);
    const typedTotal = swarmAch + churnAch;

    let totalMappingDays = 0;
    drivers.forEach(function (d) { totalMappingDays += d.mappingDays; });

    // Meses/países pros seletores (data-validation da aba — o que o relatório aceita)
    const months = [];
    if (opts && opts.months && opts.years) {
      const ys = opts.years.slice().sort(function (a, b) { return b - a; });
      ys.forEach(function (y) {
        opts.months.slice().sort(function (a, b) { return b - a; }).forEach(function (m) {
          months.push({ month: m, year: y });
        });
      });
    } else {
      months.push({ month: month, year: year });
    }

    const countries = (rep.perCountry || []).map(function (c) { return clientCountryName_(c.country); });

    // v5.63: bloco de ritmo/projeção (CTS Goal Management J–Q). No LATAM
    // manda todos os países (a página discrimina); num país só, manda ele.
    const paceMap = getCtsPaceByCountry_(month, year);
    let pace;
    if (wantAll) {
      // segue a ordem dos países do relatório (mesma da tabela)
      pace = (rep.perCountry || []).map(function (c) {
        return paceMap[normCountry_(c.country)] || { country: clientCountryName_(c.country) };
      });
    } else {
      const one = paceMap[normCountry_(clientCountryName_(country))];
      pace = one ? [one] : [];
    }

    // v5.66 (#1): "Total drivers" = Active + Offboarding da HR and Vendors
    // Database. A coluna "Active Drivers" da CTS Goal Management (usada até a
    // v5.65) só conta Situation='Active' e deixa de fora quem está em
    // offboarding mas ainda não saiu — no Brasil isso escondia 11 pessoas
    // (24 → 35). Os outros países não têm ninguém em offboarding, por isso só
    // o BR estava errado. Fallback: CTS Goal Management, depois a lista do mês.
    let totalDrivers = 0;
    try {
      const hrCounts = getHrDriverCountsByCountry_(true);
      if (wantAll) {
        for (const k in hrCounts) totalDrivers += hrCounts[k];
      } else {
        totalDrivers = hrCounts[normCountry_(clientCountryName_(country))] || 0;
      }
    } catch (e) {
      Logger.log('getClientMetrics_: contagem HR falhou, caindo pro pace: ' + e);
    }
    if (!totalDrivers) {
      let activeDriversTotal = 0, hasActive = false;
      pace.forEach(function (p) {
        if (p && p.activeDrivers != null) { activeDriversTotal += safeNumber(p.activeDrivers); hasActive = true; }
      });
      totalDrivers = hasActive ? activeDriversTotal : drivers.length;
    }

    // v5.67 (#2): VIDs vêm da curadoria manual (aba VID Status / ops-map).
    const vidsCurated = { active: 0, inactive: 0, cancelled: 0 };
    try {
      const vidCounts = getVidStatusCountsByCountry_();
      const pick = function (c) {
        const v = vidCounts[c];
        if (!v) return;
        vidsCurated.active += v.active;
        vidsCurated.inactive += v.inactive;
        vidsCurated.cancelled += v.cancelled;
      };
      if (wantAll) { for (const k in vidCounts) pick(k); }
      else pick(normCountry_(clientCountryName_(country)));
    } catch (e) {
      Logger.log('getClientMetrics_: curadoria de VID falhou, caindo pro calendário: ' + e);
    }

    // v5.65 (#3): meta do mês = Swarm Goal + Churn Goal (a coluna "CTS Goal"
    // da aba virou só o swarm; o churn tem meta própria). Achievement recalcula.
    const goalTotal = safeNumber(big.swarmGoal) + safeNumber(big.churnGoal);

    // v5.68: "TKM entregue" = Swarm Achieved + Churn Achieved, NÃO o "TKM SUM"
    // do bloco de país.
    //
    // As duas colunas vivem no MESMO bloco e discordam quando um motorista roda
    // em dois países: o "TKM SUM" traz o total MENSAL dele (todos os países)
    // somado no país onde está cadastrado, enquanto Swarm/Churn Achieved somam
    // só as linhas daquele país. É o mesmo defeito que a v5.61 já tinha
    // corrigido na lista de motoristas — o KPI tinha ficado de fora.
    //
    // Caso real (jul/2026): Antony Colquis rodou Chile (357,6) + Peru (1.027,7).
    // O "TKM SUM" jogou os 1.385,3 inteiros no Chile e zerou o Peru — Chile
    // aparecia com 105% da meta (real: 71%) e o Peru com 71% (real: 106%).
    // Como um erro cancelava o outro, o total LATAM fechava e ninguém via.
    //
    // Fallback pro "TKM SUM" se a aba não tiver as colunas de tipo de mapa
    // (nunca fica pior que antes).
    const doneTotal = typedTotal > 0 ? typedTotal : safeNumber(big.tkmDone);

    return {
      success: true,
      month: month,
      year: year,
      country: wantAll ? 'ALL' : country,
      months: months,
      countries: countries,
      pace: pace,
      kpis: {
        goalTkm: goalTotal > 0 ? goalTotal : safeNumber(big.ctsGoal),
        tkmDone: doneTotal,
        achievementPct: goalTotal > 0 ? doneTotal / goalTotal : safeNumber(big.achievementPct),
        baselinePct: safeNumber(big.baselinePct),
        kmDriven: (function () { let k = 0; drivers.forEach(function (d) { k += d.kmDriven; }); return k; })(),
        efficiency: (function () {
          let t = 0, k = 0;
          drivers.forEach(function (d) { t += d.tkm; k += d.kmDriven; });
          return k > 0 ? t / k : 0;
        })(),
        totalDrivers: totalDrivers,
        // v5.67 (#2): "Total VIDs" = curadoria manual (aba VID Status, editada
        // no ops-map). Inativou lá → cai aqui e no dashboard.
        // Cascata de fallback, do mais confiável pro mais velho:
        //   curadoria → Fleet do VID Monthly CALENDAR → VIDs únicos do rollup
        //   "TKM Monthly Drivers Report" (desatualizado; era o da v5.65).
        totalVids: vidsCurated.active || safeNumber(fleet.fleet) ||
                   Object.keys(vidSetAll).length || safeNumber(big.vidsActive),
        // proveniência, pro front mostrar de onde veio e o que falta curar
        vidsBreakdown: {
          curatedActive: vidsCurated.active,
          curatedInactive: vidsCurated.inactive,
          curatedCancelled: vidsCurated.cancelled,
          fleetCalendar: safeNumber(fleet.fleet),
          source: vidsCurated.active ? 'curation' : (safeNumber(fleet.fleet) ? 'calendar' : 'rollup'),
        },
        avgSystemOnHours: avgHours,
        mappingDays: totalMappingDays,
        // swarm/churn: TKM entregue vs meta de cada tipo de mapa
        swarmTkm: swarmAch,
        swarmGoal: safeNumber(big.swarmGoal),
        swarmAchievementPct: safeNumber(big.swarmGoal) > 0 ? swarmAch / safeNumber(big.swarmGoal) : 0,
        churnTkm: churnAch,
        churnGoal: safeNumber(big.churnGoal),
        churnAchievementPct: safeNumber(big.churnGoal) > 0 ? churnAch / safeNumber(big.churnGoal) : 0,
        swarmPct: typedTotal > 0 ? swarmAch / typedTotal : 0,
        churnPct: typedTotal > 0 ? churnAch / typedTotal : 0,
        fleet: fleet,
      },
      perCountry: (rep.perCountry || []).map(function (c) {
        // v5.65: meta total (swarm+churn) e active drivers da CTS Goal Mgmt
        const cGoalTotal = safeNumber(c.swarmGoal) + safeNumber(c.churnGoal);
        const cDone = safeNumber(c.tkmDone);
        const cPace = paceMap[normCountry_(c.country)] || {};
        return {
          country: clientCountryName_(c.country),
          goalTkm: cGoalTotal > 0 ? cGoalTotal : safeNumber(c.ctsGoal),
          tkmDone: cDone,
          achievementPct: cGoalTotal > 0 ? cDone / cGoalTotal : safeNumber(c.achievementPct),
          avgSystemOnHours: safeNumber(c.avgHours),
          swarmTkm: safeNumber(c.swarmAchieved),
          swarmGoal: safeNumber(c.swarmGoal),
          churnTkm: safeNumber(c.churnAchieved),
          churnGoal: safeNumber(c.churnGoal),
          activeDrivers: cPace.activeDrivers != null ? safeNumber(cPace.activeDrivers) : safeNumber(c.driversActive),
          driversActive: safeNumber(c.driversActive),
        };
      }),
      drivers: drivers,
      generatedAt: new Date().toISOString(),
    };
  } catch (err) {
    Logger.log('getClientMetrics_ erro: ' + err);
    return { success: false, error: String(err) };
  }
}


// ================================================================
// v5.72 — VISÃO SEMANAL (/cts-data, aba "Weekly")
// ================================================================
//
// Fonte: RAW CTS DATA, que tem UMA LINHA POR DIA/motorista e já traz a
// coluna `drive_week` (número da semana ISO que a própria CTS usa). Não
// inventamos semana aqui — usamos a que o cliente enxerga.
//
// Por que um endpoint só pra várias semanas: o custo é ler a RAW CTS
// inteira (~6k linhas, 45s+). Agrupar 1 semana ou 10 custa o mesmo. Então
// devolvemos as últimas N de uma vez — a página troca de semana e compara
// duas semanas sem nova requisição.
//
// ⚠ Swarm/Churn NÃO existem por linha na RAW CTS (só no rollup mensal),
// então a tabela semanal não tem essas colunas. Ver comentário na v5.58.

/**
 * A RAW CTS marca o dia com uma SETA, e é ela que diz se o dia contou:
 *   '⬆Mapping'                 → mapeou limpo
 *   '⬆*weather', '⬆*mech.'     → mapeou COM contratempo (ainda é dia mapeado)
 *   '⬇Weather', '⬇At Google WH', '⬇Mech.', '⬇No Drive Day' → não mapeou
 * São as mesmas categorias das colunas ⬆/⬇ do TKM Monthly Report.
 * Sem seta (linha antiga/vazia), decide pelo que a linha registrou.
 */
function isCtsMappingDay_(status, hours, tkm) {
  const s = String(status == null ? '' : status);
  if (s.indexOf('⬆') >= 0) return true;
  if (s.indexOf('⬇') >= 0) return false;
  if (/mapping/i.test(s)) return true;
  return safeNumber(hours) > 0 || safeNumber(tkm) > 0;
}

/** Segunda-feira da semana ISO `week` do ano `year`. (4/jan cai sempre na semana 1.) */
function isoWeekStart_(year, week) {
  const jan4 = new Date(year, 0, 4);
  const dowMon0 = (jan4.getDay() + 6) % 7;          // 0=segunda
  const week1Mon = new Date(year, 0, 4 - dowMon0);
  return new Date(week1Mon.getFullYear(), week1Mon.getMonth(),
                  week1Mon.getDate() + (week - 1) * 7);
}

function ymd_(d) { return Utilities.formatDate(d, 'America/Sao_Paulo', 'yyyy-MM-dd'); }

/**
 * Nome de exibição a partir do email corporativo, quando a pessoa não está
 * (mais) na HR Database: 'antonio.segadilha1@...' → 'Antonio Segadilha'.
 */
function nameFromEmail_(email) {
  const local = String(email || '').split('@')[0];
  if (!local) return '(unknown)';
  return local.split(/[._-]+/)
    .filter(function (p) { return p; })
    .map(function (p) {
      const clean = p.replace(/\d+$/, '');           // 'segadilha1' → 'segadilha'
      if (!clean) return '';
      return clean.charAt(0).toUpperCase() + clean.slice(1);
    })
    .filter(function (p) { return p; })
    .join(' ');
}

/**
 * Últimas `weeksBack` semanas da RAW CTS DATA, com a lista de motoristas de cada.
 *
 * Retorno:
 *   { success, generatedAt, countries: [...],
 *     weeks: [{ week, year, key, label, start, end, firstDay, lastDay,
 *               drivers: [{ name, email, country, tkm, kmDriven, efficiency,
 *                           avgSystemOnHours, systemOnHours, mappingDays,
 *                           idleDays, vids, vidCount }] }] }   // mais recente primeiro
 */
function getClientWeeks_(weeksBack) {
  try {
    weeksBack = weeksBack || 8;

    const data = getRawCtsValues_();   // v5.81: CTS Mirror, fallback RAW CTS DATA
    if (data.length < 2) {
      return { success: false, error: 'KMS do espelho e aba "' + CONFIG.rawCtsSheet + '" vazios' };
    }
    const h = data[0];
    const ix = {
      month:   findHeader_(h, ['Month']),
      country: findHeader_(h, ['country', 'country_code']),
      vid:     findHeader_(h, ['VID', 'vehicle_id']),
      date:    findHeader_(h, ['drive_date']),
      week:    findHeader_(h, ['drive_week']),
      email:   findHeader_(h, ['email']),
      tkm:     findHeader_(h, ['TKM']),
      km:      findHeader_(h, ['total_km', 'total_kms']),
      hours:   findHeader_(h, ['mapping_hours', 'system on hours', 'mapping hours']),
      status:  findHeader_(h, ['Status']),
    };
    if (ix.week < 0 || ix.date < 0 || ix.email < 0) {
      return { success: false, error: 'RAW CTS DATA sem as colunas drive_week/drive_date/email' };
    }

    const baseTypes = getBaseTypeByEmail_();   // v5.75: coluna Hotel mode

    // email → nome oficial (HR). Quem já saiu cai no nameFromEmail_.
    const nameByEmail = {};
    try {
      getActiveDrivers(true).forEach(function (d) {
        if (d.email) nameByEmail[String(d.email).toLowerCase()] = d.name;
      });
    } catch (e) {
      Logger.log('getClientWeeks_: HR Database falhou, usando nome do email: ' + e);
    }

    // ---- 1) agrupa linhas por semana e, dentro dela, por motorista ----
    const byWeek = {};   // 'YYYY-Wnn' → { week, year, firstDay, lastDay, drivers: {email: acc} }

    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const email = row[ix.email];
      if (!email || typeof email !== 'string') continue;

      const dateObj = parseRawCtsDate_(row[ix.date]);
      if (!dateObj) continue;
      const dateStr = ymd_(dateObj);

      // v5.81: no KMS do espelho drive_week é a DATA de início da semana (não o
      // número) → calcula a semana ISO pelo drive_date.
      let week = /^\d{1,2}$/.test(String(row[ix.week]).trim()) ? Number(row[ix.week]) : 0;
      if (!(week >= 1 && week <= 53)) {
        const d = new Date(Date.UTC(dateObj.getFullYear(), dateObj.getMonth(), dateObj.getDate()));
        const dow = (d.getUTCDay() + 6) % 7;
        const thu = new Date(d.getTime() + (3 - dow) * 86400000);
        week = 1 + Math.floor((thu - Date.UTC(thu.getUTCFullYear(), 0, 1)) / (7 * 86400000));
      }

      // O ano da semana vem do drive_date. Na virada do ano a semana ISO 1
      // pode cair em dezembro — o `Month` ('M.YYYY') resolveria errado.
      let year = dateObj.getFullYear();
      if (week >= 52 && dateObj.getMonth() === 0) year -= 1;       // jan em semana 52/53 → ano anterior
      if (week === 1 && dateObj.getMonth() === 11) year += 1;      // dez em semana 1 → ano seguinte

      const key = year + '-W' + (week < 10 ? '0' + week : week);
      if (!byWeek[key]) {
        byWeek[key] = { week: week, year: year, key: key, firstDay: dateStr, lastDay: dateStr, drivers: {} };
      }
      const W = byWeek[key];
      if (dateStr < W.firstDay) W.firstDay = dateStr;
      if (dateStr > W.lastDay) W.lastDay = dateStr;

      const emailKey = email.toLowerCase();
      if (!W.drivers[emailKey]) {
        W.drivers[emailKey] = {
          email: emailKey,
          name: nameByEmail[emailKey] || nameFromEmail_(emailKey),
          country: clientCountryName_(row[ix.country]),
          tkm: 0, kmDriven: 0,
          systemOnHours: 0,
          systemOnDays: 0,
          mappingDays: 0,
          idleDays: 0,
          vids: [],
          _days: {}, _onDays: {},
        };
      }
      const D = W.drivers[emailKey];
      if (!D.country) D.country = clientCountryName_(row[ix.country]);

      const hours = ix.hours >= 0 ? safeNumber(row[ix.hours]) : 0;
      const tkmVal = safeNumber(row[ix.tkm]);
      const isMapping = isCtsMappingDay_(row[ix.status], hours, tkmVal);

      D.tkm += tkmVal;
      D.kmDriven += ix.km >= 0 ? safeNumber(row[ix.km]) : 0;
      D.systemOnHours += hours;

      // Um motorista pode ter mais de uma linha no mesmo dia (troca de VID).
      // Conta o DIA uma vez só, senão "mapping days" passa dos 7.
      if (!D._days[dateStr]) {
        D._days[dateStr] = true;
        if (isMapping) D.mappingDays++; else D.idleDays++;
      }
      // Denominador da média de system on hours: dias em que o sistema
      // ficou ligado, que é de onde as horas vieram. Usar `mappingDays` aqui
      // dava média inflada (horas de um dia ⬇ divididas por menos dias).
      if (hours > 0 && !D._onDays[dateStr]) { D._onDays[dateStr] = true; D.systemOnDays++; }

      const vid = row[ix.vid];
      if (vid != null && vid !== '') {
        const vidStr = String(vid).trim();
        if (vidStr && D.vids.indexOf(vidStr) < 0) D.vids.push(vidStr);
      }
    }

    // ---- 1b) canoniza o nome do país ----
    // O CLIENT_COUNTRY_NAMES_ só mapeia SIGLA (mx, mex) → nome; 'México' e
    // 'Mexico' escritos por extenso caem os dois no fallback de capitalizar e
    // saem como strings diferentes. No rollup mensal isso nunca aparecia (cada
    // país é um bloco com grafia única), mas aqui a gente lê linha a linha da
    // RAW CTS, e uma linha sem acento virava um país a mais na lista.
    // Regra: dentro de cada país normalizado, ganha a grafia mais frequente.
    const spellings = {};   // 'mexico' → { 'México': 168, 'Mexico': 1 }
    for (const wk in byWeek) {
      const ds = byWeek[wk].drivers;
      for (const em in ds) {
        const name = ds[em].country;
        if (!name) continue;
        const k = normCountry_(name);
        if (!spellings[k]) spellings[k] = {};
        spellings[k][name] = (spellings[k][name] || 0) + 1;
      }
    }
    const canonical = {};
    for (const k in spellings) {
      canonical[k] = Object.keys(spellings[k]).sort(function (a, b) {
        return (spellings[k][b] - spellings[k][a]) || a.localeCompare(b);
      })[0];
    }

    // ---- 2) fecha as médias e ordena ----
    const countrySet = {};
    const weeks = Object.keys(byWeek).sort().reverse().slice(0, weeksBack).map(function (key) {
      const W = byWeek[key];
      const start = isoWeekStart_(W.year, W.week);
      const end = new Date(start.getFullYear(), start.getMonth(), start.getDate() + 6);

      const drivers = Object.keys(W.drivers).map(function (e) {
        const D = W.drivers[e];
        delete D._days; delete D._onDays;
        if (D.country) D.country = canonical[normCountry_(D.country)] || D.country;
        // AVG System on Hours = horas por dia com sistema ligado.
        D.avgSystemOnHours = D.systemOnDays > 0 ? D.systemOnHours / D.systemOnDays : 0;
        D.efficiency = D.kmDriven > 0 ? D.tkm / D.kmDriven : 0;
        D.vidCount = D.vids.length;
        D.hotelMode = baseTypes[e] === 'Hotel';   // v5.75: base atual (não histórica)
        if (D.country) countrySet[D.country] = true;
        return D;
      }).sort(function (a, b) { return b.tkm - a.tkm; });

      return {
        week: W.week,
        year: W.year,
        key: W.key,
        label: 'Week ' + W.week + ' · ' + W.year,
        start: ymd_(start),
        end: ymd_(end),
        firstDay: W.firstDay,
        lastDay: W.lastDay,
        drivers: drivers,
      };
    });

    return {
      success: true,
      weeks: weeks,
      countries: Object.keys(countrySet).sort(),
      generatedAt: new Date().toISOString(),
    };
  } catch (err) {
    Logger.log('getClientWeeks_ erro: ' + err);
    return { success: false, error: String(err) };
  }
}


/**
 * Acha o índice (0-based) da 1ª coluna cujo cabeçalho casa com um dos candidatos
 * (case-insensitive, ignora espaços extras). Tenta igualdade exata, depois "contém".
 * Retorna -1 se não achar.
 */
function findHeader_(headerRow, candidates) {
  const norm = function (s) { return String(s == null ? '' : s).toLowerCase().replace(/\s+/g, ' ').trim(); };
  const H = headerRow.map(norm);
  const C = candidates.map(norm);
  for (let j = 0; j < C.length; j++) {
    const idx = H.indexOf(C[j]);
    if (idx >= 0) return idx;
  }
  for (let j = 0; j < C.length; j++) {
    for (let i = 0; i < H.length; i++) {
      if (H[i] && H[i].indexOf(C[j]) >= 0) return i;
    }
  }
  return -1;
}

/**
 * v5.90: coluna do NOME na aba HR, tolerante a mexidas no cabeçalho (espaço sobrando,
 * maiúscula, texto extra tipo "Beneficiary Full Name (…)"). Antes eram indexOf exatos e,
 * quando o cabeçalho mudou (nov/2026 — e já tinha acontecido em set/2026), getDrivers /
 * getDashboardData passaram a mandar name vazio → "undefined" no mapa e dropdowns sem nome.
 * Mesmo critério do getCtsTimesheet_ (findHeader_), que seguiu funcionando.
 */
function hrNameCol_(headers) {
  const H = headers || [];
  let i = findHeader_(H, ['Beneficiary Full Name', 'Full Name', 'Driver Name']);
  if (i < 0) i = H.map(function (h) { return String(h == null ? '' : h).toLowerCase().trim(); }).indexOf('name');
  if (i >= 0 && H[i] !== 'Beneficiary Full Name') {
    Logger.log('[HR Header] coluna do nome = "' + H[i] + '" (col ' + (i + 1) + ') — cabeçalho diferente de "Beneficiary Full Name"');
  } else if (i < 0) {
    Logger.log('[HR Header] ⚠ coluna do nome NÃO encontrada na HR — confira o cabeçalho');
  }
  return i;
}

/** Normaliza nome de país: minúsculas, sem acento, trim. */
function normCountry_(s) {
  s = String(s == null ? '' : s).toLowerCase().trim();
  return s.normalize ? s.normalize('NFD').replace(/[̀-ͯ]/g, '') : s;
}

/** Compara país de forma tolerante (case-insensitive, trim, ignora acentos). */
function matchCountry_(a, b) {
  const x = normCountry_(a), y = normCountry_(b);
  return !!x && !!y && x === y;
}

/** Período "M.YYYY" (ex "6.2026") casa com mês/ano numéricos? Tolera "06.2026". */
function periodMatches_(periodStr, month, year) {
  const parts = String(periodStr == null ? '' : periodStr).split('.');
  if (parts.length < 2) return false;
  return parseInt(parts[0], 10) === month && parseInt(parts[1], 10) === year;
}

/**
 * Set (objeto-mapa) de emails (lowercase) de motoristas com Situation=Active na
 * HR Database. Mesmo critério do getActiveDriversByCountry_ (Active/Ativo/Activo
 * ou vazio). Retorna {} se não conseguir ler (o chamador deve fazer fail-open).
 */
function getActiveDriverEmailSet_() {
  const set = {};
  try {
    const all = getHrValues_();   // v5.98: Mastersheet RH (LATAM + NA), fallback HR da Mastersheet
    if (all.length < 2) return set;
    const headers = all[0];
    const findCol = function () {
      const names = Array.prototype.slice.call(arguments);
      for (let i = 0; i < headers.length; i++) {
        const h = String(headers[i] || '').trim().toLowerCase();
        for (let j = 0; j < names.length; j++) if (h === names[j].toLowerCase()) return i;
      }
      return -1;
    };
    const idxEmail = findCol('Corporate E-mail', 'Email', 'Driver Email');
    const idxStatus = findCol('Situation', 'Status', 'Driver Status');
    if (idxEmail < 0) return set;
    const data = all.slice(1);
    for (let i = 0; i < data.length; i++) {
      const email = String(data[i][idxEmail] || '').trim().toLowerCase();
      if (!email) continue;
      const status = idxStatus >= 0 ? String(data[i][idxStatus] || '').trim().toLowerCase() : 'active';
      // v5.70: OFFBOARDING entra. Quem está saindo mas ainda não saiu segue
      // rodando e produzindo TKM — e o bloco de país da aba (Swarm/Churn
      // Achieved) já conta essa produção. Enquanto o filtro aqui os excluía, a
      // tabela de motoristas do portal somava menos que o próprio país: no
      // Brasil, 18.758 na tabela contra 24.793 entregues, ~6.000 TKM de 11
      // pessoas que mapearam até 27/jul sem aparecer em lugar nenhum.
      // Mesmo critério que a v5.66 usou pra contagem de motoristas.
      const isActive = status === 'active' || status === 'ativo' || status === 'activo' ||
                       status === 'offboarding' || status === '';
      if (isActive) set[email] = true;
    }
  } catch (e) {
    Logger.log('getActiveDriverEmailSet_ erro: ' + e);
  }
  return set;
}


function computeVidManagementTotals_(rows) {
  if (!rows.length) return null;
  let fleet = 0, active = 0, half = 0, notAct = 0, float_ = 0;
  let avgTkmSum = 0, avgKmSum = 0, avgEffSum = 0, avgQcSum = 0, fleetBaseSum = 0;
  rows.forEach(r => {
    fleet += r.fleet || 0;
    active += r.activeVids || 0;
    half += r.halfActive || 0;
    notAct += r.notActive || 0;
    float_ += r.floatingCars || 0;
    avgTkmSum += r.avgTkmPerDay || 0;
    avgKmSum += r.avgKmPerDay || 0;
    avgEffSum += r.avgEfficiency || 0;
    avgQcSum += r.avgQcScore || 0;
    fleetBaseSum += r.fleetBaselinePct || 0;
  });
  const n = rows.length;
  return {
    country: 'TOTAL',
    fleet: fleet,
    activeVids: active,
    halfActive: half,
    notActive: notAct,
    floatingCars: float_,
    avgTkmPerDay: avgTkmSum / n,
    avgKmPerDay: avgKmSum / n,
    avgEfficiency: avgEffSum / n,
    avgQcScore: avgQcSum / n,
    fleetBaselinePct: fleetBaseSum / n,
  };
}

function computeIdlenessTotals_(rows) {
  if (!rows.length) return null;
  return rows.reduce((acc, r) => ({
    country: 'TOTAL',
    personal: (acc.personal || 0) + (r.personal || 0),
    disks: (acc.disks || 0) + (r.disks || 0),
    mech: (acc.mech || 0) + (r.mech || 0),
    tech: (acc.tech || 0) + (r.tech || 0),
    weather: (acc.weather || 0) + (r.weather || 0),
  }), {});
}


// ================================================================
// v5.16: CASH FLOW — Cash Requests + Receipts (substitui Google Forms)
// ================================================================
//
// 2 fluxos:
//   A) saveCashRequest  — driver pede dinheiro adiantado (vai pra Cash Transfer Management)
//   B) saveCashReceipt  — driver sobe recibo de gasto (vai pra Cash Receipts BR ou HC)
//
// Em ambos:
//   - Converte valor local → USD via Frankfurter API (com cache 1h)
//   - Notifica via email pro EMAIL_CONFIG.cashRecipients
//   - Recibos uploaded como base64 → pasta no Drive (auto-criada)
//
// País → moeda:
//   Argentina → ARS, Brasil → BRL, Chile → CLP, Colombia → COP, México → MXN, Peru → PEN

const CASH_COUNTRY_CURRENCY = {
  'argentina': 'ARS',
  'brazil': 'BRL', 'brasil': 'BRL',
  'chile': 'CLP',
  'colombia': 'COP',
  'mexico': 'MXN', 'méxico': 'MXN',
  'peru': 'PEN', 'perú': 'PEN',
  // v5.98: América do Norte
  'united states': 'USD', 'usa': 'USD', 'us': 'USD', 'estados unidos': 'USD',
  'canada': 'CAD', 'canadá': 'CAD',
};

/**
 * Lista drivers ATIVOS agrupados por país (pro dropdown da cash.html).
 * Critério de "ativo": Status na HR DATABASE = 'Active'.
 * Retorna: { Argentina: [{name, email, country, currency}, ...], Brazil: [...], ... }
 */
function getActiveDriversByCountry_() {
  const all = getHrValues_();   // v5.98: Mastersheet RH (LATAM + NA), fallback HR da Mastersheet
  if (all.length < 2) return {};

  // Lê headers pra fazer findCol dinâmico
  const headers = all[0];
  const findCol = (...names) => {
    for (let i = 0; i < headers.length; i++) {
      const h = String(headers[i] || '').trim().toLowerCase();
      for (const n of names) {
        if (h === n.toLowerCase()) return i;
      }
    }
    return -1;
  };

  const idxName = hrNameCol_(headers);
  const idxEmail = findCol('Corporate E-mail', 'Email', 'Driver Email');
  const idxCountry = findCol('Country');
  const idxStatus = findCol('Situation', 'Status', 'Driver Status');

  if (idxName < 0 || idxEmail < 0 || idxCountry < 0) {
    Logger.log('⚠ getActiveDriversByCountry_: colunas essenciais não encontradas. Headers: ' + headers.join(' | '));
    return {};
  }

  const data = all.slice(1);
  const grouped = {};

  data.forEach(row => {
    const name = String(row[idxName] || '').trim();
    const email = String(row[idxEmail] || '').trim();
    const country = String(row[idxCountry] || '').trim();
    const status = idxStatus >= 0 ? String(row[idxStatus] || '').trim().toLowerCase() : 'active';

    if (!name || !email || !country) return;
    // "Active" / "Activo" / "Ativo" — outros valores como "Inactive", "End", "Vacation" filtramos fora
    const isActive = status === 'active' || status === 'ativo' || status === 'activo' || status === '';
    if (!isActive) return;

    const currency = CASH_COUNTRY_CURRENCY[country.toLowerCase()] || 'USD';

    if (!grouped[country]) grouped[country] = [];
    grouped[country].push({ name, email, country, currency });
  });

  // Ordena drivers dentro de cada país por nome
  Object.keys(grouped).forEach(c => {
    grouped[c].sort((a, b) => String(a.name || '').localeCompare(String(b.name || '')));
  });

  return grouped;
}

/**
 * Pega cotação USD→moeda (ex: USD→BRL = 5.42).
 * Fonte: api.frankfurter.dev (free, sem auth).
 * Cache via PropertiesService (1h) pra evitar bater toda vez.
 */
function getUsdRate_(currency) {
  if (!currency || currency === 'USD') return 1;
  const cur = String(currency).toUpperCase();

  const props = PropertiesService.getScriptProperties();
  const cacheKey = 'usd_rates_all_v2';
  const cached = props.getProperty(cacheKey);

  if (cached) {
    const parsed = JSON.parse(cached);
    const ageMin = (Date.now() - parsed.fetchedAt) / 1000 / 60;
    if (ageMin < 60 && parsed.rates && parsed.rates[cur]) return parsed.rates[cur];
  }

  // Cache miss ou vencido — chama open.er-api.com (suporta TODAS moedas LATAM: ARS, BRL, CLP, COP, PEN, MXN)
  // Frankfurter foi descartada porque não suporta ARS/COP/CLP/PEN.
  try {
    const url = 'https://open.er-api.com/v6/latest/USD';
    const response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    if (response.getResponseCode() !== 200) {
      Logger.log('⚠ open.er-api erro: ' + response.getResponseCode());
      if (cached) return JSON.parse(cached).rates[cur] || null;
      return null;
    }
    const data = JSON.parse(response.getContentText());
    if (data.result !== 'success' || !data.rates) {
      Logger.log('⚠ open.er-api resposta inválida');
      if (cached) return JSON.parse(cached).rates[cur] || null;
      return null;
    }
    props.setProperty(cacheKey, JSON.stringify({ rates: data.rates, fetchedAt: Date.now() }));
    return data.rates[cur] || null;
  } catch (e) {
    Logger.log('Erro chamando open.er-api: ' + e);
    if (cached) return JSON.parse(cached).rates[cur] || null;
    return null;
  }
}

/**
 * Converte valor em moeda local pra USD.
 * Retorna { usdAmount, rate } ou { usdAmount: null, rate: null } se falhar.
 */
function convertToUsd_(amount, currency) {
  if (!amount || amount <= 0) return { usdAmount: 0, rate: null };
  if (currency === 'USD') return { usdAmount: amount, rate: 1 };

  const rate = getUsdRate_(currency);
  if (!rate) return { usdAmount: null, rate: null };

  return {
    usdAmount: Math.round((amount / rate) * 100) / 100,
    rate: rate,
  };
}

/**
 * Garante que a pasta de uploads no Drive existe.
 * Estrutura: cash_receipts_uploads/YYYY-MM/
 */
/**
 * v5.20: Helper pra inserir nova linha numa posição específica (em vez de appendRow no fim).
 * Usado pelas abas de Cash que organizam mais recente em cima.
 *
 * @param {Sheet} sheet — a aba do spreadsheet
 * @param {number} atRow — linha onde inserir (1-indexed). A linha atual nessa posição
 *                         é empurrada pra baixo.
 * @param {Array} rowValues — array de valores pra escrever
 */
function insertRowAt_(sheet, atRow, rowValues) {
  if (!sheet || !rowValues || rowValues.length === 0) return;
  // Insere linha vazia na posição
  sheet.insertRowBefore(atRow);
  // Escreve os valores
  sheet.getRange(atRow, 1, 1, rowValues.length).setValues([rowValues]);
}

function ensureCashUploadsFolder_() {
  const yearMonth = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyy-MM');
  const rootName = CONFIG.cashReceiptsFolderName;

  // Procura pasta raiz
  const rootIter = DriveApp.getFoldersByName(rootName);
  let rootFolder = rootIter.hasNext() ? rootIter.next() : DriveApp.createFolder(rootName);

  // Procura subpasta por mês
  const monthIter = rootFolder.getFoldersByName(yearMonth);
  return monthIter.hasNext() ? monthIter.next() : rootFolder.createFolder(yearMonth);
}

/**
 * Faz upload de um recibo (base64) pro Drive.
 * Retorna o link público do arquivo.
 */
function uploadReceiptToDrive_(base64Data, originalFilename, driverName) {
  if (!base64Data) return '';

  // Strip do prefixo "data:image/jpeg;base64,"
  const cleanBase64 = String(base64Data).replace(/^data:[^;]+;base64,/, '');

  // Detecta MIME pelo prefixo
  const mimeMatch = String(base64Data).match(/^data:([^;]+);base64,/);
  const mime = mimeMatch ? mimeMatch[1] : 'image/jpeg';
  const ext = mime.split('/')[1] || 'jpg';

  const folder = ensureCashUploadsFolder_();
  const ts = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyy-MM-dd_HH-mm-ss');
  const safeName = String(driverName || 'unknown')
    .replace(/[^a-z0-9]/gi, '_').toLowerCase();
  const filename = `${ts}_${safeName}_${(originalFilename || 'recibo').replace(/[^a-z0-9.]/gi, '_')}.${ext}`;

  const blob = Utilities.newBlob(Utilities.base64Decode(cleanBase64), mime, filename);
  const file = folder.createFile(blob);

  // Permissão "anyone with link can view" pra ficar acessível pelo planilha
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {
    Logger.log('Aviso ao definir sharing: ' + e);
  }

  return file.getUrl();
}


// ================================================================
// MyMaps (v5.42) — uploads mensais do Google MyMaps por país.
// O frontend (ops-map.html) parseia o KML/KMZ pra GeoJSON e manda o
// GeoJSON já pronto; aqui só guardamos no Drive + metadados na aba.
// ================================================================

/** Pasta raiz dos MyMaps no Drive (auto-criada), com subpasta por país. */
function getMyMapsFolder_(countryCode) {
  const rootName = CONFIG.myMapsFolderName;
  const it = DriveApp.getFoldersByName(rootName);
  const root = it.hasNext() ? it.next() : DriveApp.createFolder(rootName);
  if (!countryCode) return root;
  const safe = String(countryCode).replace(/[^a-z0-9]/gi, '_').toUpperCase() || 'X';
  const subIt = root.getFoldersByName(safe);
  return subIt.hasNext() ? subIt.next() : root.createFolder(safe);
}

/** Garante a aba de metadados dos MyMaps com cabeçalho. */
function ensureMyMapsSheet_(ss) {
  let sheet = ss.getSheetByName(CONFIG.myMapsSheet);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.myMapsSheet);
    sheet.appendRow(['Timestamp', 'Country', 'Month', 'Label', 'Filename', 'FileId', 'Url', 'UploadedBy', 'FeatureCount']);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

// ================================================================
// v5.45: VID Status — curadoria manual de quais VIDs estão ativos por país
// (ops-map admin). Persiste na aba "VID Status". Por VID (asset único).
// ================================================================

/** Garante a aba "VID Status" com cabeçalho. */
function ensureVidStatusSheet_(ss) {
  let sheet = ss.getSheetByName(CONFIG.vidStatusSheet);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.vidStatusSheet);
    sheet.appendRow(['Country', 'VID', 'Status', 'UpdatedBy', 'UpdatedAt']);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/** Lê a curadoria. Retorna [{ country, vid, status('active'|'inactive'|'cancelled'), active(bool) }]. */
function getVidStatus_() {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = ss.getSheetByName(CONFIG.vidStatusSheet);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues();
  const out = [];
  for (let i = 0; i < data.length; i++) {
    const country = String(data[i][0] || '').trim();
    const vid = String(data[i][1] || '').trim();
    if (!country || !vid) continue;
    const raw = String(data[i][2]).trim().toLowerCase();
    // tri-estado: ativo (frota) | inativo (parado, mas é nosso) | cancelado (não temos mais)
    let status = 'active';
    if (['cancelled', 'canceled', 'cancelado', 'cancelada'].indexOf(raw) >= 0) status = 'cancelled';
    else if (['inactive', 'inativo', 'inactivo', 'no', 'false', '0'].indexOf(raw) >= 0) status = 'inactive';
    out.push({ country: country, vid: vid, status: status, active: status === 'active' });
  }

  // v5.69: DEDUPE por (país normalizado + VID), última linha vence.
  // O saveVidStatus_ até a v5.68 comparava país com toLowerCase() puro, então
  // "México" (na planilha) nunca casava com "Mexico" (enviado pelo ops-map):
  // em vez de substituir, ele acumulava — o México chegou a 75 linhas pra 37
  // VIDs e a contagem de ativos apareceu como 37 onde a frota é 19.
  // O save já foi corrigido, mas as linhas duplicadas seguem na aba até o
  // próximo save de cada país; dedupar na leitura conserta a contagem já.
  const byKey = {};
  out.forEach(function (v) { byKey[normCountry_(v.country) + '|' + v.vid] = v; });
  return Object.keys(byKey).map(function (k) { return byKey[k]; });
}

/**
 * Sobrescreve a curadoria de UM país (mantém os outros países intactos).
 * data: { country, items: [{vid, status('active'|'inactive'|'cancelled')}], updatedBy }
 * (aceita também o legado {vid, active(bool)})
 */
function saveVidStatus_(data) {
  const country = String(data.country || '').trim();
  if (!country) return { success: false, error: 'country obrigatório' };
  const items = Array.isArray(data.items) ? data.items : [];
  const user = String(data.updatedBy || '');

  const lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (e) { return { success: false, error: 'sistema ocupado, tenta de novo' }; }
  try {
    const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
    const sheet = ensureVidStatusSheet_(ss);
    const now = new Date();

    // v5.69: compara país SEM acento (normCountry_), não com toLowerCase() puro.
    // O ops-map manda "Mexico" e a planilha guarda "México" — "méxico" nunca
    // batia com "mexico", então o filtro não removia as linhas antigas e o save
    // só ACRESCENTAVA. Cada save do México duplicava a curadoria inteira: a aba
    // chegou a 75 linhas pra 37 VIDs e a contagem de ativos foi pra 37 num país
    // cuja frota é 19. Com normCountry_ os dois casam e o save volta a
    // substituir de verdade — inclusive limpando as duplicatas já existentes.
    const countryKey = normCountry_(country);
    const all = sheet.getLastRow() >= 2 ? sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).getValues() : [];
    const kept = all.filter(function (r) {
      return normCountry_(String(r[0] || '').trim()) !== countryKey;
    });

    const fresh = [];
    const seen = {};
    for (let i = 0; i < items.length; i++) {
      const vid = String(items[i].vid || '').trim();
      if (!vid || seen[vid]) continue;
      seen[vid] = true;
      let st = String(items[i].status || '').trim().toLowerCase();
      if (!st) st = items[i].active ? 'active' : 'inactive';   // fallback legado
      const label = st === 'cancelled' ? 'Cancelled' : (st === 'inactive' ? 'Inactive' : 'Active');
      fresh.push([country, vid, label, user, now]);
    }

    if (sheet.getLastRow() >= 2) sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).clearContent();
    const rows = kept.concat(fresh);
    if (rows.length) sheet.getRange(2, 1, rows.length, 5).setValues(rows);

    return { success: true, count: fresh.length };
  } catch (err) {
    Logger.log('saveVidStatus_ erro: ' + err);
    return { success: false, error: String(err) };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Salva um MyMaps (GeoJSON já parseado no client) no Drive + registra na aba.
 * data: { country, month ('YYYY-MM'), label, originalFilename, featureCount, uploadedBy, geojson (string) }
 */
function saveMyMap_(data) {
  const country = String(data.country || '').trim();
  const month = String(data.month || '').trim();
  if (!country || !month) return { success: false, error: 'country e month são obrigatórios' };
  const geojsonStr = data.geojson;
  if (!geojsonStr) return { success: false, error: 'geojson vazio' };

  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const folder = getMyMapsFolder_(country);
  const safeCountry = country.replace(/[^a-z0-9]/gi, '_').toUpperCase();
  const stamp = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyy-MM-dd_HH-mm-ss');
  const filename = `${safeCountry}_${month}_${stamp}.geojson`;

  const blob = Utilities.newBlob(geojsonStr, 'application/json', filename);
  const file = folder.createFile(blob);
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {
    Logger.log('MyMaps sharing aviso: ' + e);
  }

  const sheet = ensureMyMapsSheet_(ss);
  sheet.appendRow([
    new Date(), country, month, String(data.label || month),
    String(data.originalFilename || filename), file.getId(), file.getUrl(),
    String(data.uploadedBy || ''), data.featureCount || '',
  ]);

  return { success: true, fileId: file.getId(), url: file.getUrl(), filename: filename };
}

/** Lista os uploads de MyMaps (mais recentes primeiro). Filtra por país se informado. */
function listMyMaps_(country) {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = ss.getSheetByName(CONFIG.myMapsSheet);
  if (!sheet || sheet.getLastRow() < 2) return [];

  const data = sheet.getDataRange().getValues();
  const wanted = String(country || '').toUpperCase();
  const out = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const c = String(row[1] || '');
    if (wanted && c.toUpperCase() !== wanted) continue;
    out.push({
      timestamp: (row[0] instanceof Date) ? row[0].toISOString() : '',
      country: c,
      month: String(row[2] || ''),
      label: String(row[3] || ''),
      filename: String(row[4] || ''),
      fileId: String(row[5] || ''),
      url: String(row[6] || ''),
      uploadedBy: String(row[7] || ''),
      featureCount: row[8] || 0,
    });
  }
  out.sort((a, b) => String(b.timestamp || '').localeCompare(String(a.timestamp || '')));
  return out;
}

/** Serve o conteúdo (GeoJSON em texto) de um upload pelo fileId do Drive. */
function getMyMap_(fileId) {
  if (!fileId) return { success: false, error: 'fileId obrigatório' };
  try {
    const file = DriveApp.getFileById(fileId);
    const content = file.getBlob().getDataAsString();  // utf-8
    return { success: true, geojson: content, filename: file.getName() };
  } catch (e) {
    return { success: false, error: String(e) };
  }
}

/**
 * Garante que as 4 colunas extras existem nas abas Cash Receipts:
 *   Currency, Local Amount, USD Amount, USD Rate Used
 * (Adicionadas DEPOIS das colunas existentes, sem mexer nas originais)
 */
function ensureCashReceiptsExtraColumns_(sheet) {
  if (!sheet) return;
  const lastCol = sheet.getLastColumn();
  // Headers existentes vão até col 10 (J = "Recibo"). Extras: K,L,M,N
  if (lastCol >= 14) return;

  const extras = ['Currency', 'Local Amount', 'USD Amount', 'USD Rate Used'];
  const startCol = Math.max(lastCol + 1, 11);
  const numToAdd = 14 - Math.max(lastCol, 10);
  const headersToAdd = extras.slice(4 - numToAdd);
  if (numToAdd <= 0) return;

  sheet.getRange(1, startCol, 1, numToAdd).setValues([headersToAdd]);
  sheet.getRange(1, startCol, 1, numToAdd).setFontWeight('bold').setBackground('#f0f0f0');
}

/**
 * Salva um pedido de dinheiro (driver pedindo X moeda local pra Salary/Operational Spends).
 * Vai pra aba Cash Transfer Management. Notifica por email.
 *
 * Espera:
 *   driverName, driverEmail, country, localAmount, currency,
 *   reason ('Salary' | 'Operational Spends'), neededByDate ('yyyy-MM-dd'),
 *   notes (opcional)
 */
/**
 * v5.18: Lê e retorna pedidos (Cash Transfer Management) + recibos (Cash Receipts BR + HC)
 * num formato unificado pra ramp.html.
 *
 * @param {string} startDate 'YYYY-MM-DD'
 * @param {string} endDate 'YYYY-MM-DD'
 * @returns {Object} { requests: [...], receipts: [...] }
 */
function getCashTransactions_(startDate, endDate) {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);

  const start = startDate ? new Date(startDate + 'T00:00:00') : null;
  const end = endDate ? new Date(endDate + 'T23:59:59') : null;

  // ============ Pedidos (Cash Transfer Management) ============
  const requests = [];
  try {
    const sheet = ss.getSheetByName(CONFIG.cashTransferSheet);
    if (sheet && sheet.getLastRow() >= 2) {
      const lastCol = Math.max(sheet.getLastColumn(), 20);
      const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, lastCol).getValues();
      // Estrutura (mesma do saveCashRequest_): A=Beneficiary, B=Country, C=USD Amount,
      // D=Date Request, E=Date Needed, F=Reason, G=Responsible, H=Status, I=Fee USD,
      // J=Local Amount, K=Personal E-mail, L=Corporate E-mail, M=Month, N=(vazio),
      // O=Category, P=Location Address, Q=Lat, R=Lng, S=Method, T=Attachment URL
      // v5.85: antes lia valor local em L e moeda em M (layout antigo) → ramp.html mostrava
      // "COP 0" e o mês no lugar da moeda. Não existe coluna de moeda: deriva do país.
      data.forEach((row, idx) => {
        if (!row[0] || !row[3]) return;  // sem driver ou sem data
        const dateRequest = row[3] instanceof Date ? row[3] : new Date(row[3]);
        if (isNaN(dateRequest.getTime())) return;
        if (start && dateRequest < start) return;
        if (end && dateRequest > end) return;

        const country = String(row[1] || '').trim();
        const usdAmount = safeNumber(row[2]);
        const localAmount = safeNumber(row[9]);
        requests.push({
          rowIdx: idx + 2,  // pra futuras edições admin
          driverName: String(row[0] || '').trim(),
          driverEmail: String(row[11] || '').trim(),
          country: country,
          usdAmount: usdAmount,
          dateRequest: Utilities.formatDate(dateRequest, 'America/Sao_Paulo', 'yyyy-MM-dd HH:mm:ss'),
          dateNeeded: row[4] instanceof Date
            ? Utilities.formatDate(row[4], 'America/Sao_Paulo', 'yyyy-MM-dd')
            : (row[4] || ''),
          reason: String(row[5] || '').trim(),
          responsible: String(row[6] || '').trim(),
          status: String(row[7] || '').trim() || 'Pending',
          localAmount: localAmount,
          currency: CASH_COUNTRY_CURRENCY[country.toLowerCase()] || '',
          usdRate: localAmount > 0 && usdAmount > 0 ? Math.round(localAmount / usdAmount * 1e6) / 1e6 : null,
          category: String(row[14] || '').trim(),
          locationAddress: String(row[15] || '').trim(),
          locationLat: row[16] !== '' && row[16] !== null ? safeNumber(row[16]) : null,
          locationLng: row[17] !== '' && row[17] !== null ? safeNumber(row[17]) : null,
          locationMethod: String(row[18] || '').trim(),
          attachmentUrl: String(row[19] || '').trim(),
        });
      });
    }
  } catch (err) {
    Logger.log('Erro lendo Cash Transfer Management: ' + err);
  }

  // ============ Recibos (Cash Receipts BR + HC unificados) ============
  const receipts = [];
  ['cashReceiptsBrSheet', 'cashReceiptsHcSheet'].forEach(sheetKey => {
    try {
      const sheetName = CONFIG[sheetKey];
      const sheet = ss.getSheetByName(sheetName);
      if (!sheet || sheet.getLastRow() < 2) return;

      const lastCol = Math.max(sheet.getLastColumn(), 14);
      const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, lastCol).getValues();
      // Estrutura: A=Timestamp, B=Email, C=Nome, D=Categoria, E=Quando, F=Quanto,
      // G=Estabelecimento, H=Observação, I=Hotel dates, J=Recibo,
      // K=Currency, L=Local Amount, M=USD Amount, N=USD Rate Used
      data.forEach((row, idx) => {
        if (!row[0] || !row[2]) return;  // sem timestamp ou sem nome
        const timestamp = row[0] instanceof Date ? row[0] : new Date(row[0]);
        if (isNaN(timestamp.getTime())) return;
        if (start && timestamp < start) return;
        if (end && timestamp > end) return;

        // País é inferido pela aba (BR sheet → Brazil, HC sheet → outros)
        const isBr = sheetKey === 'cashReceiptsBrSheet';

        receipts.push({
          rowIdx: idx + 2,
          source: isBr ? 'BR' : 'HC',
          sheetName: sheetName,
          timestamp: Utilities.formatDate(timestamp, 'America/Sao_Paulo', 'yyyy-MM-dd HH:mm:ss'),
          driverEmail: String(row[1] || '').trim(),
          driverName: String(row[2] || '').trim(),
          category: String(row[3] || '').trim(),
          paymentDate: row[4] instanceof Date
            ? Utilities.formatDate(row[4], 'America/Sao_Paulo', 'yyyy-MM-dd')
            : (row[4] || ''),
          localAmount: safeNumber(row[5]),
          establishment: String(row[6] || '').trim(),
          notes: String(row[7] || '').trim(),
          hotelDates: String(row[8] || '').trim(),
          receiptUrl: String(row[9] || '').trim(),
          currency: String(row[10] || '').toUpperCase(),
          usdAmount: row[12] !== '' && row[12] !== null ? safeNumber(row[12]) : null,
          usdRate: row[13] !== '' && row[13] !== null ? safeNumber(row[13]) : null,
        });
      });
    } catch (err) {
      Logger.log('Erro lendo ' + sheetKey + ': ' + err);
    }
  });

  // Enriquece recibos com país (puxa do HR Database por email)
  const driversByEmail = getDriversCountryMap_();
  receipts.forEach(r => {
    r.country = driversByEmail[r.driverEmail.toLowerCase()] || (r.source === 'BR' ? 'Brazil' : '');
  });

  // Ordena ambos por data desc
  requests.sort((a, b) => b.dateRequest.localeCompare(a.dateRequest));
  receipts.sort((a, b) => b.timestamp.localeCompare(a.timestamp));

  return { requests, receipts };
}

/**
 * Retorna mapa email→país lendo HR Database (cache leve)
 */
function getDriversCountryMap_() {
  const all = getHrValues_();   // v5.98: Mastersheet RH (LATAM + NA), fallback HR da Mastersheet
  if (all.length < 2) return {};

  const headers = all[0];
  const findCol = (...names) => {
    for (let i = 0; i < headers.length; i++) {
      const h = String(headers[i] || '').trim().toLowerCase();
      for (const n of names) if (h === n.toLowerCase()) return i;
    }
    return -1;
  };
  const idxEmail = findCol('Corporate E-mail', 'Email');
  const idxCountry = findCol('Country');
  if (idxEmail < 0 || idxCountry < 0) return {};

  const data = all.slice(1);
  const map = {};
  data.forEach(row => {
    const email = String(row[idxEmail] || '').trim().toLowerCase();
    const country = String(row[idxCountry] || '').trim();
    if (email && country) map[email] = country;
  });
  return map;
}

/**
 * v5.21: Retorna info consolidada de um driver pro modal do motorista.
 *
 * @param {string} email - email do driver (preferencial)
 * @param {string} name - nome do driver (fallback se sem email)
 * @returns {Object|null} { name, email, country, status, base, ... } ou null se não achar
 */
/**
 * v5.22: Whitelist de admins backend (espelha CASH_ADMIN_USERNAMES do frontend).
 * Defesa em profundidade: mesmo se atacante manipular o frontend, backend rejeita.
 */
function isCashAdminBackend_(username) {
  const adminList = ['fuss'];
  if (!username) return false;
  return adminList.includes(String(username).toLowerCase().trim());
}

/**
 * v5.22: Valida que a linha esperada ainda corresponde ao driver+timestamp do request.
 * Protege contra race conditions (alguém adicionou linha entre leitura e edição).
 *
 * @param {Sheet} sheet
 * @param {number} rowIdx 1-indexed
 * @param {string} expectedDriverName
 * @param {string} expectedTimestamp ISO ou data formatada
 * @param {number} nameCol coluna do nome (0-indexed)
 * @param {number} dateCol coluna do timestamp (0-indexed)
 * @returns {Object|null} dados da linha se válida, null se mudou
 */
function validateCashRow_(sheet, rowIdx, expectedDriverName, expectedTimestamp, nameCol, dateCol) {
  if (rowIdx < 2 || rowIdx > sheet.getLastRow()) return null;
  const row = sheet.getRange(rowIdx, 1, 1, sheet.getLastColumn()).getValues()[0];
  const actualName = String(row[nameCol] || '').trim().toLowerCase();
  const expected = String(expectedDriverName || '').trim().toLowerCase();
  if (actualName !== expected) {
    Logger.log('Row mismatch: row ' + rowIdx + ' has name "' + actualName + '" but expected "' + expected + '"');
    return null;
  }
  // Compara só a parte da data (yyyy-MM-dd) pra ser tolerante com formatação
  if (expectedTimestamp) {
    const actualDate = row[dateCol] instanceof Date
      ? Utilities.formatDate(row[dateCol], 'America/Sao_Paulo', 'yyyy-MM-dd')
      : String(row[dateCol] || '').substring(0, 10);
    const expectedDate = String(expectedTimestamp).substring(0, 10);
    if (actualDate !== expectedDate) {
      Logger.log('Date mismatch: row ' + rowIdx + ' has date "' + actualDate + '" but expected "' + expectedDate + '"');
      return null;
    }
  }
  return row;
}

/**
 * v5.22: Grava ação no audit log (cria aba se não existir).
 */
function appendCashAudit_(action, sheetName, rowIdx, before, after, adminUser) {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  let sheet = ss.getSheetByName('Cash Audit Log');

  if (!sheet) {
    sheet = ss.insertSheet('Cash Audit Log');
    const headers = ['Timestamp', 'Admin User', 'Action', 'Sheet', 'Row Idx', 'Driver', 'Before (JSON)', 'After (JSON)'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#1E3A5F').setFontColor('white');
    sheet.setFrozenRows(1);
  }

  const driver = (before && (before.driverName || before[0])) || (after && after.driverName) || '';
  const beforeJson = before ? JSON.stringify(before).substring(0, 5000) : '';
  const afterJson = after ? JSON.stringify(after).substring(0, 5000) : '';

  sheet.appendRow([
    new Date(),
    adminUser || '?',
    action,
    sheetName,
    rowIdx,
    driver,
    beforeJson,
    afterJson,
  ]);
}

/**
 * v5.22: Atualiza um pedido de dinheiro (Cash Transfer Management).
 * Espera: rowIdx, expectedDriver, expectedDate (validação)
 *         + os campos a atualizar: status, category, localAmount, currency,
 *         responsible, reason, notes, dateNeeded, adminUser
 */
function updateCashRequest_(data) {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = ss.getSheetByName(CONFIG.cashTransferSheet);
  if (!sheet) throw new Error('Aba não encontrada');

  const rowIdx = parseInt(data.rowIdx, 10);
  if (!rowIdx || rowIdx < 11) throw new Error('rowIdx inválido');

  // Cash Transfer Management: A=Beneficiary(0), D=Date Request(3)
  const oldRow = validateCashRow_(sheet, rowIdx, data.expectedDriver, data.expectedDate, 0, 3);
  if (!oldRow) throw new Error('Linha foi modificada por outro usuário. Recarregue a página e tente novamente.');

  const before = {
    driverName: oldRow[0],
    country: oldRow[1],
    usdAmount: oldRow[2],
    dateRequest: oldRow[3],
    dateNeeded: oldRow[4],
    reason: oldRow[5],
    responsible: oldRow[6],
    status: oldRow[7],
    localAmount: oldRow[9],   // v5.85: J (antes lia L = e-mail)
    category: oldRow[14],
  };
  const currency = CASH_COUNTRY_CURRENCY[String(oldRow[1] || '').trim().toLowerCase()] || '';

  // Aplica updates (só nos campos que vieram)
  if (data.status !== undefined) sheet.getRange(rowIdx, 8).setValue(data.status);
  if (data.responsible !== undefined) sheet.getRange(rowIdx, 7).setValue(data.responsible);
  if (data.reason !== undefined) sheet.getRange(rowIdx, 6).setValue(data.reason);
  if (data.dateNeeded !== undefined) {
    const dn = data.dateNeeded ? new Date(data.dateNeeded + 'T12:00:00') : '';
    sheet.getRange(rowIdx, 5).setValue(dn);
  }
  // v5.85: valor local mora em J (col 10). Antes gravava em L (e-mail corporativo!),
  // a "moeda" em M (Mês) e o rate em N. E como o ramp.html manda localAmount em TODA
  // edição (lido errado = 0), trocar só o status zerava o USD. Agora: só mexe se o
  // valor mudou de verdade; moeda vem do país (não existe coluna de moeda).
  if (data.localAmount !== undefined) {
    const localAmount = safeNumber(data.localAmount);
    if (localAmount !== safeNumber(oldRow[9])) {
      sheet.getRange(rowIdx, 10).setValue(localAmount);
      if (currency) {
        const conv = convertToUsd_(localAmount, currency);
        if (conv.usdAmount !== null) sheet.getRange(rowIdx, 3).setValue(conv.usdAmount);
      }
    }
  }
  if (data.category !== undefined) sheet.getRange(rowIdx, 15).setValue(data.category);

  appendCashAudit_('UPDATE', CONFIG.cashTransferSheet, rowIdx, before, data, data.adminUser);

  return { message: 'Pedido atualizado' };
}

/**
 * v5.22: Atualiza um recibo de gasto (Cash Receipts BR ou HC).
 */
function updateCashReceipt_(data) {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheetName = data.source === 'BR' ? CONFIG.cashReceiptsBrSheet : CONFIG.cashReceiptsHcSheet;
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) throw new Error('Aba não encontrada: ' + sheetName);

  const rowIdx = parseInt(data.rowIdx, 10);
  if (!rowIdx || rowIdx < 2) throw new Error('rowIdx inválido');

  // Cash Receipts: A=Timestamp(0), C=Nome(2)
  const oldRow = validateCashRow_(sheet, rowIdx, data.expectedDriver, data.expectedDate, 2, 0);
  if (!oldRow) throw new Error('Linha foi modificada por outro usuário. Recarregue a página e tente novamente.');

  const before = {
    timestamp: oldRow[0],
    driverEmail: oldRow[1],
    driverName: oldRow[2],
    category: oldRow[3],
    paymentDate: oldRow[4],
    localAmount: oldRow[5],
    establishment: oldRow[6],
    notes: oldRow[7],
    currency: oldRow[10],
  };

  // Aplica updates
  if (data.category !== undefined) sheet.getRange(rowIdx, 4).setValue(data.category);
  if (data.paymentDate !== undefined) {
    const pd = data.paymentDate ? new Date(data.paymentDate + 'T12:00:00') : '';
    sheet.getRange(rowIdx, 5).setValue(pd);
  }
  if (data.establishment !== undefined) sheet.getRange(rowIdx, 7).setValue(data.establishment);
  if (data.notes !== undefined) sheet.getRange(rowIdx, 8).setValue(data.notes);
  if (data.localAmount !== undefined) {
    const localAmount = safeNumber(data.localAmount);
    sheet.getRange(rowIdx, 6).setValue(localAmount);
    sheet.getRange(rowIdx, 12).setValue(localAmount);
    // Recalcula USD
    const currency = data.currency || oldRow[10];
    if (currency) {
      const conv = convertToUsd_(localAmount, currency);
      if (conv.usdAmount !== null) {
        sheet.getRange(rowIdx, 13).setValue(conv.usdAmount);
        sheet.getRange(rowIdx, 14).setValue(conv.rate);
      }
    }
  }
  if (data.currency !== undefined) sheet.getRange(rowIdx, 11).setValue(String(data.currency).toUpperCase());

  appendCashAudit_('UPDATE', sheetName, rowIdx, before, data, data.adminUser);

  return { message: 'Recibo atualizado' };
}

/**
 * v5.22: Deleta linha do Cash Transfer Management.
 */
function deleteCashRequest_(data) {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = ss.getSheetByName(CONFIG.cashTransferSheet);
  if (!sheet) throw new Error('Aba não encontrada');

  const rowIdx = parseInt(data.rowIdx, 10);
  if (!rowIdx || rowIdx < 11) throw new Error('rowIdx inválido');

  const oldRow = validateCashRow_(sheet, rowIdx, data.expectedDriver, data.expectedDate, 0, 3);
  if (!oldRow) throw new Error('Linha foi modificada por outro usuário. Recarregue a página e tente novamente.');

  const before = {
    driverName: oldRow[0],
    country: oldRow[1],
    usdAmount: oldRow[2],
    dateRequest: oldRow[3],
    reason: oldRow[5],
    status: oldRow[7],
    localAmount: oldRow[9],   // v5.85: J (antes lia L = e-mail)
    driverEmail: oldRow[11],
  };

  // Loga ANTES de deletar (senão perde a info)
  appendCashAudit_('DELETE', CONFIG.cashTransferSheet, rowIdx, before, null, data.adminUser);

  sheet.deleteRow(rowIdx);

  return { message: 'Pedido deletado' };
}

/**
 * v5.22: Deleta linha do Cash Receipts (BR ou HC).
 */
function deleteCashReceipt_(data) {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheetName = data.source === 'BR' ? CONFIG.cashReceiptsBrSheet : CONFIG.cashReceiptsHcSheet;
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) throw new Error('Aba não encontrada: ' + sheetName);

  const rowIdx = parseInt(data.rowIdx, 10);
  if (!rowIdx || rowIdx < 2) throw new Error('rowIdx inválido');

  const oldRow = validateCashRow_(sheet, rowIdx, data.expectedDriver, data.expectedDate, 2, 0);
  if (!oldRow) throw new Error('Linha foi modificada por outro usuário. Recarregue a página e tente novamente.');

  const before = {
    timestamp: oldRow[0],
    driverEmail: oldRow[1],
    driverName: oldRow[2],
    category: oldRow[3],
    localAmount: oldRow[5],
    currency: oldRow[10],
  };

  appendCashAudit_('DELETE', sheetName, rowIdx, before, null, data.adminUser);

  sheet.deleteRow(rowIdx);

  return { message: 'Recibo deletado' };
}


function getDriverInfo_(email, name) {
  const all = getHrValues_();   // v5.98: Mastersheet RH (LATAM + NA), fallback HR da Mastersheet
  if (all.length < 2) return null;

  const headers = all[0];
  const findCol = (...names) => {
    for (let i = 0; i < headers.length; i++) {
      const h = String(headers[i] || '').trim().toLowerCase();
      for (const n of names) if (h === n.toLowerCase()) return i;
    }
    return -1;
  };

  const idxName = hrNameCol_(headers);
  const idxEmail = findCol('Corporate E-mail', 'Email', 'Driver Email');
  const idxCountry = findCol('Country');
  const idxStatus = findCol('Situation', 'Status');
  const idxPhone = findCol('Phone Number', 'Phone');
  const idxJoining = findCol('Joining Date/Renovation Date', 'Joining Date', 'First Joining Date');
  const idxRate = findCol('Per Hour Salary (USD)', 'Salary');

  if (idxName < 0 || idxEmail < 0) return null;

  const data = all.slice(1);
  const emailLower = (email || '').toLowerCase();
  const nameLower = (name || '').toLowerCase();

  let found = null;
  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    const rEmail = String(row[idxEmail] || '').trim().toLowerCase();
    const rName = String(row[idxName] || '').trim().toLowerCase();
    if ((emailLower && rEmail === emailLower) || (nameLower && rName === nameLower)) {
      found = row;
      break;
    }
  }

  if (!found) return null;

  // Pega base também
  const driverEmail = String(found[idxEmail] || '').trim();
  let base = null;
  try {
    base = getDriverBase(driverEmail);
  } catch (e) { /* ignore */ }

  return {
    name: String(found[idxName] || '').trim(),
    email: driverEmail,
    country: String(found[idxCountry] || '').trim(),
    status: idxStatus >= 0 ? String(found[idxStatus] || '').trim() : '',
    phone: idxPhone >= 0 ? String(found[idxPhone] || '').trim() : '',
    joiningDate: idxJoining >= 0 && found[idxJoining]
      ? Utilities.formatDate(new Date(found[idxJoining]), 'America/Sao_Paulo', 'yyyy-MM-dd')
      : '',
    hourlyRate: idxRate >= 0 ? safeNumber(found[idxRate]) : null,
    base: base,
  };
}


function saveCashRequest_(data) {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = ss.getSheetByName(CONFIG.cashTransferSheet);
  if (!sheet) {
    throw new Error('Aba "' + CONFIG.cashTransferSheet + '" não encontrada');
  }

  const now = new Date();
  const localAmount = safeNumber(data.localAmount);
  const currency = String(data.currency || '').toUpperCase();
  const conv = convertToUsd_(localAmount, currency);
  const usdAmount = conv.usdAmount;
  const rate = conv.rate;

  const neededBy = data.neededByDate ? new Date(data.neededByDate + 'T12:00:00') : '';

  // v2.1: upload opcional (orçamento, foto, nota proforma)
  let attachmentUrl = '';
  if (data.attachmentBase64) {
    try {
      attachmentUrl = uploadReceiptToDrive_(data.attachmentBase64, data.attachmentFilename, data.driverName);
    } catch (e) {
      Logger.log('Erro upload anexo: ' + e);
    }
  }

  // Estrutura ATUAL da aba Cash Transfer Management (re-verificada com user em 2026-05-15):
  //   A: Beneficiary's Full Name | B: Country | C: Amount (USD) | D: Date of Request | E: Date of Payment/Needed by
  //   F: Reason for deposit | G: Responsible | H: Status (validation strict: Requested/Cancelled/Finished/Delayed/In Process)
  //   I: Fee USD | J: Local Amount Received (Estimated) | K: Personal E-mail | L: Corporate E-mail
  //   M: Month (MM/YYYY) | N: (vazio)
  //   O: Category | P: Location Address | Q: Location Lat | R: Location Lng | S: Location Method
  //   T: Attachment URL
  const monthStr = Utilities.formatDate(now, 'America/Sao_Paulo', 'MM/yyyy');

  const row = new Array(20).fill('');
  row[0] = data.driverName || '';                                                    // A: Beneficiary
  row[1] = data.country || '';                                                       // B: Country
  row[2] = usdAmount !== null ? usdAmount : '';                                      // C: Amount (USD)
  row[3] = now;                                                                      // D: Date of Request
  row[4] = neededBy;                                                                 // E: Date of Payment/Needed by
  row[5] = data.reason || '';                                                        // F: Reason for deposit
  row[6] = '';                                                                       // G: Responsible (preenchido manualmente depois)
  row[7] = 'Requested';                                                              // H: Status — só aceita Requested/Cancelled/Finished/Delayed/In Process
  row[8] = '';                                                                       // I: Fee USD (vazio — não temos info)
  row[9] = localAmount;                                                              // J: Local Amount Received (Estimated)
  row[10] = '';                                                                      // K: Personal E-mail (vazio — não temos)
  row[11] = data.driverEmail || '';                                                  // L: Corporate E-mail
  row[12] = monthStr;                                                                // M: Month (MM/YYYY)
  row[13] = '';                                                                      // N: (vazio na planilha)
  row[14] = data.category || '';                                                     // O: Category
  row[15] = data.locationAddress || '';                                              // P: Location Address
  row[16] = data.locationLat !== null && data.locationLat !== undefined ? data.locationLat : '';  // Q: Location Lat
  row[17] = data.locationLng !== null && data.locationLng !== undefined ? data.locationLng : '';  // R: Location Lng
  row[18] = data.locationMethod || '';                                               // S: Location Method
  row[19] = attachmentUrl;                                                           // T: Attachment URL

  // v5.20: insere no topo (linha 11), não no fim
  // A aba Cash Transfer Management tem header em L9-L10 ("Transactions History")
  // e dados começam em L11 com mais recente em cima.
  insertRowAt_(sheet, 11, row);

  // Notifica por email
  try {
    sendCashNotificationEmail_('request', {
      driverName: data.driverName,
      driverEmail: data.driverEmail,
      country: data.country,
      localAmount: localAmount,
      currency: currency,
      usdAmount: usdAmount,
      reason: data.reason,
      neededByDate: data.neededByDate,
      notes: data.notes,
      category: data.category,
      locationAddress: data.locationAddress,
      locationLat: data.locationLat,
      locationLng: data.locationLng,
      locationMethod: data.locationMethod,      // v2
      fileUrl: attachmentUrl,                   // v2.1: anexo (orçamento/foto)
    });
  } catch (e) {
    Logger.log('Aviso: erro ao enviar email de notificação: ' + e);
  }

  Logger.log('Cash request salvo: ' + data.driverName + ' ' + currency + ' ' + localAmount);
  return {
    message: 'Pedido registrado',
    usdAmount: usdAmount,
    fileUrl: attachmentUrl,
  };
}

/**
 * Salva um recibo de gasto (driver justificando gasto, com upload de foto).
 * Vai pra Cash Receipts BR (se Brasil) ou HC (resto LATAM).
 *
 * Espera:
 *   driverName, driverEmail, country, category, paymentDate ('yyyy-MM-dd'),
 *   localAmount, currency, establishment, notes (opcional),
 *   hotelDates (opcional, pra categoria Hotel),
 *   receiptBase64 (opcional, "data:image/...;base64,..."), receiptFilename
 */
function saveCashReceipt_(data) {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);

  // Decide aba pelo país
  const country = String(data.country || '').toLowerCase();
  const isBrazil = country === 'brazil' || country === 'brasil';
  const sheetName = isBrazil ? CONFIG.cashReceiptsBrSheet : CONFIG.cashReceiptsHcSheet;
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    throw new Error('Aba "' + sheetName + '" não encontrada');
  }

  ensureCashReceiptsExtraColumns_(sheet);

  const now = new Date();
  const localAmount = safeNumber(data.localAmount);
  const currency = String(data.currency || '').toUpperCase();
  const conv = convertToUsd_(localAmount, currency);
  const usdAmount = conv.usdAmount;
  const rate = conv.rate;

  // Upload do recibo se enviado
  let fileUrl = '';
  if (data.receiptBase64) {
    try {
      fileUrl = uploadReceiptToDrive_(data.receiptBase64, data.receiptFilename, data.driverName);
    } catch (e) {
      Logger.log('Erro upload recibo: ' + e);
    }
  }

  // Data de pagamento como Date object (não string)
  const paymentDate = data.paymentDate ? new Date(data.paymentDate + 'T12:00:00') : '';

  // Estrutura (idêntica entre BR e HC):
  //   A: Timestamp | B: Email | C: Nome | D: Categoria | E: Quando? | F: Quanto? |
  //   G: Estabelecimento | H: Observação | I: Hotel dates | J: Recibo (link Drive) |
  //   K: Currency (extra) | L: Local Amount (extra) | M: USD Amount (extra) | N: USD Rate Used (extra)
  // Nota: F (Quanto?) recebe o valor LOCAL (igual aos forms hoje fazem) — pra histórico ficar consistente
  const row = [
    now,                         // A: Timestamp
    data.driverEmail || '',      // B: Email
    data.driverName || '',       // C: Nome
    data.category || '',         // D: Categoria
    paymentDate,                 // E: Quando?
    localAmount,                 // F: Quanto? (valor local)
    data.establishment || '',    // G: Estabelecimento
    data.notes || '',            // H: Observação
    data.hotelDates || '',       // I: Datas hotel
    fileUrl,                     // J: Recibo (link Drive)
    currency,                    // K: Currency
    localAmount,                 // L: Local Amount (duplicado, mas explícito)
    usdAmount !== null ? usdAmount : '',  // M: USD Amount
    rate !== null ? rate : '',   // N: USD Rate Used
  ];

  // v5.20: insere no topo (linha 2), não no fim
  // Cash Receipts BR/HC têm header em L1 e dados começam em L2 com mais recente em cima.
  insertRowAt_(sheet, 2, row);

  // Notifica por email
  try {
    sendCashNotificationEmail_('receipt', {
      driverName: data.driverName,
      driverEmail: data.driverEmail,
      country: data.country,
      category: data.category,
      establishment: data.establishment,
      localAmount: localAmount,
      currency: currency,
      usdAmount: usdAmount,
      paymentDate: data.paymentDate,
      notes: data.notes,
      fileUrl: fileUrl,
      sheetName: sheetName,
    });
  } catch (e) {
    Logger.log('Aviso: erro ao enviar email de notificação: ' + e);
  }

  Logger.log('Cash receipt salvo: ' + data.driverName + ' ' + currency + ' ' + localAmount + ' (' + sheetName + ')');
  return {
    message: 'Recibo registrado',
    usdAmount: usdAmount,
    fileUrl: fileUrl,
  };
}

/**
 * Envia email de notificação ao Ops Lead quando rola um cash request ou receipt.
 */
function sendCashNotificationEmail_(type, data) {
  if (!EMAIL_CONFIG.cashRecipients) return;

  const isRequest = type === 'request';
  const tz = 'America/Sao_Paulo';
  const today = Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy HH:mm');

  const usdStr = data.usdAmount !== null && data.usdAmount !== undefined
    ? `USD ${data.usdAmount.toFixed(2)}`
    : 'USD ?';

  const subject = isRequest
    ? `💰 [Cash Request] ${data.driverName} (${data.country}) — ${data.currency} ${data.localAmount} = ${usdStr}`
    : `🧾 [Cash Receipt] ${data.driverName} (${data.country}) — ${data.category}: ${data.currency} ${data.localAmount} = ${usdStr}`;

  let html = `<div style="font-family:Arial,sans-serif;max-width:560px;">
    <div style="background:#1E3A5F;color:white;padding:14px 20px;border-radius:6px 6px 0 0;">
      <h2 style="margin:0;font-size:18px;">${isRequest ? '💰 Novo pedido de dinheiro' : '🧾 Novo recibo enviado'}</h2>
      <div style="font-size:12px;opacity:0.9;margin-top:4px;">${today}</div>
    </div>
    <div style="background:#fff;border:1px solid #ddd;border-top:none;padding:18px 20px;border-radius:0 0 6px 6px;">
      <table style="width:100%;font-size:13px;">
        <tr><td style="padding:6px 0;color:#64748B;width:120px;">Driver:</td><td><strong>${escapeHtml_(data.driverName)}</strong></td></tr>
        <tr><td style="padding:6px 0;color:#64748B;">Email:</td><td>${escapeHtml_(data.driverEmail)}</td></tr>
        <tr><td style="padding:6px 0;color:#64748B;">País:</td><td>${escapeHtml_(data.country)}</td></tr>`;

  if (isRequest) {
    html += `
        <tr><td style="padding:6px 0;color:#64748B;">Motivo:</td><td><strong>${escapeHtml_(data.reason)}</strong></td></tr>`;

    // v2: categoria (só Operational tem)
    if (data.category) {
      html += `<tr><td style="padding:6px 0;color:#64748B;">Categoria:</td><td><strong>${escapeHtml_(data.category)}</strong></td></tr>`;
    }

    html += `
        <tr><td style="padding:6px 0;color:#64748B;">Valor pedido:</td><td style="font-size:16px;"><strong>${data.currency} ${data.localAmount}</strong> ≈ <strong style="color:#16A34A;">${usdStr}</strong></td></tr>
        <tr><td style="padding:6px 0;color:#64748B;">Precisa até:</td><td><strong>${data.neededByDate || '—'}</strong></td></tr>`;

    // v2: localização (só Operational tem)
    if (data.locationAddress || data.locationLat) {
      const methodEmoji = data.locationMethod === 'gps' ? '📍' : '✍';
      const mapsLink = (data.locationLat && data.locationLng)
        ? ` (<a href="https://www.google.com/maps?q=${data.locationLat},${data.locationLng}" style="color:#5BA0DC;">ver no mapa</a>)`
        : '';
      html += `<tr><td style="padding:6px 0;color:#64748B;">${methodEmoji} Localização:</td><td>${escapeHtml_(data.locationAddress || '')}${mapsLink}</td></tr>`;
    }

    // v2.1: anexo opcional (orçamento, foto do problema, etc) — só mostra se tiver
    if (data.fileUrl) {
      html += `<tr><td style="padding:6px 0;color:#64748B;">📎 Comprovante:</td><td><a href="${data.fileUrl}" style="color:#5BA0DC;">Ver anexo</a></td></tr>`;
    }
  } else {
    html += `
        <tr><td style="padding:6px 0;color:#64748B;">Categoria:</td><td><strong>${escapeHtml_(data.category)}</strong></td></tr>
        <tr><td style="padding:6px 0;color:#64748B;">Estabelecimento:</td><td>${escapeHtml_(data.establishment || '—')}</td></tr>
        <tr><td style="padding:6px 0;color:#64748B;">Valor:</td><td style="font-size:16px;"><strong>${data.currency} ${data.localAmount}</strong> ≈ <strong style="color:#16A34A;">${usdStr}</strong></td></tr>
        <tr><td style="padding:6px 0;color:#64748B;">Data pagamento:</td><td>${data.paymentDate || '—'}</td></tr>`;
    if (data.fileUrl) {
      html += `<tr><td style="padding:6px 0;color:#64748B;">Recibo:</td><td><a href="${data.fileUrl}" style="color:#5BA0DC;">📎 Ver foto</a></td></tr>`;
    } else {
      html += `<tr><td style="padding:6px 0;color:#DC2626;">⚠ Recibo:</td><td style="color:#DC2626;">Não enviado</td></tr>`;
    }
  }

  if (data.notes) {
    html += `<tr><td style="padding:6px 0;color:#64748B;vertical-align:top;">Observações:</td><td style="white-space:pre-wrap;">${escapeHtml_(data.notes)}</td></tr>`;
  }

  html += `
      </table>
      <div style="margin-top:16px;padding-top:14px;border-top:1px solid #eee;font-size:11px;color:#94A3B8;">
        Registrado automaticamente em ${isRequest ? CONFIG.cashTransferSheet : (data.sheetName || 'Cash Receipts')}.
      </div>
    </div>
  </div>`;

  // v5.28: trocado de GmailApp pra MailApp. GmailApp precisava de scope
  // (gmail.send) que nunca foi autorizado depois do deploy — falhava silenciosamente
  // dentro do try/catch silencioso de saveCashRequest_. MailApp usa scope
  // script.send_mail que ja esta autorizado (emails diarios funcionam com ele).
  // Trade-off: perde header 'Importance: High' (so afetava marca "Importante" no Outlook).
  MailApp.sendEmail({
    to: EMAIL_CONFIG.cashRecipients,
    subject: subject,
    htmlBody: html,
  });
}

/**
 * Helper de escape HTML pros emails.
 */
function escapeHtml_(s) {
  if (!s) return '';
  return String(s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}


// ================================================================
// v5.85: RESUMO SEMANAL DE CASH — pedidos de dinheiro + recibos (reembolsos)
// ================================================================
//
// Toda segunda (EMAIL_CONFIG.cashDigestHour, hora de SP) manda pra
// EMAIL_CONFIG.cashDigestRecipients um resumão da semana ANTERIOR
// (seg 00:00 → dom 23:59:59, hora de SP), agrupado país → motorista.
// Mesma fonte dos emails individuais (sendCashNotificationEmail_):
//   - Cash Transfer Management (pedidos) — SÓ os enviados pelo app (cash.html).
//     Lançamentos do admin (salário/reembolso mensal em lote) entram com data
//     sem hora (00:00:00 no fuso da planilha) e ficam de fora: não são "pedidos".
//   - Cash Receipts BR + HC (recibos de gasto = reembolsos)
// Email em inglês: o Santhosh (Aceolution) não lê pt/es.
//
// Rodar 1x no editor:  setupWeeklyCashDigest()  → manda o da semana passada
//                      AGORA pros destinatários + instala o gatilho de segunda.
// Teste só pro Lucas:  previewWeeklyCashDigest()
// Reenviar um período: sendCashDigestFor('2026-11-02', '2026-11-08')

const CASH_DIGEST_COUNTRIES = {
  argentina: { name: 'Argentina', flag: '🇦🇷' },
  brazil: { name: 'Brazil', flag: '🇧🇷' }, brasil: { name: 'Brazil', flag: '🇧🇷' },
  chile: { name: 'Chile', flag: '🇨🇱' },
  colombia: { name: 'Colombia', flag: '🇨🇴' },
  mexico: { name: 'Mexico', flag: '🇲🇽' },
  peru: { name: 'Peru', flag: '🇵🇪' },
};

// Categorias gravadas pelo cash.html (pt/es) → rótulo em inglês pro resumo
const CASH_DIGEST_CATEGORY_EN = {
  'alimentação': 'Meals', 'alimentacao': 'Meals', 'comida': 'Meals',
  'pedágio': 'Tolls', 'pedagio': 'Tolls', 'peajes': 'Tolls', 'peaje': 'Tolls',
  'combustível': 'Fuel', 'combustivel': 'Fuel', 'combustible': 'Fuel',
  'estacionamento': 'Parking', 'estacionamiento': 'Parking',
  'hotel': 'Hotel',
  'manutenção do carro': 'Car maintenance', 'reparo del vehículo': 'Car maintenance',
  'outros': 'Other', 'otros': 'Other',
};

const CASH_DIGEST_REASON_EN = {
  'salary': 'Salary advance',
  'operational spends': 'Operational spends',
};

/** Trigger handler (segunda): resumo da semana passada pros destinatários. */
function sendWeeklyCashDigest() {
  return sendCashDigest_(EMAIL_CONFIG.cashDigestRecipients, cashDigestLastWeek_());
}

/** Teste: mesmo email da semana passada, mas só pro Lucas. */
function previewWeeklyCashDigest() {
  return sendCashDigest_(EMAIL_CONFIG.recipients, cashDigestLastWeek_());
}

/** Reenvio manual de um período qualquer ('yyyy-MM-dd', inclusive). */
function sendCashDigestFor(startStr, endStr) {
  return sendCashDigest_(EMAIL_CONFIG.cashDigestRecipients, { start: startStr, end: endStr });
}

/** Instala o gatilho de segunda (remove duplicata antes). */
function installWeeklyCashDigestTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'sendWeeklyCashDigest')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sendWeeklyCashDigest')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.MONDAY)
    .atHour(EMAIL_CONFIG.cashDigestHour)
    .inTimezone('America/Sao_Paulo')
    .create();
  Logger.log('[Cash Digest] gatilho instalado: toda segunda às ' + EMAIL_CONFIG.cashDigestHour + 'h (SP) → ' + EMAIL_CONFIG.cashDigestRecipients);
}

/** Rodar UMA vez: instala o gatilho e já manda o da semana passada. */
function setupWeeklyCashDigest() {
  installWeeklyCashDigestTrigger();
  return sendWeeklyCashDigest();
}

function sendCashDigest_(to, range) {
  const digest = collectCashDigest_(range.start, range.end);
  const mail = buildCashDigestEmail_(digest);
  MailApp.sendEmail({ to: to, subject: mail.subject, htmlBody: mail.html, name: 'Aceolution LATAM' });
  Logger.log('[Cash Digest] enviado pra ' + to + ' — ' + range.start + ' → ' + range.end
    + ' · ' + digest.items.length + ' itens · USD ' + digest.totalUsd.toFixed(2));
  return { to: to, start: range.start, end: range.end, items: digest.items.length, totalUsd: digest.totalUsd };
}

/** Semana passada (seg→dom) em hora de SP, como 'yyyy-MM-dd'. */
function cashDigestLastWeek_() {
  const todayStr = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyy-MM-dd');
  const today = new Date(todayStr + 'T12:00:00Z');   // meio-dia UTC: sem virar o dia por fuso
  const sinceMonday = (today.getUTCDay() + 6) % 7;   // seg=0 … dom=6
  const thisMonday = today.getTime() - sinceMonday * 86400000;
  const iso = ms => new Date(ms).toISOString().slice(0, 10);
  return { start: iso(thisMonday - 7 * 86400000), end: iso(thisMonday - 86400000) };
}

/**
 * Junta pedidos + recibos do período num formato só ({kind, ts, country, driver, ...}).
 * Lê via getCashTransactions_ com folga de 1 dia (os limites dele são no fuso do
 * script) e recorta exato pelos timestamps, que já vêm formatados em hora de SP.
 */
function collectCashDigest_(startStr, endStr) {
  const shift = (s, days) => new Date(new Date(s + 'T12:00:00Z').getTime() + days * 86400000).toISOString().slice(0, 10);
  const tx = getCashTransactions_(shift(startStr, -1), shift(endStr, 1));
  const lo = startStr + ' 00:00:00';
  const hi = endStr + ' 23:59:59';
  const inRange = s => !!s && s >= lo && s <= hi;
  const countryOf = c => {
    const key = String(c || '').trim().toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '');
    return CASH_DIGEST_COUNTRIES[key] || { name: String(c || '').trim() || 'No country', flag: '🌎' };
  };
  const catEn = c => CASH_DIGEST_CATEGORY_EN[String(c || '').trim().toLowerCase()] || String(c || '').trim();

  const items = [];
  tx.requests.forEach(r => {
    if (!inRange(r.dateRequest)) return;
    if (r.dateRequest.slice(11) === '00:00:00') return;  // lançamento do admin, não é pedido do app
    const c = countryOf(r.country);
    const reason = CASH_DIGEST_REASON_EN[String(r.reason || '').trim().toLowerCase()] || r.reason || 'Request';
    items.push({
      kind: 'request', ts: r.dateRequest, country: c.name, flag: c.flag, driver: r.driverName,
      label: r.category ? reason + ' · ' + catEn(r.category) : reason,
      detail: r.locationAddress || '',
      localAmount: r.localAmount || 0, currency: r.currency || '',
      usdAmount: r.usdAmount > 0 ? r.usdAmount : null,
      status: r.status || 'Requested', neededBy: r.dateNeeded || '',
      link: r.attachmentUrl || '',
    });
  });
  tx.receipts.forEach(r => {
    if (!inRange(r.timestamp)) return;
    const c = countryOf(r.country);
    items.push({
      kind: 'receipt', ts: r.timestamp, country: c.name, flag: c.flag, driver: r.driverName,
      label: catEn(r.category) || 'Expense',
      detail: [r.establishment, r.hotelDates, r.notes].filter(Boolean).join(' · '),
      localAmount: r.localAmount || 0, currency: r.currency || '',
      usdAmount: r.usdAmount !== null && r.usdAmount !== undefined && r.usdAmount > 0 ? r.usdAmount : null,
      paidOn: r.paymentDate || '',
      link: r.receiptUrl || '',
    });
  });

  const totalUsd = items.reduce((s, i) => s + (i.usdAmount || 0), 0);
  return { start: startStr, end: endStr, items: items, totalUsd: totalUsd };
}

/** Monta subject + HTML do resumo (tabelas + estilo inline, pra Gmail/Outlook). */
function buildCashDigestEmail_(d) {
  const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const DAYS = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
  const ymd = s => { const p = String(s).slice(0, 10).split('-').map(Number); return { y: p[0], m: p[1], d: p[2] }; };
  const shortDate = s => { if (!s) return ''; const x = ymd(s); return MONTHS[x.m - 1] + ' ' + x.d; };
  const dayLabel = s => {
    const x = ymd(s);
    return DAYS[new Date(Date.UTC(x.y, x.m - 1, x.d, 12)).getUTCDay()] + ', ' + MONTHS[x.m - 1] + ' ' + x.d;
  };
  const num = (n, dec) => {
    const parts = Math.abs(n).toFixed(dec).split('.');
    return (n < 0 ? '-' : '') + parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, ',') + (parts[1] ? '.' + parts[1] : '');
  };
  const usd = n => 'USD ' + num(n || 0, 2);
  const local = i => i.localAmount > 0
    ? (i.currency ? i.currency + ' ' : '') + num(i.localAmount, Number.isInteger(i.localAmount) ? 0 : 2)
    : '—';
  const esc = escapeHtml_;
  const s = { start: ymd(d.start), end: ymd(d.end) };
  const period = s.start.m === s.end.m
    ? MONTHS[s.start.m - 1] + ' ' + s.start.d + '–' + s.end.d + ', ' + s.end.y
    : MONTHS[s.start.m - 1] + ' ' + s.start.d + ' – ' + MONTHS[s.end.m - 1] + ' ' + s.end.d + ', ' + s.end.y;

  const requests = d.items.filter(i => i.kind === 'request');
  const receipts = d.items.filter(i => i.kind === 'receipt');
  const sumUsd = list => list.reduce((t, i) => t + (i.usdAmount || 0), 0);

  // país → motorista
  const countries = {};
  d.items.forEach(i => {
    const c = countries[i.country] || (countries[i.country] = { name: i.country, flag: i.flag, drivers: {}, items: [] });
    c.items.push(i);
    const key = String(i.driver || '').trim().toLowerCase();
    const dr = c.drivers[key] || (c.drivers[key] = { name: i.driver || '—', items: [] });
    dr.items.push(i);
  });
  const countryList = Object.keys(countries).map(k => countries[k])
    .sort((a, b) => sumUsd(b.items) - sumUsd(a.items) || a.name.localeCompare(b.name));
  const driverCount = countryList.reduce((t, c) => t + Object.keys(c.drivers).length, 0);

  const subject = d.items.length
    ? `💰 LATAM weekly cash summary · ${period} · ${usd(d.totalUsd)} (${requests.length} request${requests.length === 1 ? '' : 's'}, ${receipts.length} receipt${receipts.length === 1 ? '' : 's'})`
    : `💰 LATAM weekly cash summary · ${period} · nothing submitted`;

  const C = { primary: '#2C5282', dark: '#1A365D', accent: '#4A9FE0', ink: '#1E293B', muted: '#64748B', line: '#E2E8F0', soft: '#F8FAFC' };
  const th = (label, align) => `<th style="text-align:${align || 'left'};font-size:11px;font-weight:600;color:${C.muted};text-transform:uppercase;letter-spacing:.04em;padding:8px 10px;border-bottom:1px solid ${C.line};">${label}</th>`;
  const kpi = (label, value, sub) => `<td style="width:25%;padding:12px 14px;background:${C.soft};border:1px solid ${C.line};border-radius:6px;vertical-align:top;">
      <div style="font-size:11px;color:${C.muted};text-transform:uppercase;letter-spacing:.04em;">${label}</div>
      <div style="font-size:20px;font-weight:700;color:${C.ink};margin-top:4px;">${value}</div>
      <div style="font-size:12px;color:${C.muted};margin-top:2px;">${sub}</div></td>`;
  const badge = kind => kind === 'request'
    ? `<span style="display:inline-block;padding:2px 7px;border-radius:10px;background:#DBEAFE;color:#1E40AF;font-size:11px;font-weight:600;">Request</span>`
    : `<span style="display:inline-block;padding:2px 7px;border-radius:10px;background:#DCFCE7;color:#166534;font-size:11px;font-weight:600;">Receipt</span>`;

  let html = `<div style="font-family:Arial,Helvetica,sans-serif;max-width:720px;margin:0 auto;color:${C.ink};">
  <div style="background:${C.primary};color:#fff;padding:18px 22px;border-radius:8px 8px 0 0;">
    <div style="font-size:11px;letter-spacing:.08em;text-transform:uppercase;opacity:.85;">Aceolution · Street View LATAM</div>
    <div style="font-size:21px;font-weight:700;margin-top:4px;">Weekly cash summary · ${period}</div>
    <div style="font-size:13px;opacity:.9;margin-top:4px;">Money requests and expense receipts (reimbursements) submitted by drivers, by country and driver.</div>
  </div>
  <div style="background:#fff;border:1px solid ${C.line};border-top:none;padding:20px 22px;border-radius:0 0 8px 8px;">`;

  if (!d.items.length) {
    html += `<p style="font-size:14px;color:${C.muted};margin:6px 0 12px;">No money requests or expense receipts were submitted this week.</p>`;
  } else {
    // ---- Big numbers
    html += `<table role="presentation" cellspacing="6" cellpadding="0" style="width:100%;border-collapse:separate;margin:0 -6px 14px;"><tr>
      ${kpi('Total', usd(d.totalUsd), d.items.length + ' submissions')}
      ${kpi('Money requests', String(requests.length), usd(sumUsd(requests)))}
      ${kpi('Expense receipts', String(receipts.length), usd(sumUsd(receipts)))}
      ${kpi('Drivers', String(driverCount), countryList.length + (countryList.length === 1 ? ' country' : ' countries'))}
    </tr></table>`;

    // ---- Por país
    html += `<div style="font-size:15px;font-weight:700;color:${C.dark};margin:8px 0 6px;">By country</div>
    <table cellspacing="0" cellpadding="0" style="width:100%;border-collapse:collapse;font-size:13px;margin-bottom:18px;">
      <tr>${th('Country')}${th('Drivers', 'right')}${th('Requests', 'right')}${th('Receipts', 'right')}${th('Total', 'right')}</tr>`;
    countryList.forEach(c => {
      const rq = c.items.filter(i => i.kind === 'request');
      const rc = c.items.filter(i => i.kind === 'receipt');
      html += `<tr>
        <td style="padding:8px 10px;border-bottom:1px solid ${C.line};">${c.flag} <strong>${esc(c.name)}</strong></td>
        <td style="padding:8px 10px;border-bottom:1px solid ${C.line};text-align:right;">${Object.keys(c.drivers).length}</td>
        <td style="padding:8px 10px;border-bottom:1px solid ${C.line};text-align:right;">${rq.length ? rq.length + ' · ' + usd(sumUsd(rq)) : '—'}</td>
        <td style="padding:8px 10px;border-bottom:1px solid ${C.line};text-align:right;">${rc.length ? rc.length + ' · ' + usd(sumUsd(rc)) : '—'}</td>
        <td style="padding:8px 10px;border-bottom:1px solid ${C.line};text-align:right;font-weight:700;">${usd(sumUsd(c.items))}</td>
      </tr>`;
    });
    html += `</table>`;

    // ---- Pontos de atenção
    const openReq = requests.filter(i => !/finished|cancel/i.test(i.status));
    const noAmount = requests.filter(i => !i.usdAmount && !(i.localAmount > 0));
    const noPhoto = receipts.filter(i => !i.link);
    const noUsd = d.items.filter(i => !i.usdAmount && i.localAmount > 0);
    const notes = [];
    if (openReq.length) notes.push(`<strong>${openReq.length} money request${openReq.length === 1 ? '' : 's'} still open</strong>: `
      + openReq.map(i => `${esc(i.driver)} (${esc(i.country)}, ${i.usdAmount ? usd(i.usdAmount) : 'no amount'}${i.neededBy ? ', needed by ' + shortDate(i.neededBy) : ''}, ${esc(i.status)})`).join('; '));
    if (noAmount.length) notes.push(`<strong>${noAmount.length} request${noAmount.length === 1 ? '' : 's'} without an amount</strong>: ` + noAmount.map(i => esc(i.driver)).join(', '));
    if (noPhoto.length) notes.push(`<strong>${noPhoto.length} receipt${noPhoto.length === 1 ? '' : 's'} without a photo</strong>: `
      + noPhoto.map(i => `${esc(i.driver)} (${esc(i.label)}, ${local(i)})`).join('; '));
    if (noUsd.length) notes.push(`<strong>${noUsd.length} item${noUsd.length === 1 ? '' : 's'} without USD conversion</strong> (not counted in the USD totals)`);
    if (notes.length) {
      html += `<div style="background:#FFFBEB;border:1px solid #FDE68A;border-radius:6px;padding:12px 14px;margin-bottom:20px;font-size:13px;line-height:1.5;">
        <div style="font-weight:700;color:#92400E;margin-bottom:4px;">Needs attention</div>
        ${notes.map(n => `<div style="margin-top:4px;">• ${n}</div>`).join('')}
      </div>`;
    }

    // ---- Detalhe: país → motorista → itens
    countryList.forEach(c => {
      const byCat = {};
      c.items.forEach(i => { const k = i.kind === 'request' ? 'Requests' : i.label; byCat[k] = (byCat[k] || 0) + (i.usdAmount || 0); });
      const catLine = Object.keys(byCat).sort((a, b) => byCat[b] - byCat[a]).map(k => esc(k) + ' ' + usd(byCat[k])).join(' · ');
      const drivers = Object.keys(c.drivers).map(k => c.drivers[k])
        .sort((a, b) => sumUsd(b.items) - sumUsd(a.items) || a.name.localeCompare(b.name));

      html += `<div style="margin:22px 0 4px;padding-bottom:6px;border-bottom:2px solid ${C.primary};">
        <span style="font-size:17px;font-weight:700;color:${C.dark};">${c.flag} ${esc(c.name)}</span>
        <span style="float:right;font-size:15px;font-weight:700;color:${C.dark};">${usd(sumUsd(c.items))}</span>
      </div>
      <div style="font-size:12px;color:${C.muted};margin-bottom:8px;">${catLine}</div>
      <table cellspacing="0" cellpadding="0" style="width:100%;border-collapse:collapse;font-size:12.5px;">
        <tr>${th('Date')}${th('Type')}${th('Details')}${th('Amount', 'right')}${th('USD', 'right')}${th('File', 'center')}</tr>`;

      drivers.forEach(dr => {
        const nRq = dr.items.filter(i => i.kind === 'request').length;
        const nRc = dr.items.length - nRq;
        const counts = [nRq ? nRq + ' request' + (nRq === 1 ? '' : 's') : '', nRc ? nRc + ' receipt' + (nRc === 1 ? '' : 's') : ''].filter(Boolean).join(' · ');
        html += `<tr><td colspan="6" style="padding:9px 10px;background:#EEF4FB;border-bottom:1px solid ${C.line};">
          <strong>${esc(dr.name)}</strong> <span style="color:${C.muted};">· ${counts}</span>
          <span style="float:right;font-weight:700;">${usd(sumUsd(dr.items))}</span></td></tr>`;
        dr.items.slice().sort((a, b) => a.ts.localeCompare(b.ts)).forEach(i => {
          const extra = i.kind === 'request'
            ? [i.neededBy ? 'Needed by ' + shortDate(i.neededBy) : '', 'Status: ' + esc(i.status), esc(i.detail)].filter(Boolean).join(' · ')
            : [i.paidOn ? 'Paid ' + shortDate(i.paidOn) : '', esc(i.detail)].filter(Boolean).join(' · ');
          const file = i.link
            ? `<a href="${esc(i.link)}" style="color:${C.accent};text-decoration:none;">View</a>`
            : (i.kind === 'receipt' ? `<span style="color:#DC2626;">Missing</span>` : `<span style="color:${C.muted};">—</span>`);
          html += `<tr>
            <td style="padding:7px 10px;border-bottom:1px solid ${C.line};white-space:nowrap;color:${C.muted};vertical-align:top;">${dayLabel(i.ts)}</td>
            <td style="padding:7px 10px;border-bottom:1px solid ${C.line};vertical-align:top;">${badge(i.kind)}</td>
            <td style="padding:7px 10px;border-bottom:1px solid ${C.line};vertical-align:top;"><strong>${esc(i.label)}</strong>${extra ? `<div style="color:${C.muted};font-size:11.5px;margin-top:2px;">${extra}</div>` : ''}</td>
            <td style="padding:7px 10px;border-bottom:1px solid ${C.line};text-align:right;white-space:nowrap;vertical-align:top;">${local(i)}</td>
            <td style="padding:7px 10px;border-bottom:1px solid ${C.line};text-align:right;white-space:nowrap;vertical-align:top;font-weight:600;">${i.usdAmount ? num(i.usdAmount, 2) : '—'}</td>
            <td style="padding:7px 10px;border-bottom:1px solid ${C.line};text-align:center;vertical-align:top;">${file}</td>
          </tr>`;
        });
      });
      html += `</table>`;
    });
  }

  html += `
    <div style="margin-top:22px;padding-top:12px;border-top:1px solid ${C.line};font-size:11px;color:#94A3B8;line-height:1.5;">
      Period: ${dayLabel(d.start)} – ${dayLabel(d.end)}, ${s.end.y} (São Paulo time). USD values use the exchange rate at submission time.<br>
      Source: Mastersheet tabs ${esc(CONFIG.cashTransferSheet)}, ${esc(CONFIG.cashReceiptsBrSheet)} and ${esc(CONFIG.cashReceiptsHcSheet)} — only what drivers submitted through the app. Sent automatically every Monday.
    </div>
  </div>
</div>`;

  return { subject: subject, html: html };
}


// ================================================================
// AI ANALYSIS (v5.11) — análise por Claude API
// ================================================================
//
// Como usar:
// 1) Crie uma API key em https://console.anthropic.com → API Keys
// 2) Rode UMA VEZ no editor do Apps Script:
//      setAnthropicApiKey('sk-ant-api03-XXXXXX...')
//    (substitua pela sua key real)
// 3) A key fica salva no PropertiesService (não exposta no código).
// 4) Pode ser revisada/atualizada chamando setAnthropicApiKey() de novo.
// 5) Pra remover: removeAnthropicApiKey()
//
// Modelo: Claude Haiku 4.5 (rápido + barato).
// Pra trocar: edite ANTHROPIC_MODEL abaixo.
// ================================================================

const ANTHROPIC_MODEL = 'claude-haiku-4-5-20251001';
const ANTHROPIC_API_URL = 'https://api.anthropic.com/v1/messages';
const ANTHROPIC_API_VERSION = '2023-06-01';
const ANTHROPIC_MAX_TOKENS = 1500;  // suficiente pra ~3 alerts + 3 sugestões + 3 strengths

/**
 * Salva a API key da Anthropic no cofre do projeto (PropertiesService).
 * Roda UMA VEZ no editor do Apps Script.
 *
 * Uso:
 *   setAnthropicApiKey('sk-ant-api03-XXXXX...')
 */
function setAnthropicApiKey(key) {
  if (!key || typeof key !== 'string' || !key.startsWith('sk-ant-')) {
    throw new Error('API key inválida. Deve começar com "sk-ant-"');
  }
  PropertiesService.getScriptProperties().setProperty('ANTHROPIC_API_KEY', key);
  Logger.log('✓ API key salva. Pode chamar analyzeDriverWithAi_() agora.');
}

/**
 * Remove a API key (caso queira revogar acesso ou mudar de conta).
 */
function removeAnthropicApiKey() {
  PropertiesService.getScriptProperties().deleteProperty('ANTHROPIC_API_KEY');
  Logger.log('API key removida.');
}

/**
 * Função principal: análise IA de um driver.
 * Retorna o objeto JSON pronto pra o frontend mostrar.
 */
function analyzeDriverWithAi_(email) {
  // 1) Verifica se a key tá cadastrada
  const apiKey = PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY');
  if (!apiKey) {
    return {
      success: false,
      error: 'Anthropic API key not configured. Run setAnthropicApiKey() in the Apps Script editor first.',
    };
  }

  // 2) Pega o profile completo (mesma função que driver-profile.html usa)
  const profile = getDriverProfile_(email);
  if (!profile) {
    return { success: false, error: 'Driver not found: ' + email };
  }

  // 3) Monta o prompt
  const prompt = buildAnalysisPrompt_(profile);

  // 4) Chama Claude API
  let analysis;
  try {
    analysis = callClaudeApi_(apiKey, prompt);
  } catch (err) {
    Logger.log('Claude API error: ' + err);
    return { success: false, error: 'Claude API call failed: ' + err.message };
  }

  return {
    success: true,
    analysis: analysis,
    model: ANTHROPIC_MODEL,
    timestamp: new Date().toISOString(),
  };
}

/**
 * Monta o prompt textual com todos os dados do driver pro Claude analisar.
 * Output esperado: JSON estruturado com alerts/suggestions/strengths.
 */
function buildAnalysisPrompt_(profile) {
  const d = profile.driver;
  const m = profile.metrics;
  const baseline = profile.baseline;
  const history = profile.monthlyHistory || [];
  const idle = m ? m.idleDays : null;

  // Construção do contexto factual (em inglês, factual, sem juízo de valor)
  let context = `# Driver Profile Analysis Request

## Driver
- Name: ${d.name}
- Country: ${d.country}
- Status: ${d.status}
- Hire date: ${d.hireDate || 'unknown'}
- Email: ${d.email}

## Current Month Performance (${profile.currentMonth || 'N/A'})
`;

  if (m) {
    const effPct = m.efficiency != null ? (m.efficiency * 100).toFixed(1) : 'N/A';
    context += `- Efficiency: ${effPct}% (TKM/KM driven)\n`;
    context += `- TKM: ${Math.round(m.tkm)} km tracked\n`;
    context += `- Total KM driven: ${Math.round(m.km)}\n`;
    context += `- Mapping days: ${m.mappingDays}\n`;
    context += `- Billable hours: ${m.billableHours}\n`;
    if (idle && idle.total > 0) {
      context += `- Idle days breakdown: total=${idle.total} ` +
        `(personal=${idle.Personal}, mech=${idle['Mech.']}, tech=${idle['Tech.']}, ` +
        `weather=${idle.Weather}, disks=${idle.Disks}, travelling=${idle.Travelling || 0}, ` +
        `holiday=${idle.Holiday || 0}, other=${idle.Other || 0})\n`;
    } else {
      context += `- Idle days: 0\n`;
    }
  } else {
    context += `- No CTS data available for current month.\n`;
  }

  // Baseline do país
  if (baseline && baseline.countryAvgEfficiency != null) {
    context += `\n## Country Baseline (${d.country})\n`;
    context += `- Average efficiency: ${(baseline.countryAvgEfficiency * 100).toFixed(1)}% ` +
      `(across ${baseline.countryDriversCount} active drivers)\n`;
    if (baseline.countryAvgQc != null) {
      context += `- Average QC score: ${(baseline.countryAvgQc * 100).toFixed(1)}%\n`;
    }
  }

  // VID + QC info
  if (profile.vid) {
    context += `\n## VID Info\n`;
    context += `- VID: ${profile.vid.vid || 'N/A'}\n`;
    context += `- Floating car: ${profile.vid.isFloating || 'No'}\n`;
    if (profile.vid.qcScore != null) {
      context += `- QC Score: ${(profile.vid.qcScore * 100).toFixed(1)}%\n`;
    }
    context += `- Status per Google: ${profile.vid.statusPerGoogle || 'N/A'}\n`;
  }

  // Histórico mensal
  if (history.length > 1) {
    context += `\n## Monthly History (oldest to newest)\n`;
    history.forEach(h => {
      const eff = h.efficiency != null ? (h.efficiency * 100).toFixed(1) + '%' : 'N/A';
      context += `- ${h.month}: efficiency=${eff}, TKM=${Math.round(h.tkm)}, ` +
        `mapping_days=${h.mappingDays}, idle_total=${h.idleTotal}\n`;
    });
  }

  // Base + casa
  if (profile.currentBase) {
    context += `\n## Current Operational Base\n`;
    context += `- Type: ${profile.currentBase.type}\n`;
    context += `- Address: ${profile.currentBase.address || 'N/A'}\n`;
  }
  if (profile.driverHome && profile.currentBase) {
    const dist = haversineKm(
      profile.driverHome.lat, profile.driverHome.lng,
      profile.currentBase.lat, profile.currentBase.lng
    );
    context += `- Distance from driver's home to current base: ${dist.toFixed(0)} km\n`;
  }

  // Instruções pra Claude
  const instructions = `

---

You are an operations analyst helping the LATAM Street View fleet manager understand driver performance.
Analyze the data above and respond with a JSON object (and ONLY a JSON object — no preamble, no markdown fences) with this exact structure:

{
  "alerts": [
    { "title": "Short title (5-10 words)", "description": "1-2 sentences explaining what to investigate", "severity": "low" | "medium" | "high" }
  ],
  "suggestions": [
    { "title": "Short actionable title", "description": "1-2 sentences with the specific recommendation", "severity": "low" | "medium" | "high" }
  ],
  "strengths": [
    { "title": "Short title", "description": "1-2 sentences highlighting what is going well" }
  ]
}

Rules:
- Up to 4 items per category. If a category has nothing meaningful to say, use an empty array.
- Compare against country baseline when relevant (e.g., "20pp below Brazil avg").
- Look at trends across the monthly history (improving / declining / stable).
- For idle days, flag if mechanical issues are recurring or if personal days seem high.
- For hotel-mode considerations, mention the home-to-base distance when relevant.
- Be specific with numbers — "efficiency dropped from 78% to 52% over 3 months" beats "efficiency declined".
- Respond in English. Keep tone professional and concise.
- Output ONLY the JSON object, nothing else.`;

  return context + instructions;
}

/**
 * Chama Claude API com retry simples.
 * Retorna o objeto parseado (alerts/suggestions/strengths).
 */
function callClaudeApi_(apiKey, prompt) {
  const payload = {
    model: ANTHROPIC_MODEL,
    max_tokens: ANTHROPIC_MAX_TOKENS,
    messages: [
      { role: 'user', content: prompt }
    ],
  };

  const options = {
    method: 'post',
    contentType: 'application/json',
    headers: {
      'x-api-key': apiKey,
      'anthropic-version': ANTHROPIC_API_VERSION,
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true,
  };

  const response = UrlFetchApp.fetch(ANTHROPIC_API_URL, options);
  const code = response.getResponseCode();
  const body = response.getContentText();

  if (code !== 200) {
    Logger.log('Claude API HTTP ' + code + ': ' + body);
    throw new Error('HTTP ' + code + ' from Anthropic API. Check that your API key is valid and you have credits.');
  }

  const parsed = JSON.parse(body);
  if (!parsed.content || !parsed.content[0] || !parsed.content[0].text) {
    throw new Error('Unexpected response format from Claude');
  }

  // Claude responde texto. Esperamos JSON puro mas às vezes vem com markdown fences.
  let text = parsed.content[0].text.trim();

  // Limpa markdown fences se vier
  text = text.replace(/^```json\s*\n?/i, '').replace(/\n?```\s*$/, '').trim();
  text = text.replace(/^```\s*\n?/, '').replace(/\n?```\s*$/, '').trim();

  let analysis;
  try {
    analysis = JSON.parse(text);
  } catch (parseErr) {
    Logger.log('Failed to parse Claude response as JSON: ' + text);
    throw new Error('Claude returned invalid JSON. Try again.');
  }

  // Validação básica
  return {
    alerts: Array.isArray(analysis.alerts) ? analysis.alerts : [],
    suggestions: Array.isArray(analysis.suggestions) ? analysis.suggestions : [],
    strengths: Array.isArray(analysis.strengths) ? analysis.strengths : [],
  };
}


// ================================================================
// v5.24: PMO NOTES — comentários por driver pelo painel pmo.html
// ================================================================
//
// Schema da aba 'PMO Notes' (auto-criada na 1ª chamada):
//   A: Timestamp         (Date — chave composta com Author)
//   B: Author            (string — nome completo, ex: "Lucas Fuss")
//   C: Driver Email      (lowercase)
//   D: Driver Name
//   E: Country
//   F: Category          ('accident' | 'conduct' | 'vehicle' | 'note' | 'positive')
//   G: Body
//   H: Edited At         (Date ou vazio)
//   I: Edited By         ('[DELETED]' se soft-deleted, senão username admin)
//
// Identificador único de note = Timestamp ISO + Author (chave composta).
// Soft-delete: limpa Body, marca Edited At = now, Edited By = '[DELETED]'.
// readAllPmoNotes_ ignora linhas com essa marca.
//
// ⚠ PMO_ADMIN_USERNAMES precisa estar sincronizado com pmo.html se você
// adicionar UI de edit/delete lá no frontend.

const PMO_ADMIN_USERNAMES = ['fuss'];

function isPMOAdminBackend_(username) {
  if (!username) return false;
  const u = String(username).toLowerCase().trim();
  return PMO_ADMIN_USERNAMES.indexOf(u) !== -1;
}

function getOrCreatePmoNotesSheet_() {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  let sheet = ss.getSheetByName(CONFIG.pmoNotesSheet);
  if (sheet) return sheet;

  // Cria do zero
  sheet = ss.insertSheet(CONFIG.pmoNotesSheet);
  const headers = ['Timestamp', 'Author', 'Driver Email', 'Driver Name',
                   'Country', 'Category', 'Body', 'Edited At', 'Edited By'];
  sheet.getRange(1, 1, 1, 9).setValues([headers]);
  sheet.getRange(1, 1, 1, 9).setFontWeight('bold').setBackground('#f0f0f0');
  sheet.setFrozenRows(1);
  // Larguras pra leitura humana
  sheet.setColumnWidth(1, 180);  // Timestamp
  sheet.setColumnWidth(2, 160);  // Author
  sheet.setColumnWidth(3, 220);  // Driver Email
  sheet.setColumnWidth(4, 180);  // Driver Name
  sheet.setColumnWidth(5, 100);  // Country
  sheet.setColumnWidth(6, 100);  // Category
  sheet.setColumnWidth(7, 480);  // Body
  sheet.setColumnWidth(8, 180);  // Edited At
  sheet.setColumnWidth(9, 110);  // Edited By

  Logger.log('✓ Aba "' + CONFIG.pmoNotesSheet + '" criada (PMO Notes v5.24)');
  return sheet;
}

function readAllPmoNotes_() {
  const sheet = getOrCreatePmoNotesSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, 9).getValues();
  const out = [];

  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const editedBy = String(row[8] || '').trim();
    if (editedBy === '[DELETED]') continue; // soft-deleted: pular

    const ts = row[0];
    if (!(ts instanceof Date)) continue; // ignora linhas malformadas

    out.push({
      created:     ts.toISOString(),
      author:      String(row[1] || ''),
      driverEmail: String(row[2] || '').toLowerCase().trim(),
      driverName:  String(row[3] || ''),
      country:     String(row[4] || ''),
      category:    String(row[5] || 'note'),
      body:        String(row[6] || ''),
      editedAt:    (row[7] instanceof Date) ? row[7].toISOString() : '',
      editedBy:    editedBy,
    });
  }

  return out;
}

/**
 * Procura linha pela chave composta (timestamp ISO + author).
 * Retorna { rowIndex } ou null.
 */
function findPmoNoteRow_(targetTimestamp, targetAuthor) {
  const sheet = getOrCreatePmoNotesSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;

  const values = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
  const targetIso = String(targetTimestamp).trim();
  const targetA = String(targetAuthor).trim().toLowerCase();

  for (let i = 0; i < values.length; i++) {
    const ts = values[i][0];
    const author = String(values[i][1] || '').trim().toLowerCase();
    if (!(ts instanceof Date)) continue;
    if (ts.toISOString() === targetIso && author === targetA) {
      return { rowIndex: i + 2 };
    }
  }
  return null;
}


// ----- HANDLERS -----

function getPMONotesHandler_(e) {
  const params = (e && e.parameter) || {};
  const limitRaw = parseInt(params.limit, 10);
  const limit = isNaN(limitRaw) || limitRaw <= 0 ? 200 : Math.min(limitRaw, 2000);
  const driverEmail = String(params.driverEmail || '').toLowerCase().trim();

  let all = readAllPmoNotes_();

  if (driverEmail) {
    all = all.filter(n => n.driverEmail === driverEmail);
  }

  // Mais recentes primeiro (ordenação server-side, pmo.html mantém)
  all.sort((a, b) => (b.created || '').localeCompare(a.created || ''));

  // Aplica limit
  const limited = all.slice(0, limit);

  return { success: true, notes: limited, count: limited.length, total: all.length };
}

function savePMONoteHandler_(data) {
  const author      = String(data.author || '').trim();
  const driverEmail = String(data.driverEmail || '').toLowerCase().trim();
  const driverName  = String(data.driverName || '').trim();
  const country     = String(data.country || '').trim();
  const category    = String(data.category || 'note').trim();
  const body        = String(data.body || '').trim();

  if (!author)      return { success: false, error: 'author required' };
  if (!driverEmail) return { success: false, error: 'driverEmail required' };
  if (!body)        return { success: false, error: 'body required' };

  // Valida category contra valores esperados (defensivo — pmo.html só manda esses)
  const validCats = ['accident', 'conduct', 'vehicle', 'note', 'positive'];
  const cat = validCats.indexOf(category) !== -1 ? category : 'note';

  const sheet = getOrCreatePmoNotesSheet_();
  const timestamp = new Date();

  sheet.appendRow([
    timestamp,
    author,
    driverEmail,
    driverName,
    country,
    cat,
    body,
    '',  // Edited At
    '',  // Edited By
  ]);

  Logger.log('PMO Note add: ' + author + ' → ' + driverEmail + ' [' + cat + ']');

  return {
    success: true,
    note: {
      created:     timestamp.toISOString(),
      author:      author,
      driverEmail: driverEmail,
      driverName:  driverName,
      country:     country,
      category:    cat,
      body:        body,
      editedAt:    '',
      editedBy:    '',
    },
  };
}

function editPMONoteHandler_(data) {
  const actorUsername = String(data.actorUsername || '').toLowerCase().trim();
  const origTimestamp = String(data.origTimestamp || '').trim();
  const origAuthor    = String(data.origAuthor || '').trim();
  const newBody       = String(data.newBody || '').trim();
  const newCategory   = String(data.newCategory || '').trim();

  if (!actorUsername) return { success: false, error: 'actorUsername required' };
  if (!origTimestamp || !origAuthor) {
    return { success: false, error: 'origTimestamp + origAuthor required' };
  }
  if (!newBody) return { success: false, error: 'newBody required' };

  const match = findPmoNoteRow_(origTimestamp, origAuthor);
  if (!match) return { success: false, error: 'note not found' };

  const sheet = getOrCreatePmoNotesSheet_();
  const now = new Date();

  sheet.getRange(match.rowIndex, 7).setValue(newBody);  // Body
  if (newCategory) {
    const validCats = ['accident', 'conduct', 'vehicle', 'note', 'positive'];
    if (validCats.indexOf(newCategory) !== -1) {
      sheet.getRange(match.rowIndex, 6).setValue(newCategory);  // Category
    }
  }
  sheet.getRange(match.rowIndex, 8).setValue(now);             // Edited At
  sheet.getRange(match.rowIndex, 9).setValue(actorUsername);   // Edited By

  Logger.log('PMO Note edit: ' + actorUsername + ' editou note de ' + origAuthor);

  return {
    success: true,
    edited: {
      created:  origTimestamp,
      author:   origAuthor,
      body:     newBody,
      editedAt: now.toISOString(),
      editedBy: actorUsername,
    },
  };
}

function deletePMONoteHandler_(data) {
  const actorUsername = String(data.actorUsername || '').toLowerCase().trim();
  const origTimestamp = String(data.origTimestamp || '').trim();
  const origAuthor    = String(data.origAuthor || '').trim();

  if (!actorUsername) return { success: false, error: 'actorUsername required' };
  if (!origTimestamp || !origAuthor) {
    return { success: false, error: 'origTimestamp + origAuthor required' };
  }

  const match = findPmoNoteRow_(origTimestamp, origAuthor);
  if (!match) return { success: false, error: 'note not found' };

  const sheet = getOrCreatePmoNotesSheet_();
  const now = new Date();

  // Soft-delete: limpa body, marca [DELETED]
  sheet.getRange(match.rowIndex, 7).setValue('');           // Body vazio
  sheet.getRange(match.rowIndex, 8).setValue(now);          // Edited At
  sheet.getRange(match.rowIndex, 9).setValue('[DELETED]');  // Edited By

  Logger.log('PMO Note delete: ' + actorUsername + ' soft-deletou note de ' + origAuthor);

  return {
    success: true,
    deleted: {
      created:   origTimestamp,
      author:    origAuthor,
      deletedAt: now.toISOString(),
      deletedBy: actorUsername,
    },
  };
}


// ================================================================
// ARGENTINA CASH DIVERGÊNCIAS (v5.25) — ar-divergencias.html
// ================================================================

/**
 * Lista motoristas argentinos ativos.
 * Usado pelo dropdown da ar-divergencias.html.
 * Retorna: [{ name, email, city }]
 */
function getArgentinaDrivers_() {
  const data = getHrValues_();   // v5.98: Mastersheet RH (LATAM + NA), fallback HR da Mastersheet
  if (!data.length) return [];
  const headers = data[0];

  const nameIdx     = hrNameCol_(headers);
  const emailIdx    = headers.indexOf('Corporate E-mail');
  const countryIdx  = headers.indexOf('Country');
  const situationIdx = headers.indexOf('Situation');
  const cityIdx     = headers.indexOf('City');

  const drivers = [];
  for (let i = 1; i < data.length; i++) {
    const country = String(data[i][countryIdx] || '').trim().toLowerCase();
    if (data[i][situationIdx] === 'Active' && country === 'argentina' && data[i][nameIdx]) {
      drivers.push({
        name: String(data[i][nameIdx]).trim(),
        email: String(data[i][emailIdx] || '').trim(),
        city: cityIdx >= 0 ? String(data[i][cityIdx] || '').trim() : '',
      });
    }
  }

  drivers.sort((a, b) => String(a.name || '').localeCompare(String(b.name || '')));
  return drivers;
}


// ================================================================
// COUNTRY SCOPES (v5.29) — country_scopes.html
// ================================================================

/**
 * Le aba "CSV ARGENTINA" ou "CSV COLOMBIA" da MASTERSHEET e retorna array
 * com status atualizado de cada area de coleta.
 *
 * Cada linha do CSV tem o ID completo (ex:
 * "collectionScopes/sv2:094dcc10:AR:11-7FCuHL/collectionAreas/940255e5-AR.0").
 * Aqui extraimos so o sufixo (940255e5-AR.0) pra fazer match com o ID curto
 * usado no GeoJSON estatico do frontend.
 *
 * @param {string} country  'AR' | 'CO' (case-insensitive)
 * @return {Array<Object>}  [{ id, name, status, camera, targetMeters, collectedMeters, ... }]
 */
function getCountryScope_(country) {
  const map = {
    'AR': 'CSV ARGENTINA',
    'CO': 'CSV COLOMBIA',
    // Adicionar outros paises aqui conforme forem chegando
  };
  const sheetName = map[String(country || '').toUpperCase()];
  if (!sheetName) return [];

  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() < 2) return [];

  const data = sheet.getDataRange().getValues();
  const headers = data[0];

  const idIdx     = headers.indexOf('ID');
  const nameIdx   = headers.indexOf('Name');
  const statusIdx = headers.indexOf('Status');
  const cameraIdx = headers.indexOf('Camera');
  const tgtIdx    = headers.indexOf('Active Target Segment Total Meters');
  const colIdx    = headers.indexOf('Active Target Segment Collected Meters');
  const rcTgtIdx  = headers.indexOf('Active Recollect Target Segment Total Meters');
  const rcColIdx  = headers.indexOf('Active Recollect Target Segment Collected Meters');
  const tsIdx     = headers.indexOf('Last Computed Time');

  if (idIdx < 0 || nameIdx < 0) return [];

  const areas = [];
  for (let i = 1; i < data.length; i++) {
    const fullId = String(data[i][idIdx] || '').trim();
    if (!fullId) continue;
    // Extrai sufixo: ".../collectionAreas/940255e5-AR.0" → "940255e5-AR.0"
    const m = fullId.match(/\/([^/]+)$/);
    const shortId = m ? m[1] : fullId;

    areas.push({
      id: shortId,
      name: String(data[i][nameIdx] || '').trim(),
      status: String(data[i][statusIdx] || '').trim(),
      camera: cameraIdx >= 0 ? String(data[i][cameraIdx] || '').trim() : '',
      targetMeters: parseScopeNumeric_(data[i][tgtIdx]),
      collectedMeters: parseScopeNumeric_(data[i][colIdx]),
      recollectTargetMeters: parseScopeNumeric_(data[i][rcTgtIdx]),
      recollectCollectedMeters: parseScopeNumeric_(data[i][rcColIdx]),
      lastComputed: tsIdx >= 0 ? String(data[i][tsIdx] || '') : '',
    });
  }
  return areas;
}

/**
 * Parser robusto de numericos do CSV.
 * CSV original usa "24466,59917" (virgula como decimal).
 * Quando importado pro Sheets ele pode virar Number, string com virgula,
 * ou string com ponto. Trata todos os casos.
 */
function parseScopeNumeric_(v) {
  if (v === null || v === undefined || v === '') return 0;
  if (typeof v === 'number') return v;
  // String — pode ter virgula como decimal
  const s = String(v).trim().replace(/\s/g, '');
  if (!s) return 0;
  // Se tem virgula E ponto, o ponto provavelmente eh milhar (24.466,59)
  // Se so tem virgula, troca por ponto pra parseFloat
  // Se so tem ponto, deixa
  let normalized;
  if (s.indexOf(',') >= 0 && s.indexOf('.') >= 0) {
    // Assume formato BR: ponto=milhar, virgula=decimal
    normalized = s.replace(/\./g, '').replace(',', '.');
  } else if (s.indexOf(',') >= 0) {
    normalized = s.replace(',', '.');
  } else {
    normalized = s;
  }
  const n = parseFloat(normalized);
  return isNaN(n) ? 0 : n;
}


// ================================================================
// SCOPE ASSIGNMENTS (v5.77) — country_scopes.html
// Atribuição de áreas de coleta (polígonos do GeoJSON) a motoristas, com
// período aproximado (início/fim). A mesma área pode ter vários motoristas
// em sequência (datas diferentes). Aba "Scope Assignments" (auto-criada).
// ================================================================
const SCOPE_ASSIGN_COLS = 13;

function ensureScopeAssignmentsSheet_(ss) {
  let sheet = ss.getSheetByName(CONFIG.scopeAssignmentsSheet);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.scopeAssignmentsSheet);
    sheet.appendRow(['ID', 'Country', 'Area ID', 'Area Name', 'Driver Email', 'Driver Name',
                     'Start Date', 'End Date', 'Notes', 'Created By', 'Created At', 'Updated By', 'Updated At']);
    sheet.setFrozenRows(1);
    // Datas como texto puro (yyyy-MM-dd) — evita virar Date e escorregar um dia por fuso
    sheet.getRange('G:H').setNumberFormat('@');
  }
  return sheet;
}

/** Normaliza data pra 'yyyy-MM-dd' (aceita Date ou string ISO). Vazio → ''. */
function fmtScopeDate_(v, tz) {
  if (!v) return '';
  if (v instanceof Date) return Utilities.formatDate(v, tz || 'America/Sao_Paulo', 'yyyy-MM-dd');
  const m = String(v).trim().match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? (m[1] + '-' + m[2] + '-' + m[3]) : '';
}

/** Lista as atribuições (de um país, ou todas se country vazio). */
function getScopeAssignments_(country) {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = ss.getSheetByName(CONFIG.scopeAssignmentsSheet);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const tz = ss.getSpreadsheetTimeZone();
  const want = String(country || '').trim().toUpperCase();
  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, SCOPE_ASSIGN_COLS).getValues();
  const out = [];
  for (let i = 0; i < data.length; i++) {
    const r = data[i];
    const id = String(r[0] || '').trim();
    if (!id) continue;
    const c = String(r[1] || '').trim().toUpperCase();
    if (want && c !== want) continue;
    out.push({
      id: id,
      country: c,
      areaId: String(r[2] || '').trim(),
      areaName: String(r[3] || ''),
      driverEmail: String(r[4] || '').trim().toLowerCase(),
      driverName: String(r[5] || ''),
      startDate: fmtScopeDate_(r[6], tz),
      endDate: fmtScopeDate_(r[7], tz),
      notes: String(r[8] || ''),
      createdBy: String(r[9] || ''),
      createdAt: r[10] instanceof Date ? r[10].toISOString() : String(r[10] || ''),
      updatedBy: String(r[11] || ''),
      updatedAt: r[12] instanceof Date ? r[12].toISOString() : String(r[12] || ''),
    });
  }
  return out;
}

/**
 * Upsert por ID (cria se não existe, atualiza se existe).
 * data: { country, updatedBy, items: [{ id?, areaId, areaName, driverEmail, driverName, startDate, endDate, notes }] }
 */
function saveScopeAssignments_(data) {
  const country = String(data.country || '').trim().toUpperCase();
  const items = Array.isArray(data.items) ? data.items : [];
  if (!country) return { success: false, error: 'country obrigatório' };
  if (!items.length) return { success: false, error: 'nenhuma atribuição enviada' };
  const user = String(data.updatedBy || '');

  const lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (e) { return { success: false, error: 'sistema ocupado, tenta de novo' }; }
  try {
    const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
    const sheet = ensureScopeAssignmentsSheet_(ss);
    const now = new Date();
    const last = sheet.getLastRow();
    const existing = last >= 2 ? sheet.getRange(2, 1, last - 1, SCOPE_ASSIGN_COLS).getValues() : [];
    const rowById = {};
    existing.forEach(function (r, i) { const id = String(r[0] || '').trim(); if (id) rowById[id] = i; });

    const appended = [];
    let updated = 0;
    items.forEach(function (it) {
      const id = String(it.id || '').trim() || Utilities.getUuid();
      const areaId = String(it.areaId || '').trim();
      const email = String(it.driverEmail || '').trim().toLowerCase();
      if (!areaId || !email) return;
      const start = fmtScopeDate_(it.startDate);
      const end = fmtScopeDate_(it.endDate);
      const idx = rowById[id];
      if (idx !== undefined) {
        const old = existing[idx];
        const row = [id, country, areaId, String(it.areaName || old[3] || ''), email, String(it.driverName || ''),
                     start, end, String(it.notes || ''), old[9] || user, old[10] || now, user, now];
        sheet.getRange(idx + 2, 1, 1, SCOPE_ASSIGN_COLS).setValues([row]);
        updated++;
      } else {
        appended.push([id, country, areaId, String(it.areaName || ''), email, String(it.driverName || ''),
                       start, end, String(it.notes || ''), user, now, user, now]);
      }
    });
    if (appended.length) {
      sheet.getRange(sheet.getLastRow() + 1, 1, appended.length, SCOPE_ASSIGN_COLS).setValues(appended);
    }
    return { success: true, created: appended.length, updated: updated };
  } catch (err) {
    Logger.log('saveScopeAssignments_ erro: ' + err);
    return { success: false, error: String(err) };
  } finally {
    lock.releaseLock();
  }
}

/** Remove atribuições por ID. data: { ids: [...] } */
function deleteScopeAssignments_(data) {
  const ids = Array.isArray(data.ids) ? data.ids.map(function (x) { return String(x || '').trim(); }).filter(Boolean) : [];
  if (!ids.length) return { success: false, error: 'ids obrigatório' };

  const lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (e) { return { success: false, error: 'sistema ocupado, tenta de novo' }; }
  try {
    const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
    const sheet = ss.getSheetByName(CONFIG.scopeAssignmentsSheet);
    if (!sheet || sheet.getLastRow() < 2) return { success: true, deleted: 0 };
    const last = sheet.getLastRow();
    const all = sheet.getRange(2, 1, last - 1, SCOPE_ASSIGN_COLS).getValues();
    const drop = {};
    ids.forEach(function (id) { drop[id] = true; });
    const kept = all.filter(function (r) { return !drop[String(r[0] || '').trim()]; });
    const deleted = all.length - kept.length;
    if (deleted > 0) {
      sheet.getRange(2, 1, last - 1, SCOPE_ASSIGN_COLS).clearContent();
      if (kept.length) sheet.getRange(2, 1, kept.length, SCOPE_ASSIGN_COLS).setValues(kept);
    }
    return { success: true, deleted: deleted };
  } catch (err) {
    Logger.log('deleteScopeAssignments_ erro: ' + err);
    return { success: false, error: String(err) };
  } finally {
    lock.releaseLock();
  }
}


// ================================================================
// WORK CONFIRMATIONS (v5.89) — confirmar-horas.html
// O motorista confirma, dia a dia de uma quinzena, se trabalhou (e quantas
// horas) ou por que não trabalhou (mech / tech / personal down, folga).
// Camada extra de conferência contra a RAW CTS (getCtsTimesheet).
// Aba "Work Confirmations" (auto-criada), 1 linha por dia, SÓ APPEND:
// reenviar a mesma quinzena gera um envio novo e o getter devolve o mais
// recente de cada motorista (os antigos ficam na aba como histórico).
// Sem delete de linha = sem lock longo e sem risco de apagar a linha errada.
// ================================================================
const WORK_CONFIRM_COLS = 14;
const WORK_CONFIRM_REASONS_ = { mech: 'Mech down', tech: 'Tech down', personal: 'Personal down', dayoff: 'Day off' };

function ensureWorkConfirmSheet_(ss) {
  let sheet = ss.getSheetByName(CONFIG.workConfirmSheet);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.workConfirmSheet);
    sheet.appendRow(['Submission ID', 'Submitted At', 'Period Start', 'Period End', 'Driver Email', 'Driver Name',
                     'Country', 'Date', 'Worked', 'Hours', 'Reason', 'Day Note', 'Comment', 'Lang']);
    sheet.setFrozenRows(1);
    // Datas como texto puro (yyyy-MM-dd) — evita virar Date e escorregar um dia por fuso
    sheet.getRange('C:D').setNumberFormat('@');
    sheet.getRange('H:H').setNumberFormat('@');
  }
  return sheet;
}

/** 'Mech down' / 'mech' → 'mech'. Desconhecido → ''. */
function workConfirmReasonCode_(v) {
  const s = String(v || '').trim().toLowerCase();
  if (!s) return '';
  for (const code in WORK_CONFIRM_REASONS_) {
    if (s === code || s === WORK_CONFIRM_REASONS_[code].toLowerCase()) return code;
  }
  return '';
}

/**
 * data: { email, name, country, lang, periodStart, periodEnd, comment,
 *         days: [{ date:'yyyy-MM-dd', worked:bool, hours:number, reason:'mech|tech|personal|dayoff', note }] }
 */
function saveWorkConfirmation_(data) {
  const email = String(data.email || '').trim().toLowerCase();
  const start = fmtScopeDate_(data.periodStart);
  const end = fmtScopeDate_(data.periodEnd);
  const days = Array.isArray(data.days) ? data.days : [];
  if (email.indexOf('@') < 0) return { success: false, error: 'email obrigatório' };
  if (!start || !end || start > end) return { success: false, error: 'período inválido' };
  if (!days.length || days.length > 62) return { success: false, error: 'lista de dias inválida' };

  const id = Utilities.getUuid();
  const now = new Date();
  const name = String(data.name || '').slice(0, 120);
  const country = String(data.country || '').slice(0, 40);
  const comment = String(data.comment || '').slice(0, 1000);
  const lang = String(data.lang || '').slice(0, 5);
  const seen = {};
  const rows = [];
  days.forEach(function (d) {
    const date = fmtScopeDate_(d && d.date);
    if (!date || date < start || date > end || seen[date]) return;
    seen[date] = true;
    const worked = d.worked === true;
    let hours = worked ? Number(d.hours) : 0;
    if (!isFinite(hours) || hours < 0) hours = 0;
    hours = Math.min(24, Math.round(hours * 100) / 100);
    const reason = worked ? '' : (WORK_CONFIRM_REASONS_[workConfirmReasonCode_(d.reason)] || '');
    rows.push([id, now, start, end, email, name, country, date, worked ? 'Yes' : 'No', hours,
               reason, String(d.note || '').slice(0, 500), comment, lang]);
  });
  if (!rows.length) return { success: false, error: 'nenhum dia válido no período' };
  rows.sort(function (a, b) { return a[7] < b[7] ? -1 : a[7] > b[7] ? 1 : 0; });

  try {
    const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
    const sheet = ensureWorkConfirmSheet_(ss);
    // Lock curto só pro append em bloco. Se o lock estiver ocupado (getTkmReport_
    // segura o mesmo lock), cai pro appendRow linha a linha, que é atômico por linha
    // — linhas de 2 envios podem se intercalar, mas o getter agrupa pelo Submission ID.
    const lock = LockService.getScriptLock();
    let locked = false;
    try { locked = lock.tryLock(8000); } catch (e) { locked = false; }
    try {
      if (locked) {
        sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, WORK_CONFIRM_COLS).setValues(rows);
      } else {
        // v5.90: appendRow ignora o formato @ e converte "2026-11-07" em data (virava 46333
        // e o getter perdia o período). O apóstrofo força texto, igual digitar na planilha.
        rows.forEach(function (r) {
          const t = r.slice();
          t[2] = "'" + t[2]; t[3] = "'" + t[3]; t[7] = "'" + t[7];
          sheet.appendRow(t);
        });
      }
    } finally {
      if (locked) lock.releaseLock();
    }
    Logger.log('[Work Confirm] ' + email + ' ' + start + '..' + end + ' → ' + rows.length + ' dias (' + id + ')');
    return { success: true, version: 'v5.90', id: id, days: rows.length, submittedAt: now.toISOString() };
  } catch (err) {
    Logger.log('saveWorkConfirmation_ erro: ' + err);
    return { success: false, error: String(err) };
  }
}

/**
 * v5.90: data de uma célula da aba Work Confirmations → yyyy-MM-dd. Aceita Date, número
 * serial do Sheets (46333 = 2026-11-07 — o que o appendRow gravou em nov/2026) e texto
 * (com ou sem apóstrofo na frente).
 */
function wcDate_(v, tz) {
  if (typeof v === "number" && isFinite(v) && v > 20000 && v < 80000) {
    return Utilities.formatDate(new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 86400000), "UTC", "yyyy-MM-dd");
  }
  if (typeof v === "string") v = v.replace(/^'/, "");
  return fmtScopeDate_(v, tz);
}

/**
 * Envios mais recentes por motorista. Filtros opcionais: período exato
 * (startDate/endDate) e e-mail. Retorna também quantos envios cada um fez.
 */
function getWorkConfirmations_(startParam, endParam, emailParam) {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = ss.getSheetByName(CONFIG.workConfirmSheet);
  if (!sheet || sheet.getLastRow() < 2) return { success: true, version: 'v5.90', submissions: [] };
  const tz = ss.getSpreadsheetTimeZone();
  const start = fmtScopeDate_(startParam);
  const end = fmtScopeDate_(endParam);
  const want = String(emailParam || '').trim().toLowerCase();
  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, WORK_CONFIRM_COLS).getValues();

  const bySub = {};
  data.forEach(function (r) {
    const sid = String(r[0] || '').trim();
    const em = String(r[4] || '').trim().toLowerCase();
    if (!sid || !em) return;
    if (want && em !== want) return;
    const ps = wcDate_(r[2], tz);
    const pe = wcDate_(r[3], tz);
    if (start && ps !== start) return;
    if (end && pe !== end) return;
    const at = r[1] instanceof Date ? r[1].toISOString() : String(r[1] || '');
    const S = bySub[sid] || (bySub[sid] = {
      id: sid, email: em, name: String(r[5] || ''), country: String(r[6] || ''),
      periodStart: ps, periodEnd: pe, submittedAt: at,
      comment: String(r[12] || ''), lang: String(r[13] || ''), days: [],
    });
    S.days.push({
      date: wcDate_(r[7], tz),
      worked: /^(yes|sim|si|sí|true|1)$/i.test(String(r[8]).trim()),
      hours: Number(r[9]) || 0,
      reason: workConfirmReasonCode_(r[10]),
      note: String(r[11] || ''),
    });
  });

  // Fica só o envio mais recente de cada motorista+período
  const latest = {};
  const count = {};
  Object.keys(bySub).forEach(function (sid) {
    const S = bySub[sid];
    const key = S.email + '|' + S.periodStart + '|' + S.periodEnd;
    count[key] = (count[key] || 0) + 1;
    if (!latest[key] || S.submittedAt >= latest[key].submittedAt) latest[key] = S;   // empate: vale a linha mais abaixo
  });
  const submissions = Object.keys(latest).map(function (key) {
    const S = latest[key];
    S.versions = count[key];
    S.days.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; });
    return S;
  }).sort(function (a, b) {
    return String(a.country).localeCompare(String(b.country)) || String(a.name).localeCompare(String(b.name));
  });
  return { success: true, version: 'v5.90', submissions: submissions };
}


/**
 * Garante que a aba 'Argentina Cash' existe. Cria com headers se não existir.
 * Colunas:
 *   A=Timestamp | B=Session ID | C=Driver Name | D=Driver Email |
 *   E=Quinzena Label | F=Quinzena Start | G=Quinzena End |
 *   H=Amount | I=Currency | J=Comment | K=File Links
 */
function getOrCreateArgentinaCashSheet_() {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  let sheet = ss.getSheetByName(CONFIG.argentinaCashSheet);
  if (sheet) return sheet;

  sheet = ss.insertSheet(CONFIG.argentinaCashSheet);
  const headers = [
    'Timestamp', 'Session ID', 'Driver Name', 'Driver Email',
    'Quinzena Label', 'Quinzena Start', 'Quinzena End',
    'Amount', 'Currency', 'Comment', 'File Links'
  ];
  sheet.appendRow(headers);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#f0f0f0');
  sheet.setFrozenRows(1);
  return sheet;
}


/**
 * Faz upload de um arquivo (base64) pra pasta Argentina Cash no Drive.
 * Retorna a URL pública do arquivo.
 *
 * fileObj: { name: 'recibo.jpg', base64: 'data:image/...;base64,...' }
 */
function uploadArgentinaFileToDrive_(fileObj, driverName, quinzenaLabel) {
  if (!fileObj || !fileObj.base64) return '';

  const cleanBase64 = String(fileObj.base64).replace(/^data:[^;]+;base64,/, '');
  const mimeMatch = String(fileObj.base64).match(/^data:([^;]+);base64,/);
  const mime = mimeMatch ? mimeMatch[1] : 'application/octet-stream';

  const folder = DriveApp.getFolderById(CONFIG.argentinaCashFolderId);
  const ts = Utilities.formatDate(new Date(), 'America/Argentina/Buenos_Aires', 'yyyy-MM-dd_HH-mm-ss');
  const safeDriver = String(driverName || 'unknown')
    .replace(/[^a-z0-9]/gi, '_').toLowerCase();
  const safeQuinz = String(quinzenaLabel || '')
    .replace(/[^a-z0-9]/gi, '_').toLowerCase();
  const safeOrigName = String(fileObj.name || 'arquivo')
    .replace(/[^a-z0-9._-]/gi, '_');
  const filename = `${ts}_${safeDriver}_${safeQuinz}_${safeOrigName}`;

  const blob = Utilities.newBlob(Utilities.base64Decode(cleanBase64), mime, filename);
  const file = folder.createFile(blob);

  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (err) {
    Logger.log('[Argentina Cash] Aviso ao definir sharing: ' + err);
  }

  return file.getUrl();
}


/**
 * Salva um envio de divergências de pagamento da Argentina.
 *
 * Payload esperado:
 * {
 *   type: 'submitArgentinaCash',
 *   driverName: 'Fulano de Tal',
 *   driverEmail: 'fulano@aceolution.com',
 *   divergences: [
 *     {
 *       quinzenaLabel: '01–15 Mai/2026',
 *       quinzenaStart: '2026-05-01',  // YYYY-MM-DD
 *       quinzenaEnd:   '2026-05-15',
 *       amount: 12345.67,
 *       currency: 'ARS',              // 'ARS' | 'USD'
 *       comment: 'observação livre',
 *       files: [ { name, base64 }, ... ]   // até 5
 *     },
 *     ...
 *   ]
 * }
 *
 * Salva 1 row por divergência na aba 'Argentina Cash'. Todas as divergências
 * do mesmo envio compartilham o mesmo Session ID (UUID).
 */


/**
 * v5.31: lê todas as linhas da aba 'Argentina Cash' e retorna como array.
 * Usado pelo ar-divergencias-admin.html pra revisar as submissões.
 * Cada elemento corresponde a UMA divergência (não 1 submissão — agrupar
 * por sessionId no frontend pra ter "submissões").
 *
 * Estrutura retornada:
 *   { timestamp, sessionId, driverName, driverEmail, quinzenaLabel,
 *     quinzenaStart, quinzenaEnd, amount, currency, comment, fileLinks: [] }
 */
function getArgentinaCashSubmissions_() {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = ss.getSheetByName(CONFIG.argentinaCashSheet);
  if (!sheet || sheet.getLastRow() < 2) return [];

  const data = sheet.getDataRange().getValues();
  // Headers (linha 0): Timestamp | Session ID | Driver Name | Driver Email |
  //   Quinzena Label | Quinzena Start | Quinzena End |
  //   Amount | Currency | Comment | File Links
  const out = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[0]) continue;  // skip empty rows
    const tsRaw = row[0];
    const qStartRaw = row[5];
    const qEndRaw = row[6];
    out.push({
      timestamp: (tsRaw instanceof Date) ? tsRaw.toISOString() : String(tsRaw || ''),
      sessionId: String(row[1] || ''),
      driverName: String(row[2] || '').trim(),
      driverEmail: String(row[3] || '').trim(),
      quinzenaLabel: String(row[4] || '').trim(),
      quinzenaStart: (qStartRaw instanceof Date) ? Utilities.formatDate(qStartRaw, 'America/Sao_Paulo', 'yyyy-MM-dd') : String(qStartRaw || ''),
      quinzenaEnd:   (qEndRaw   instanceof Date) ? Utilities.formatDate(qEndRaw,   'America/Sao_Paulo', 'yyyy-MM-dd') : String(qEndRaw || ''),
      amount: Number(row[7]) || 0,
      currency: String(row[8] || '').trim().toUpperCase(),
      comment: String(row[9] || '').trim(),
      fileLinks: String(row[10] || '').split('\n').map(s => s.trim()).filter(s => s),
    });
  }
  // Mais recentes primeiro
  out.sort((a, b) => (b.timestamp || '').localeCompare(a.timestamp || ''));
  return out;
}


function submitArgentinaCash_(data) {
  if (!data || !data.driverName) {
    return { success: false, error: 'driverName obrigatório' };
  }
  if (!Array.isArray(data.divergences) || data.divergences.length === 0) {
    return { success: false, error: 'nenhuma divergência enviada' };
  }

  const sheet = getOrCreateArgentinaCashSheet_();
  const sessionId = Utilities.getUuid();
  const now = new Date();
  const rowsToAppend = [];

  for (let i = 0; i < data.divergences.length; i++) {
    const d = data.divergences[i];

    // Validações por divergência (best-effort)
    if (d.amount === null || d.amount === undefined || d.amount === '') {
      return { success: false, error: 'valor obrigatório na divergência #' + (i + 1) };
    }
    if (!d.quinzenaLabel) {
      return { success: false, error: 'quinzena obrigatória na divergência #' + (i + 1) };
    }

    // Upload dos arquivos (até 5)
    const fileLinks = [];
    const files = Array.isArray(d.files) ? d.files.slice(0, 5) : [];
    for (let j = 0; j < files.length; j++) {
      try {
        const url = uploadArgentinaFileToDrive_(files[j], data.driverName, d.quinzenaLabel);
        if (url) fileLinks.push(url);
      } catch (err) {
        Logger.log('[Argentina Cash] Erro upload arquivo #' + (j + 1) + ' div #' + (i + 1) + ': ' + err);
      }
    }

    rowsToAppend.push([
      now,
      sessionId,
      String(data.driverName || '').trim(),
      String(data.driverEmail || '').trim(),
      String(d.quinzenaLabel || '').trim(),
      d.quinzenaStart ? new Date(d.quinzenaStart) : '',
      d.quinzenaEnd   ? new Date(d.quinzenaEnd)   : '',
      Number(d.amount) || 0,
      String(d.currency || 'ARS').toUpperCase(),
      String(d.comment || '').trim(),
      fileLinks.join('\n'),
    ]);
  }

  // Append em batch
  const startRow = sheet.getLastRow() + 1;
  sheet.getRange(startRow, 1, rowsToAppend.length, rowsToAppend[0].length)
    .setValues(rowsToAppend);

  Logger.log('[Argentina Cash] Sess ' + sessionId + ' — ' + data.driverName +
             ' enviou ' + rowsToAppend.length + ' divergência(s)');

  return {
    success: true,
    sessionId: sessionId,
    rowsAdded: rowsToAppend.length,
    message: 'Divergências registradas com sucesso',
  };
}


// ================================================================
// v5.33: SUPER-ADMIN — gerenciamento de usuários via GitHub API
// Chamado pelo admin-users.html. Só 'fuss' pode invocar.
// ================================================================

function isSuperAdminBackend_(username) {
  if (!username) return false;
  return String(username).toLowerCase().trim() === 'fuss';
}

/**
 * Recebe { users: [{username, passwordHash, fullName, pages?}], admins: [usernames],
 *          actorUsername, commitMessage? } e commita novo auth.js no GitHub.
 * v5.50: `pages` (opcional) = lista de páginas .html que um usuário RESTRITO pode
 *        acessar (ex: ['ops-map.html']). Vazio/ausente = acesso normal (tiers).
 * v6.00: `regions` (opcional) = países que o user vê (nome canônico; validado/normalizado).
 *        `fromRequest` (opcional) = id da solicitação de acesso; senha vazia → backend usa
 *        o hash da solicitação pendente. Body pode ter `notifyRequesters` (default true) e
 *        `removed` (usernames apagados de propósito → liga o merge à prova de auth.js velho).
 *        Ver accessReqPrepareAuthUsers_ / accessReqMergeServerUsers_ / accessReqAfterCommit_.
 *
 * Requer no Script Properties:
 *   - GITHUB_TOKEN  (Personal Access Token com contents:write no repo)
 *   - GITHUB_REPO   (opcional, default: AddCoolNameHere/latam-driver-checkin)
 *   - GITHUB_BRANCH (opcional, default: main)
 */
/** Página válida no pages[] do auth.js: 'arquivo.html' ou pasta '/nome/' (v6.03 — ex.: '/2027/'). */
const AUTH_PAGE_RE_ = /^(?:[a-z0-9._-]+\.html|\/[a-z0-9_-]+\/)$/i;

function updateAuthUsersHandler_(data) {
  // ---- v6.00: fromRequest (hash da solicitação) + regions validadas; data.users vira cópia limpa ----
  const accPrep = accessReqPrepareAuthUsers_(data);
  if (accPrep.error) {
    return { success: false, error: accPrep.error };
  }

  // ---- Validações ----
  if (!Array.isArray(data.users) || data.users.length === 0) {
    return { success: false, error: 'Lista de users vazia ou inválida' };
  }
  if (!Array.isArray(data.admins)) {
    return { success: false, error: 'admins precisa ser array (pode ser vazio)' };
  }
  const usernamesSeen = {};
  for (const u of data.users) {
    if (!u.username || !u.passwordHash || !u.fullName) {
      return { success: false, error: 'Cada user precisa de username, passwordHash, fullName' };
    }
    if (!/^[a-zA-Z0-9._-]+$/.test(u.username)) {
      return { success: false, error: 'Username inválido (apenas letras/números/._-): ' + u.username };
    }
    if (!/^[a-f0-9]{64}$/.test(u.passwordHash)) {
      return { success: false, error: 'passwordHash inválido (precisa ser SHA-256 hex, 64 chars) pro user: ' + u.username };
    }
    // v5.50: pages (opcional) — allowlist de páginas pra usuário restrito (cargo de página única)
    if (u.pages != null) {
      if (!Array.isArray(u.pages)) {
        return { success: false, error: 'pages precisa ser array pro user: ' + u.username };
      }
      for (const p of u.pages) {
        // v6.03: além de 'arquivo.html', aceita página em pasta ('/2027/' = latamace.com/2027/)
        if (typeof p !== 'string' || !AUTH_PAGE_RE_.test(p)) {
          return { success: false, error: 'pages inválido (esperado arquivo .html ou pasta tipo /2027/) pro user: ' + u.username };
        }
      }
    }
    const key = String(u.username).toLowerCase();
    if (usernamesSeen[key]) {
      return { success: false, error: 'Username duplicado: ' + u.username };
    }
    usernamesSeen[key] = true;
  }
  // Salvaguarda: pelo menos 'fuss' precisa continuar na lista (senão você perde acesso)
  if (!usernamesSeen['fuss']) {
    return { success: false, error: 'Não pode remover o user "fuss" — é o super admin' };
  }
  // E precisa estar em ADMIN_USERNAMES
  const adminLower = data.admins.map(a => String(a).toLowerCase());
  if (adminLower.indexOf('fuss') < 0) {
    return { success: false, error: 'Não pode remover "fuss" da lista de admins' };
  }

  // ---- Config do GitHub ----
  const props = PropertiesService.getScriptProperties();
  const token = props.getProperty('GITHUB_TOKEN');
  if (!token) {
    return { success: false, error: 'GITHUB_TOKEN não configurado no Script Properties do Apps Script' };
  }
  const repo   = props.getProperty('GITHUB_REPO')   || 'AddCoolNameHere/latam-driver-checkin';
  const branch = props.getProperty('GITHUB_BRANCH') || 'main';
  const filePath = 'auth.js';

  const apiUrl = 'https://api.github.com/repos/' + repo + '/contents/' + encodeURIComponent(filePath);
  const ghHeaders = {
    'Authorization': 'token ' + token,
    'Accept': 'application/vnd.github+json',
    'X-GitHub-Api-Version': '2022-11-28',
    'User-Agent': 'aceolution-latam-admin',
  };

  // ---- 1. Buscar SHA do arquivo atual ----
  let currentSha;
  let ghFile = null;   // v6.00: o conteúdo atual também serve pro merge (accessReqMergeServerUsers_)
  try {
    const getRes = UrlFetchApp.fetch(apiUrl + '?ref=' + encodeURIComponent(branch), {
      method: 'get',
      headers: ghHeaders,
      muteHttpExceptions: true,
    });
    const code = getRes.getResponseCode();
    if (code !== 200) {
      return {
        success: false,
        error: 'Falha ao buscar auth.js atual no GitHub (HTTP ' + code + '): ' +
               getRes.getContentText().substring(0, 250),
      };
    }
    ghFile = JSON.parse(getRes.getContentText());
    currentSha = ghFile.sha;
  } catch (err) {
    return { success: false, error: 'Erro de rede ao buscar auth.js: ' + err.toString() };
  }

  // ---- 1a. v6.00: aprovação com username que JÁ existe no auth.js atual (painel carregou um
  // auth.js velho do cache) → recusa, senão a senha da pessoa nova sobrescreveria a conta antiga
  if (accPrep.approvals && accPrep.approvals.length) {
    let srvNames = null;
    try {
      const b64 = String((ghFile && ghFile.content) || '').replace(/\s+/g, '');
      if (b64) srvNames = parseAuthJsUsers_(Utilities.newBlob(Utilities.base64Decode(b64)).getDataAsString('UTF-8'))
        .map(function (u) { return String(u.username || '').toLowerCase().trim(); });
    } catch (e) { Logger.log('[Access Requests] ⚠ não li o auth.js atual pra conferir username da aprovação: ' + e); }
    const clash = srvNames ? accPrep.approvals.find(function (a) { return srvNames.indexOf(a.username) >= 0; }) : null;
    if (clash) {
      return { success: false, code: 'USERNAME_TAKEN',
        error: 'O usuário "' + clash.username + '" já existe no auth.js publicado (o painel estava com uma versão antiga). ' +
               'Recarregue a página e aprove a solicitação ' + clash.id + ' com outro username.' };
    }
  }

  // ---- 1b. v6.00: merge à prova de auth.js velho (só quando o painel manda `removed`) ----
  const accMerge = accessReqMergeServerUsers_(data, ghFile);

  // ---- 2. Montar novo conteúdo do auth.js ----
  const newContent = buildAuthJsContent_(data.users, data.admins);
  const newContentB64 = Utilities.base64Encode(newContent, Utilities.Charset.UTF_8);

  // ---- 3. PUT commit ----
  const commitMsg = String(data.commitMessage || '').trim()
    || ('admin: atualiza auth.js via painel (' +
        new Date().toISOString().substring(0, 10) + ')');
  let committed;
  try {
    const putRes = UrlFetchApp.fetch(apiUrl, {
      method: 'put',
      headers: ghHeaders,
      contentType: 'application/json',
      payload: JSON.stringify({
        message: commitMsg,
        content: newContentB64,
        sha: currentSha,
        branch: branch,
      }),
      muteHttpExceptions: true,
    });
    const code = putRes.getResponseCode();
    if (code !== 200 && code !== 201) {
      return {
        success: false,
        error: 'Falha ao commitar auth.js (HTTP ' + code + '): ' +
               putRes.getContentText().substring(0, 300),
      };
    }
    const commit = JSON.parse(putRes.getContentText());
    committed = {
      success: true,
      message: 'auth.js commitado. GitHub Pages atualiza em 1-10min — force Ctrl+Shift+R depois.',
      commitSha: commit.commit && commit.commit.sha,
      commitUrl: commit.commit && commit.commit.html_url,
    };
  } catch (err) {
    return { success: false, error: 'Erro de rede ao commitar: ' + err.toString() };
  }

  // ---- 4. v6.00: solicitações aprovadas (planilha + e-mail). Falha aqui vira aviso, nunca erro: o commit já foi ----
  try {
    return accessReqAfterCommit_(data, accPrep, accMerge, committed);
  } catch (err) {
    Logger.log('[Access Requests] ⚠ pós-commit falhou: ' + (err && err.stack || err));
    committed.approvedRequests = [];
    committed.resolvedUsers = accPrep.resolvedUsers || [];
    committed.keptFromServer = accMerge.kept || [];
    committed.warnings = ['auth.js commitado, mas o pós-commit das solicitações falhou: ' + String(err && err.message || err)];
    return committed;
  }
}

/**
 * Gera o conteúdo completo do auth.js a partir das listas de users e admins.
 * Template é montado inline pra facilitar manutenção (todo o resto do auth.js é fixo).
 */
function buildAuthJsContent_(users, admins) {
  const usersBlock = users.map(function(u) {
    var pagesLine = '';
    if (Array.isArray(u.pages) && u.pages.length) {
      var ps = u.pages.map(function(p){ return JSON.stringify(String(p).toLowerCase().trim()); }).join(', ');
      pagesLine = '    pages: [' + ps + '],\n';
    }
    // v6.00: regions (opcional) = países que a pessoa vê no mapa/listas; vazio = todos
    var regionsLine = '';
    if (Array.isArray(u.regions) && u.regions.length) {
      var rs = u.regions.map(function(r){ return JSON.stringify(String(r).trim()); }).join(', ');
      regionsLine = '    regions: [' + rs + '],\n';
    }
    return '  {\n' +
           '    username: ' + JSON.stringify(String(u.username).toLowerCase().trim()) + ',\n' +
           '    passwordHash: ' + JSON.stringify(String(u.passwordHash).toLowerCase().trim()) + ',\n' +
           '    fullName: ' + JSON.stringify(String(u.fullName).trim()) + ',\n' +
           pagesLine +
           regionsLine +
           '  },';
  }).join('\n');

  const adminsBlock = admins
    .map(function(a) { return JSON.stringify(String(a).toLowerCase().trim()); })
    .join(', ');

  const generatedAt = new Date().toISOString();

  return [
    '/**',
    ' * ============================================================',
    ' * Aceolution LATAM — Auth Configuration',
    ' * ============================================================',
    ' *',
    ' * ARQUIVO GERADO AUTOMATICAMENTE pelo painel admin-users.html.',
    ' * NÃO EDITE MANUALMENTE — suas mudanças serão sobrescritas no',
    ' * próximo commit feito pelo painel. Pra alterar, abra:',
    ' *   admin-users.html (acesso restrito ao usuário "fuss")',
    ' *',
    ' * Última geração: ' + generatedAt,
    ' *',
    ' * ⚠ NOTA DE SEGURANÇA:',
    ' * Este é client-side ("teatro de segurança"): qualquer pessoa',
    ' * com acesso ao GitHub Pages pode ver os hashes e tentar quebrá-los',
    ' * por força bruta offline. Não use senhas reutilizadas em outros',
    ' * serviços. Senhas longas e únicas mitigam o risco.',
    ' *',
    ' * ============================================================',
    ' */',
    '',
    '// ----------------------------------------------------------------',
    '// LISTA DE USUÁRIOS',
    '// ----------------------------------------------------------------',
    'const USERS = [',
    usersBlock,
    '];',
    '',
    '// ----------------------------------------------------------------',
    '// USUÁRIOS COM PRIVILÉGIO ADMIN',
    '// (veem o botão ⚙ Admin no dashboard e seções restritas)',
    '// ----------------------------------------------------------------',
    'const ADMIN_USERNAMES = [' + adminsBlock + '];',
    '',
    '// ----------------------------------------------------------------',
    '// HELPER: SHA-256 hash (compatível com browser moderno)',
    '// ----------------------------------------------------------------',
    'async function sha256(text) {',
    '  const buffer = new TextEncoder().encode(text);',
    '  const hashBuf = await crypto.subtle.digest(\'SHA-256\', buffer);',
    '  return Array.from(new Uint8Array(hashBuf))',
    '    .map(b => b.toString(16).padStart(2, \'0\'))',
    '    .join(\'\');',
    '}',
    '',
    '// ----------------------------------------------------------------',
    '// HELPER: validar credenciais',
    '// Retorna o objeto user em caso de sucesso, null em falha.',
    '// ----------------------------------------------------------------',
    'async function validateLogin(username, password) {',
    '  if (!username || !password) return null;',
    '  const passwordHash = await sha256(password);',
    '  const u = (username || \'\').trim().toLowerCase();',
    '  return USERS.find(x =>',
    '    x.username.toLowerCase() === u && x.passwordHash === passwordHash',
    '  ) || null;',
    '}',
    '',
    '// ----------------------------------------------------------------',
    '// HELPER: checa se um username tem privilégio admin',
    '// ----------------------------------------------------------------',
    'function isAdmin(username) {',
    '  if (!username) return false;',
    '  return ADMIN_USERNAMES.indexOf(String(username).toLowerCase()) >= 0;',
    '}',
    '',
    '// ----------------------------------------------------------------',
    '// HELPER: páginas permitidas pra um usuário restrito (cargo de página única)',
    '// Retorna array de filenames (lowercase) ou null se o user tem acesso normal.',
    '// Pra ADMIN, pages = páginas EXTRAS de super admin (ex.: "/2027/"), não restrição (common.js/sv-shell).',
    '// ----------------------------------------------------------------',
    'function userPages(username) {',
    '  if (!username) return null;',
    '  const u = USERS.find(x => x.username.toLowerCase() === String(username).toLowerCase());',
    '  return (u && Array.isArray(u.pages) && u.pages.length)',
    '    ? u.pages.map(p => String(p).toLowerCase())',
    '    : null;',
    '}',
    '',
    '// ----------------------------------------------------------------',
    '// HELPER: países que o usuário vê (região). Array de nomes de país ou null = vê todos.',
    '// Não é segurança: só tira do mapa/listas os países que a pessoa não usa (common.js).',
    '// ----------------------------------------------------------------',
    'function userRegions(username) {',
    '  if (!username) return null;',
    '  const u = USERS.find(x => x.username.toLowerCase() === String(username).toLowerCase());',
    '  return (u && Array.isArray(u.regions) && u.regions.length) ? u.regions.slice() : null;',
    '}',
    '',
    '// ----------------------------------------------------------------',
    '// SESSION: SSO cross-page via localStorage (8h TTL)',
    '// ----------------------------------------------------------------',
    'const SESSION_KEY = \'aceolution_latam_session\';',
    'const SESSION_TTL_HOURS = 8;',
    '',
    'function saveSession(user) {',
    '  if (!user || !user.username) return;',
    '  try {',
    '    localStorage.setItem(SESSION_KEY, JSON.stringify({',
    '      username: user.username,',
    '      fullName: user.fullName || user.username,',
    '      expiresAt: Date.now() + SESSION_TTL_HOURS * 3600 * 1000,',
    '    }));',
    '  } catch (e) { /* localStorage indisponível */ }',
    '}',
    '',
    '// Retorna {username, fullName} se sessão válida, null caso contrário.',
    '// Re-valida que o user ainda existe em USERS (caso auth.js tenha mudado).',
    'function loadSession() {',
    '  try {',
    '    const raw = localStorage.getItem(SESSION_KEY);',
    '    if (!raw) return null;',
    '    const s = JSON.parse(raw);',
    '    if (!s || !s.username || !s.expiresAt || Date.now() > s.expiresAt) {',
    '      localStorage.removeItem(SESSION_KEY);',
    '      return null;',
    '    }',
    '    const u = USERS.find(x => x.username.toLowerCase() === String(s.username).toLowerCase());',
    '    return u ? { username: u.username, fullName: u.fullName } : null;',
    '  } catch (e) { return null; }',
    '}',
    '',
    'function clearSession() {',
    '  try { localStorage.removeItem(SESSION_KEY); } catch (e) {}',
    '}',
    '',
  ].join('\n');
}


// ================================================================
// v6.00: SOLICITAÇÃO DE ACESSO AO PORTAL + REGIÕES POR USUÁRIO
//
// Fluxo:
//   1. request-access.html (PÚBLICA) → POST requestAccess: a pessoa pede login
//      (nome, e-mail, time, usuário, senha JÁ em SHA-256, países, áreas, motivo).
//      Vai pra uma planilha PRÓPRIA ("Portal LATAM — Solicitações de acesso", id em
//      ACCESS_REQUESTS_SPREADSHEET_ID) — NUNCA a Mastersheet — e o super admin recebe
//      e-mail (Script Property ACCESS_REQUEST_NOTIFY; vazio = EMAIL_CONFIG.recipients).
//   2. admin-users.html (#requests) → POST getAccessRequests: pendentes + resolvidas
//      nos últimos 30 dias. NUNCA devolve o hash da senha.
//   3. Aprovar = o admin põe a pessoa na lista (páginas + regiões) e clica "Salvar e
//      publicar" → updateAuthUsers com fromRequest:'<id>' e senha vazia (o backend pega
//      o hash da solicitação). Depois do commit a solicitação vira approved, o hash some
//      da planilha e a pessoa recebe e-mail no idioma dela.
//      Recusar = POST resolveAccessRequest {action:'reject', note, notify}.
//   4. regions (nome canônico em inglês) vão pro auth.js; o common.js filtra mapa/listas.
//      Conveniência, não segurança.
//
// Proteções: honeypot (website), validação de tudo aqui no servidor, usuários reservados
// e já existentes, 1 pendente por usuário/e-mail, até 20 solicitações/hora no total e
// 3 por e-mail em 24h, no máximo 40 e-mails de aviso por dia.
// O hash da senha NUNCA vai pra e-mail nem pra log.
// ▶ Opcional no editor: setupAccessRequests() — cria/abre a planilha e loga o link.
// ================================================================
const ACCESS_REQ = {
  propKey: 'ACCESS_REQUESTS_SPREADSHEET_ID',
  notifyKey: 'ACCESS_REQUEST_NOTIFY',
  mailCountKey: 'ACCESS_REQUEST_MAIL_COUNT',
  title: 'Portal LATAM — Solicitações de acesso',
  sheet: 'Access Requests',
  portalBase: 'https://latamace.com/',
  authJsUrl: 'https://latamace.com/auth.js',
  adminUrl: 'https://latamace.com/admin-users.html#requests',
  usersCacheKey: 'acc_req_auth_users_v1',
  maxPerHour: 20,       // solicitações gravadas por hora (todas as pessoas)
  maxPerEmailDay: 3,    // por e-mail em 24h (conta na planilha: o CacheService só guarda até 6h)
  maxMailsPerDay: 40,   // e-mails de aviso pro admin por dia
  listDays: 30,         // getAccessRequests: resolvidas nos últimos N dias
};
const ACCESS_REQ_HEADERS_ = ['ID', 'Created At', 'Status', 'Full Name', 'Email', 'Username', 'Password Hash', 'Team',
  'Countries', 'Pages', 'Reason', 'Lang', 'Resolved At', 'Resolved By', 'Final Username', 'Final Pages', 'Final Regions', 'Note'];
const ACCESS_REQ_RESERVED_ = ['fuss', 'admin', 'root', 'super', 'system', 'test'];
// Mesmos 8 países e aliases do common.js (SV_COUNTRIES / SV_COUNTRY_ALIASES) — manter os dois iguais.
const ACCESS_REQ_COUNTRIES_ = [
  { name: 'Brazil',        pt: 'Brasil' },
  { name: 'Argentina',     pt: 'Argentina' },
  { name: 'Chile',         pt: 'Chile' },
  { name: 'Colombia',      pt: 'Colômbia' },
  { name: 'Mexico',        pt: 'México' },
  { name: 'Peru',          pt: 'Peru' },
  { name: 'United States', pt: 'Estados Unidos' },
  { name: 'Canada',        pt: 'Canadá' },
];
const ACCESS_REQ_COUNTRY_ALIASES_ = {
  'brasil': 'brazil', 'br': 'brazil', 'ar': 'argentina', 'cl': 'chile', 'co': 'colombia',
  'mx': 'mexico', 'pe': 'peru',
  'us': 'united states', 'usa': 'united states', 'u.s.': 'united states', 'u.s.a.': 'united states',
  'united states of america': 'united states', 'estados unidos': 'united states',
  'eua': 'united states', 'eeuu': 'united states', 'ee.uu.': 'united states', 'ca': 'canada',
};
// Áreas oferecidas no request-access.html (só pra deixar o e-mail do admin legível)
const ACCESS_REQ_AREAS_ = [
  { label: 'Dashboard e motoristas',    pages: ['dashboard.html', 'driver-profile.html'] },
  { label: 'Mapa de operações e áreas', pages: ['ops-map.html', 'country_scopes.html'] },
  { label: 'Discos',                    pages: ['disks.html'] },
  { label: 'Recrutamento',              pages: ['recruitment.html'] },
  { label: 'Payroll e fundos',          pages: ['timesheet.html', 'ramp.html'] },
  { label: 'PMO',                       pages: ['pmo.html'] },
];
const ACCESS_REQ_ID_RE_ = /^AR-\d{8}-[a-z0-9]{4,12}$/i;

// ---------- países ----------

/** Chave de país sem acento/caixa, com aliases (mesma regra do svCountryKey do common.js). */
function accessReqCountryKey_(c) {
  if (c == null) return '';
  let k = String(c).trim().toLowerCase();
  try { k = k.normalize('NFD'); } catch (e) {}
  k = k.replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ');
  return ACCESS_REQ_COUNTRY_ALIASES_[k] || k;
}

/** Nome canônico (inglês) do país, ou '' se não é um dos 8. */
function accessReqCanonicalCountry_(c) {
  const k = accessReqCountryKey_(c);
  if (!k) return '';
  const hit = ACCESS_REQ_COUNTRIES_.find(function (x) { return accessReqCountryKey_(x.name) === k; });
  return hit ? hit.name : '';
}

/** Nome do país em português (pros e-mails do admin). */
function accessReqCountryPt_(name) {
  const hit = ACCESS_REQ_COUNTRIES_.find(function (x) { return x.name === name; });
  return hit ? hit.pt : String(name);
}

/**
 * Lista de países → { list } (canônicos, na ordem de ACCESS_REQ_COUNTRIES_, sem repetir) | { error }.
 * null/ausente/vazio = [] (= todos os países).
 */
function accessReqNormalizeCountries_(raw) {
  if (raw == null || raw === '') return { list: [] };
  if (!Array.isArray(raw)) return { error: 'países precisa ser uma lista' };
  if (raw.length > 40) return { error: 'países demais' };
  const seen = {};
  for (const c of raw) {
    if (typeof c !== 'string') return { error: 'país inválido: ' + String(c).slice(0, 40) };
    const name = accessReqCanonicalCountry_(c);
    if (!name) return { error: 'país inválido: ' + c.slice(0, 40) };
    seen[name] = true;
  }
  return { list: ACCESS_REQ_COUNTRIES_.map(function (x) { return x.name; }).filter(function (n) { return seen[n]; }) };
}

/** Lista de páginas → { list } (minúsculas, sem repetir, ≤ 20) | { error }. */
function accessReqNormalizePages_(raw) {
  if (raw == null || raw === '') return { list: [] };
  if (!Array.isArray(raw)) return { error: 'páginas precisa ser uma lista' };
  if (raw.length > 20) return { error: 'no máximo 20 páginas' };
  const out = [];
  for (const p of raw) {
    const v = typeof p === 'string' ? p.trim().toLowerCase() : '';
    if (!v || v.length > 80 || !AUTH_PAGE_RE_.test(v)) return { error: 'página inválida: ' + String(p).slice(0, 60) };
    if (out.indexOf(v) < 0) out.push(v);
  }
  return { list: out };
}

// ---------- texto ----------

/** Texto de 1 linha: sem caractere de controle, espaços colapsados. */
function accessReqLine_(v) {
  return String(v == null ? '' : v).replace(/[\u0000-\u001f\u007f]/g, ' ').replace(/\s+/g, ' ').trim();
}

/** Texto de várias linhas (motivo/observação): mantém \n, tira o resto dos caracteres de controle. */
function accessReqMultiline_(v) {
  return String(v == null ? '' : v).replace(/\r\n?/g, '\n').replace(/[\u0000-\u0009\u000b-\u001f\u007f]/g, ' ')
    .replace(/[ \t]+\n/g, '\n').replace(/\n{3,}/g, '\n\n').trim();
}

/**
 * Célula de texto segura: TODO texto ganha apóstrofo (o Sheets guarda como texto e o apóstrofo some).
 * Mais forte que o hrgCell_: ele só protege fórmula/dígitos, e o Sheets também converteria
 * "1e5" (usuário), "50%", "TRUE", "$10"… — e um apóstrofo digitado pela pessoa no início sumiria.
 */
function accessReqCell_(v) {
  if (v == null) return '';
  if (v instanceof Date || typeof v === 'number' || typeof v === 'boolean') return v;
  const s = String(v).replace(/\r\n?/g, '\n').trim();
  return s ? "'" + s : '';
}

/** Valida e limpa o payload do request-access.html → { req } | { field, error }. */
function accessReqValidate_(data) {
  const bad = function (field, error) { return { field: field, error: error }; };
  const fullName = accessReqLine_(data.fullName);
  if (fullName.length < 2 || fullName.length > 80) return bad('fullName', 'nome precisa ter de 2 a 80 caracteres');
  const email = accessReqLine_(data.email).toLowerCase();
  // apóstrofo vale antes do @ (o'brien@...) — o request-access.html aceita, então aqui também
  if (email.length > 120 || !/^[^\s@<>()",;:\\]+@[^\s@<>()"',;:\\]+\.[a-z0-9-]{2,}$/.test(email)) return bad('email', 'e-mail inválido');
  const username = accessReqLine_(data.username).toLowerCase();
  if (!/^[a-z0-9._-]{3,30}$/.test(username)) return bad('username', 'usuário inválido (3 a 30 caracteres: letras minúsculas, números, . _ -)');
  const passwordHash = String(data.passwordHash == null ? '' : data.passwordHash).trim().toLowerCase();
  if (!/^[a-f0-9]{64}$/.test(passwordHash)) return bad('passwordHash', 'senha inválida (esperado o hash SHA-256)');
  const team = accessReqLine_(data.team);
  if (team.length > 80) return bad('team', 'time: no máximo 80 caracteres');
  const reason = accessReqMultiline_(data.reason);
  if (reason.length > 600) return bad('reason', 'motivo: no máximo 600 caracteres');
  const cs = accessReqNormalizeCountries_(data.countries);
  if (cs.error) return bad('countries', cs.error);
  const ps = accessReqNormalizePages_(data.pages);
  if (ps.error) return bad('pages', ps.error);
  const lg = String(data.lang == null ? '' : data.lang).trim().toLowerCase();
  return { req: {
    fullName: fullName, email: email, username: username, passwordHash: passwordHash, team: team, reason: reason,
    countries: cs.list, pages: ps.list, lang: (lg === 'es' || lg === 'en') ? lg : 'pt',
  } };
}

// ---------- planilha ----------

/** Abre a planilha de solicitações. create=true cria se ainda não existe (chamar COM o lock). null = não configurada. */
function accessReqSs_(create) {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty(ACCESS_REQ.propKey);
  if (id) {
    // id salvo que não abre = erro (não cria outra por cima: pode ser só instabilidade do Google)
    try { return SpreadsheetApp.openById(id); } catch (e) {
      throw new Error('não consegui abrir a planilha de solicitações (' + ACCESS_REQ.propKey + '=' + id + '): ' + e);
    }
  }
  if (!create) return null;
  const ss = SpreadsheetApp.create(ACCESS_REQ.title);
  props.setProperty(ACCESS_REQ.propKey, ss.getId());
  Logger.log('[Access Requests] planilha criada: ' + ss.getUrl());
  return ss;
}

function accessReqHeaderKey_(h) { return String(h == null ? '' : h).toLowerCase().replace(/[^a-z0-9]/g, ''); }

/**
 * Aba "Access Requests" → { ss, sheet, headers, col } (col = chave do cabeçalho → índice 0-based;
 * colunas lidas PELO NOME, tolerante a coluna trocada de lugar).
 * write=true: cria planilha/aba/cabeçalho que faltar (chamar COM o lock). write=false: só lê; null se não existe.
 */
function accessReqSheet_(write) {
  const ss = accessReqSs_(write);
  if (!ss) return null;
  let sheet = ss.getSheetByName(ACCESS_REQ.sheet);
  if (!sheet) {
    if (!write) return null;
    const sheets = ss.getSheets();
    if (sheets.length === 1 && sheets[0].getLastRow() === 0 && sheets[0].getLastColumn() === 0) {
      sheet = sheets[0];   // planilha recém-criada: reaproveita a "Sheet1" vazia
      sheet.setName(ACCESS_REQ.sheet);
    } else {
      sheet = ss.insertSheet(ACCESS_REQ.sheet);
    }
  }
  const lastCol = sheet.getLastColumn();
  let headers = lastCol ? sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) { return String(h == null ? '' : h).trim(); }) : [];
  if (write) {
    const have = {};
    headers.forEach(function (h) { if (h) have[accessReqHeaderKey_(h)] = true; });
    const add = ACCESS_REQ_HEADERS_.filter(function (h) { return !have[accessReqHeaderKey_(h)]; });
    if (add.length) {
      const need = headers.length + add.length;
      if (sheet.getMaxColumns() < need) sheet.insertColumnsAfter(sheet.getMaxColumns(), need - sheet.getMaxColumns());
      sheet.getRange(1, headers.length + 1, 1, add.length).setValues([add]);
      sheet.getRange(1, 1, 1, need).setFontWeight('bold');
      sheet.setFrozenRows(1);
      headers = headers.concat(add);
    }
  }
  const col = {};
  headers.forEach(function (h, i) { const k = accessReqHeaderKey_(h); if (k && col[k] == null) col[k] = i; });
  return { ss: ss, sheet: sheet, headers: headers, col: col };
}

function accessReqSplit_(s) { return String(s == null ? '' : s).split(',').map(function (x) { return x.trim(); }).filter(String); }

function accessReqDate_(v) {
  if (v instanceof Date) return isNaN(v.getTime()) ? null : v;
  const s = String(v == null ? '' : v).trim();
  if (!s) return null;
  const d = new Date(s);
  return isNaN(d.getTime()) ? null : d;
}

/** Linhas da aba → objetos (row = nº da linha na planilha). Linha sem ID é ignorada. */
function accessReqRows_(ctx) {
  const last = ctx.sheet.getLastRow();
  if (last < 2 || !ctx.headers.length) return [];
  const vals = ctx.sheet.getRange(2, 1, last - 1, ctx.headers.length).getValues();
  const out = [];
  vals.forEach(function (r, i) {
    const g = function (name) { const c = ctx.col[accessReqHeaderKey_(name)]; return c == null ? '' : r[c]; };
    const s = function (name) { const v = g(name); return String(v == null ? '' : v).trim(); };
    const id = s('ID');
    if (!id) return;
    const lang = s('Lang').toLowerCase();
    out.push({
      row: i + 2, id: id,
      createdAt: accessReqDate_(g('Created At')),
      status: s('Status').toLowerCase(),
      fullName: s('Full Name'), email: s('Email').toLowerCase(), username: s('Username').toLowerCase(),
      passwordHash: s('Password Hash').replace(/^'/, '').toLowerCase(),
      team: s('Team'), countries: accessReqSplit_(s('Countries')), pages: accessReqSplit_(s('Pages')),
      reason: s('Reason'), lang: (lang === 'es' || lang === 'en') ? lang : 'pt',
      resolvedAt: accessReqDate_(g('Resolved At')), resolvedBy: s('Resolved By'),
      finalUsername: s('Final Username').toLowerCase(), finalPages: accessReqSplit_(s('Final Pages')),
      finalRegions: accessReqSplit_(s('Final Regions')), note: s('Note'),
    });
  });
  return out;
}

/** Grava células da linha `row` ({ 'Cabeçalho': valor }); cabeçalho que não existe é ignorado. */
function accessReqSetCells_(ctx, row, values) {
  Object.keys(values).forEach(function (h) {
    const c = ctx.col[accessReqHeaderKey_(h)];
    if (c != null) ctx.sheet.getRange(row, c + 1).setValue(values[h]);
  });
}

/** O que o admin-users.html recebe — NUNCA o hash. */
function accessReqPublic_(r) {
  const iso = function (d) { return d ? d.toISOString() : ''; };
  return {
    id: r.id, createdAt: iso(r.createdAt), status: r.status, fullName: r.fullName, email: r.email, team: r.team,
    username: r.username, countries: r.countries, pages: r.pages, reason: r.reason, lang: r.lang,
    resolvedAt: iso(r.resolvedAt), resolvedBy: r.resolvedBy, finalUsername: r.finalUsername,
    finalPages: r.finalPages, finalRegions: r.finalRegions, note: r.note,
    hasPassword: /^[a-f0-9]{64}$/.test(r.passwordHash),   // pendente sem hash = admin precisa definir senha
  };
}

/** Roda fn com o lock do script (curto: só a leitura + escrita da aba). */
function accessReqWithLock_(fn) {
  const lock = LockService.getScriptLock();
  let ok = false;
  try { ok = lock.tryLock(20000); } catch (e) { ok = false; }
  if (!ok) throw new Error('sistema ocupado, tente de novo em alguns segundos');
  try { return fn(); } finally { lock.releaseLock(); }
}

function accessReqNewId_(rows, now) {
  const day = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyyMMdd');
  const used = {};
  rows.forEach(function (r) { used[r.id.toUpperCase()] = true; });
  const rand = function (n) { return Utilities.getUuid().replace(/[^a-f0-9]/gi, '').slice(0, n).toLowerCase(); };
  for (let i = 0; i < 20; i++) {
    const id = 'AR-' + day + '-' + rand(4);
    if (!used[id.toUpperCase()]) return id;
  }
  return 'AR-' + day + '-' + rand(8);
}

/**
 * Usernames que já existem no auth.js publicado (cache 10 min). null = não deu pra ler
 * (aí a checagem é pulada — o painel ainda barra username duplicado na hora de aprovar).
 */
function accessReqExistingUsernames_() {
  const cache = CacheService.getScriptCache();
  try { const c = cache.get(ACCESS_REQ.usersCacheKey); if (c) return JSON.parse(c); } catch (e) {}
  try {
    const res = UrlFetchApp.fetch(ACCESS_REQ.authJsUrl + '?t=' + Date.now(), { muteHttpExceptions: true, followRedirects: true });
    if (res.getResponseCode() !== 200) {
      Logger.log('[Access Requests] auth.js publicado respondeu HTTP ' + res.getResponseCode() + ' — pulei a checagem de usuário existente');
      return null;
    }
    const text = res.getContentText();
    const list = [];
    const re = /username:\s*"([^"]+)"/g;
    let m;
    while ((m = re.exec(text))) list.push(m[1].toLowerCase().trim());
    if (!list.length) return null;   // não parece o auth.js
    try { cache.put(ACCESS_REQ.usersCacheKey, JSON.stringify(list), 600); } catch (e) {}
    return list;
  } catch (e) {
    Logger.log('[Access Requests] não consegui ler o auth.js publicado (' + e + ') — pulei a checagem de usuário existente');
    return null;
  }
}

// ---------- e-mails ----------

function accessReqNotifyTo_() {
  const p = PropertiesService.getScriptProperties().getProperty(ACCESS_REQ.notifyKey);
  return String(p || EMAIL_CONFIG.recipients || '').trim();
}

/** Conta 1 e-mail de aviso do dia; false = já mandou maxMailsPerDay hoje. */
function accessReqMailBudget_() {
  const props = PropertiesService.getScriptProperties();
  const day = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd');
  let st = {};
  try { st = JSON.parse(props.getProperty(ACCESS_REQ.mailCountKey) || '{}') || {}; } catch (e) { st = {}; }
  const n = st.d === day ? (Number(st.n) || 0) : 0;
  if (n >= ACCESS_REQ.maxMailsPerDay) return false;
  props.setProperty(ACCESS_REQ.mailCountKey, JSON.stringify({ d: day, n: n + 1 }));
  return true;
}

function accessReqMailShell_(title, inner) {
  return '<div style="font-family:Arial,Helvetica,sans-serif;max-width:600px;margin:0 auto;color:#1A202C;">' +
    '<div style="background:#2C5282;color:#ffffff;padding:16px 20px;border-radius:8px 8px 0 0;font-size:17px;font-weight:bold;">' +
    escapeHtml_(title) + '</div>' +
    '<div style="border:1px solid #E2E8F0;border-top:none;padding:18px 20px;border-radius:0 0 8px 8px;font-size:14px;line-height:1.55;">' +
    inner + '</div></div>';
}

function accessReqMailButton_(href, label) {
  return '<p style="margin:18px 0 8px;"><a href="' + escapeHtml_(href) + '" style="background:#2C5282;color:#ffffff;' +
    'text-decoration:none;padding:10px 18px;border-radius:6px;font-weight:bold;display:inline-block;">' + escapeHtml_(label) + '</a></p>';
}

/** Texto multi-linha escapado (\n → <br>). */
function accessReqHtmlText_(s) { return escapeHtml_(s).replace(/\n/g, '<br>'); }

/** Páginas → "Área (pág, pág)" por linha; página fora das áreas conhecidas vai crua. */
function accessReqAreasText_(pages) {
  if (!pages || !pages.length) return 'Nenhuma marcada (decidir na aprovação)';
  const left = pages.slice();
  const parts = [];
  ACCESS_REQ_AREAS_.forEach(function (a) {
    if (a.pages.every(function (p) { return left.indexOf(p) >= 0; })) {
      parts.push(a.label + ' (' + a.pages.join(', ') + ')');
      a.pages.forEach(function (p) { left.splice(left.indexOf(p), 1); });
    }
  });
  return parts.concat(left).join('\n');
}

/** Aviso pro super admin (PT). Sem hash. Retorna true se mandou. */
function accessReqNotifyAdmin_(r, id, createdAt) {
  const to = accessReqNotifyTo_();
  if (!to) { Logger.log('[Access Requests] ⚠ sem destinatário pro aviso de ' + id); return false; }
  if (!accessReqMailBudget_()) {
    Logger.log('[Access Requests] ⚠ limite de ' + ACCESS_REQ.maxMailsPerDay + ' avisos/dia atingido — ' + id + ' ficou só na planilha');
    return false;
  }
  const countries = r.countries.length ? r.countries.map(accessReqCountryPt_).join(', ') : 'Todos (sem restrição)';
  const rows = [
    ['Nome', r.fullName], ['E-mail', r.email], ['Time', r.team || '—'], ['Usuário pedido', r.username],
    ['Países', countries], ['Áreas', accessReqAreasText_(r.pages)], ['Motivo', r.reason || '—'],
    ['Data', Utilities.formatDate(createdAt, Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm')], ['ID', id],
  ];
  const table = '<table style="border-collapse:collapse;width:100%;font-size:14px;">' + rows.map(function (kv) {
    return '<tr><td style="padding:6px 10px 6px 0;color:#4A5568;vertical-align:top;white-space:nowrap;border-bottom:1px solid #EDF2F7;">' +
      escapeHtml_(kv[0]) + '</td><td style="padding:6px 0;vertical-align:top;border-bottom:1px solid #EDF2F7;">' +
      accessReqHtmlText_(kv[1]) + '</td></tr>';
  }).join('') + '</table>';
  const inner = '<p style="margin:0 0 12px;">Alguém pediu acesso ao portal LATAM. Aprove (escolhendo páginas e região) ou recuse no painel de usuários.</p>' +
    table + accessReqMailButton_(ACCESS_REQ.adminUrl, 'Abrir solicitações') +
    '<p style="margin:8px 0 0;color:#718096;font-size:12px;">Responder este e-mail fala direto com a pessoa.</p>';
  MailApp.sendEmail({
    to: to,
    subject: '[Portal LATAM] Solicitação de acesso — ' + r.fullName,
    htmlBody: accessReqMailShell_('Nova solicitação de acesso', inner),
    name: 'Portal LATAM',
    replyTo: r.email,
  });
  return true;
}

const ACCESS_REQ_MAIL_I18N_ = {
  pt: {
    okSubject: '[Portal LATAM] Seu acesso foi aprovado', okTitle: 'Acesso aprovado',
    hi: 'Olá, {name}!', okBody: 'Sua solicitação de acesso ao portal LATAM foi aprovada.',
    userLbl: 'Usuário', pwdReq: 'Senha: a que você escolheu na solicitação.',
    pwdAdmin: 'Senha: definida pelo administrador — ele vai te passar por outro canal.',
    btn: 'Abrir o portal',
    wait: 'Pode levar até 10 minutos pra começar a funcionar. Se o login ainda não entrar, espere um pouco e recarregue a página (Ctrl+Shift+R).',
    noSubject: '[Portal LATAM] Sua solicitação de acesso', noTitle: 'Solicitação de acesso',
    noBody: 'Obrigado pelo interesse. Sua solicitação de acesso ao portal LATAM (usuário {username}) não foi aprovada por enquanto.',
    noteLbl: 'Observação', footer: 'Dúvidas? É só responder este e-mail.',
  },
  es: {
    okSubject: '[Portal LATAM] Tu acceso fue aprobado', okTitle: 'Acceso aprobado',
    hi: '¡Hola, {name}!', okBody: 'Tu solicitud de acceso al portal LATAM fue aprobada.',
    userLbl: 'Usuario', pwdReq: 'Contraseña: la que elegiste en la solicitud.',
    pwdAdmin: 'Contraseña: la definió el administrador — te la enviará por otro medio.',
    btn: 'Abrir el portal',
    wait: 'Puede tardar hasta 10 minutos en empezar a funcionar. Si todavía no puedes entrar, espera un poco y recarga la página (Ctrl+Shift+R).',
    noSubject: '[Portal LATAM] Tu solicitud de acceso', noTitle: 'Solicitud de acceso',
    noBody: 'Gracias por tu interés. Tu solicitud de acceso al portal LATAM (usuario {username}) no fue aprobada por ahora.',
    noteLbl: 'Observación', footer: '¿Dudas? Solo responde este correo.',
  },
  en: {
    okSubject: '[Portal LATAM] Your access was approved', okTitle: 'Access approved',
    hi: 'Hi {name},', okBody: 'Your request for access to the LATAM portal was approved.',
    userLbl: 'Username', pwdReq: 'Password: the one you chose in your request.',
    pwdAdmin: 'Password: set by the administrator — they will send it to you separately.',
    btn: 'Open the portal',
    wait: 'It can take up to 10 minutes to start working. If you still can\'t log in, wait a bit and reload the page (Ctrl+Shift+R).',
    noSubject: '[Portal LATAM] Your access request', noTitle: 'Access request',
    noBody: 'Thanks for your interest. Your request for access to the LATAM portal (username {username}) was not approved at this time.',
    noteLbl: 'Note', footer: 'Questions? Just reply to this email.',
  },
};

function accessReqFirstName_(fullName) { return String(fullName || '').trim().split(/\s+/)[0] || ''; }

/** E-mail de aprovação pra pessoa (idioma dela). Sem senha/hash. */
function accessReqMailApproved_(to, lang, fullName, username, pages, hashFromRequest) {
  const t = ACCESS_REQ_MAIL_I18N_[lang] || ACCESS_REQ_MAIL_I18N_.pt;
  const link = ACCESS_REQ.portalBase + ((pages && pages[0]) || 'dashboard.html');
  const inner = '<p style="margin:0 0 10px;">' + escapeHtml_(t.hi.replace('{name}', accessReqFirstName_(fullName))) + '</p>' +
    '<p style="margin:0 0 10px;">' + escapeHtml_(t.okBody) + '</p>' +
    '<p style="margin:0 0 4px;">' + escapeHtml_(t.userLbl) + ': <b>' + escapeHtml_(username) + '</b></p>' +
    '<p style="margin:0 0 4px;">' + escapeHtml_(hashFromRequest ? t.pwdReq : t.pwdAdmin) + '</p>' +
    accessReqMailButton_(link, t.btn) +
    '<p style="margin:8px 0 10px;color:#4A5568;">' + escapeHtml_(t.wait) + '</p>' +
    '<p style="margin:0;color:#718096;font-size:12px;">' + escapeHtml_(t.footer) + '</p>';
  MailApp.sendEmail({ to: to, subject: t.okSubject, htmlBody: accessReqMailShell_(t.okTitle, inner), name: 'Portal LATAM' });
}

/** E-mail de recusa pra pessoa (idioma dela), com a observação do admin se tiver. */
function accessReqMailRejected_(r, note) {
  const t = ACCESS_REQ_MAIL_I18N_[r.lang] || ACCESS_REQ_MAIL_I18N_.pt;
  const inner = '<p style="margin:0 0 10px;">' + escapeHtml_(t.hi.replace('{name}', accessReqFirstName_(r.fullName))) + '</p>' +
    '<p style="margin:0 0 10px;">' + escapeHtml_(t.noBody.replace('{username}', r.username)) + '</p>' +
    (note ? '<div style="margin:0 0 12px;padding:10px 12px;background:#F7FAFC;border-left:3px solid #4A9FE0;">' +
      '<b>' + escapeHtml_(t.noteLbl) + ':</b><br>' + accessReqHtmlText_(note) + '</div>' : '') +
    '<p style="margin:0;color:#718096;font-size:12px;">' + escapeHtml_(t.footer) + '</p>';
  MailApp.sendEmail({ to: r.email, subject: t.noSubject, htmlBody: accessReqMailShell_(t.noTitle, inner), name: 'Portal LATAM' });
}

// ---------- endpoints ----------

/**
 * POST requestAccess (PÚBLICO) — {fullName, email, team, username, passwordHash, countries, pages, reason, lang, website}
 * → {success:true, id} | {success:false, error, code: USERNAME_TAKEN|ALREADY_PENDING|RATE_LIMIT|INVALID|SERVER}.
 */
function requestAccess_(data) {
  try {
    data = data || {};
    // honeypot: campo escondido que só robô preenche → finge sucesso, não grava nem avisa
    if (String(data.website == null ? '' : data.website).trim()) {
      Logger.log('[Access Requests] honeypot preenchido — ignorado');
      return { success: true, id: 'AR-ignored' };
    }
    const v = accessReqValidate_(data);
    if (v.error) return { success: false, code: 'INVALID', error: v.error, field: v.field };
    const r = v.req;
    const taken = { success: false, code: 'USERNAME_TAKEN', error: 'esse usuário já existe — escolha outro' };
    if (ACCESS_REQ_RESERVED_.indexOf(r.username) >= 0) return taken;
    const existing = accessReqExistingUsernames_();
    if (existing && existing.indexOf(r.username) >= 0) return taken;

    const saved = accessReqWithLock_(function () {
      const tz = Session.getScriptTimeZone();
      const now = new Date();
      const cache = CacheService.getScriptCache();
      const hourKey = 'acc_req_h_' + Utilities.formatDate(now, tz, 'yyyyMMddHH');
      const hourN = Number(cache.get(hourKey)) || 0;
      if (hourN >= ACCESS_REQ.maxPerHour) return { code: 'RATE_LIMIT', error: 'muitas solicitações agora — tente de novo daqui a 1 hora' };
      const ctx = accessReqSheet_(true);
      const rows = accessReqRows_(ctx);
      const dayAgo = now.getTime() - 86400000;
      // aprovado há pouco: o auth.js publicado pode ainda não ter o usuário (Pages leva até 10 min)
      if (rows.some(function (x) { return x.status === 'approved' && x.finalUsername === r.username && x.resolvedAt && x.resolvedAt.getTime() >= dayAgo; })) {
        return { code: 'USERNAME_TAKEN', error: taken.error };
      }
      if (rows.some(function (x) { return x.status === 'pending' && x.email === r.email; })) {
        return { code: 'ALREADY_PENDING', error: 'já existe uma solicitação pendente com esse usuário ou e-mail' };
      }
      // usuário pendente de OUTRA pessoa (outro e-mail): pra esta pessoa é "usuário ocupado, escolha outro" —
      // ALREADY_PENDING mandaria ela esperar a resposta de um pedido que nem foi gravado
      if (rows.some(function (x) { return x.status === 'pending' && x.username === r.username; })) {
        return { code: 'USERNAME_TAKEN', error: taken.error };
      }
      const sameEmail = rows.filter(function (x) { return x.email === r.email && x.createdAt && x.createdAt.getTime() >= dayAgo; }).length;
      if (sameEmail >= ACCESS_REQ.maxPerEmailDay) return { code: 'RATE_LIMIT', error: 'muitas solicitações com esse e-mail hoje — tente amanhã' };

      const id = accessReqNewId_(rows, now);
      const vals = {};
      vals[accessReqHeaderKey_('ID')] = id;
      vals[accessReqHeaderKey_('Created At')] = now;
      vals[accessReqHeaderKey_('Status')] = 'pending';
      vals[accessReqHeaderKey_('Full Name')] = accessReqCell_(r.fullName);
      vals[accessReqHeaderKey_('Email')] = accessReqCell_(r.email);
      vals[accessReqHeaderKey_('Username')] = accessReqCell_(r.username);
      vals[accessReqHeaderKey_('Password Hash')] = "'" + r.passwordHash;   // apóstrofo: hash só com dígitos/"e" não vira número
      vals[accessReqHeaderKey_('Team')] = accessReqCell_(r.team);
      vals[accessReqHeaderKey_('Countries')] = accessReqCell_(r.countries.join(', '));
      vals[accessReqHeaderKey_('Pages')] = accessReqCell_(r.pages.join(', '));
      vals[accessReqHeaderKey_('Reason')] = accessReqCell_(r.reason);
      vals[accessReqHeaderKey_('Lang')] = r.lang;
      ctx.sheet.appendRow(ctx.headers.map(function (h) {
        const k = accessReqHeaderKey_(h);
        return Object.prototype.hasOwnProperty.call(vals, k) ? vals[k] : '';
      }));
      try { cache.put(hourKey, String(hourN + 1), 3600); } catch (e) {}
      return { id: id, createdAt: now };
    });
    if (saved.code) return { success: false, code: saved.code, error: saved.error };

    Logger.log('[Access Requests] nova solicitação ' + saved.id + ' — usuário ' + r.username);
    try { accessReqNotifyAdmin_(r, saved.id, saved.createdAt); } catch (e) {
      Logger.log('[Access Requests] ⚠ aviso por e-mail de ' + saved.id + ' falhou: ' + e);
    }
    return { success: true, id: saved.id };
  } catch (err) {
    Logger.log('[Access Requests] requestAccess erro: ' + (err && err.stack || err));
    // endpoint PÚBLICO: detalhe (id da planilha, mensagem do Google) só no log
    const msg = String(err && err.message || err);
    return { success: false, code: 'SERVER', error: /ocupado/.test(msg) ? msg : 'erro no servidor — tente de novo mais tarde' };
  }
}

/**
 * POST getAccessRequests (super admin — checado no doPost) → {success, pending:N, requests:[...]}.
 * Pendentes (todas) + resolvidas nos últimos 30 dias, mais novas primeiro. Sem hash.
 */
function getAccessRequests_(data) {
  try {
    const ctx = accessReqSheet_(false);
    if (!ctx) return { success: true, pending: 0, requests: [], configured: false };
    const rows = accessReqRows_(ctx);
    const cutoff = Date.now() - ACCESS_REQ.listDays * 86400000;
    const t = function (d) { return d ? d.getTime() : 0; };
    const list = rows.filter(function (r) {
      if (r.status === 'pending') return true;
      return t(r.resolvedAt || r.createdAt) >= cutoff;
    }).sort(function (a, b) { return t(b.createdAt) - t(a.createdAt); });
    return {
      success: true,
      pending: rows.filter(function (r) { return r.status === 'pending'; }).length,
      requests: list.map(accessReqPublic_),
    };
  } catch (err) {
    Logger.log('[Access Requests] getAccessRequests erro: ' + (err && err.stack || err));
    return { success: false, error: String(err && err.message || err) };
  }
}

/**
 * POST resolveAccessRequest (super admin — checado no doPost) — {id, action:'reject', note, notify}.
 * Recusa: status rejected, hash apagado, e-mail pra pessoa só se notify. Aprovar é pelo updateAuthUsers (fromRequest).
 */
function resolveAccessRequest_(data) {
  try {
    const action = String(data.action == null ? '' : data.action).trim().toLowerCase();
    if (action !== 'reject') {
      return { success: false, code: 'INVALID', error: 'ação inválida (aqui só "reject" — aprovar é pelo Salvar e publicar)' };
    }
    const id = String(data.id == null ? '' : data.id).trim();
    if (!ACCESS_REQ_ID_RE_.test(id)) return { success: false, code: 'INVALID', error: 'id de solicitação inválido' };
    const note = accessReqMultiline_(data.note).slice(0, 600);
    const notify = data.notify === true || data.notify === 'true';
    const actor = String(data.actorUsername || '').toLowerCase().trim();
    const res = accessReqWithLock_(function () {
      const ctx = accessReqSheet_(false);
      if (!ctx) return { error: 'planilha de solicitações ainda não existe' };
      const r = accessReqRows_(ctx).find(function (x) { return x.id.toUpperCase() === id.toUpperCase(); });
      if (!r) return { error: 'solicitação não encontrada: ' + id };
      if (r.status !== 'pending') return { error: 'a solicitação ' + id + ' já está ' + (r.status || 'resolvida') };
      accessReqSetCells_(ctx, r.row, {
        'Status': 'rejected', 'Resolved At': new Date(), 'Resolved By': accessReqCell_(actor),
        'Note': accessReqCell_(note), 'Password Hash': '',
      });
      return { req: r };
    });
    if (res.error) return { success: false, error: res.error };
    Logger.log('[Access Requests] ' + id + ' recusada por ' + actor + (notify ? ' (com e-mail)' : ' (sem e-mail)'));
    const out = { success: true, id: res.req.id, notified: false };
    if (notify) {
      try { accessReqMailRejected_(res.req, note); out.notified = true; } catch (e) {
        Logger.log('[Access Requests] ⚠ e-mail de recusa de ' + id + ' falhou: ' + e);
        out.warnings = ['recusada, mas o e-mail pra pessoa falhou: ' + String(e && e.message || e)];
      }
    }
    return out;
  } catch (err) {
    Logger.log('[Access Requests] resolveAccessRequest erro: ' + (err && err.stack || err));
    return { success: false, error: String(err && err.message || err) };
  }
}

// ---------- updateAuthUsers (v6.00) ----------

/**
 * ANTES da validação do updateAuthUsers:
 *  • user com fromRequest e senha vazia → hash da solicitação PENDENTE (erro se não achar / não pendente);
 *  • regions validadas e normalizadas pro nome canônico (vazio = omite);
 *  • data.users vira cópia limpa (username/passwordHash/fullName/pages/regions — sem fromRequest).
 * Valores de username/passwordHash/fullName/pages vão como vieram: a validação e o
 * buildAuthJsContent_ de sempre continuam decidindo (payload antigo gera o mesmo auth.js).
 * → { approvals:[{id, username, hashFromRequest, email, fullName, lang}], resolvedUsers:[{username, passwordHash}] } | { error }
 */
function accessReqPrepareAuthUsers_(data) {
  const out = { approvals: [], resolvedUsers: [] };
  if (!Array.isArray(data.users)) return out;   // a validação de sempre responde
  let rows = null;
  const findReq = function (id) {
    if (!rows) {
      const ctx = accessReqSheet_(false);
      if (!ctx) throw new Error('planilha de solicitações ainda não existe');
      rows = accessReqRows_(ctx);
    }
    return rows.find(function (x) { return x.id.toUpperCase() === id.toUpperCase(); }) || null;
  };
  const usedIds = {};
  const clean = [];
  for (const u of data.users) {
    if (!u || typeof u !== 'object') { clean.push(u); continue; }
    const c = { username: u.username, passwordHash: u.passwordHash, fullName: u.fullName };
    if (u.pages !== undefined) c.pages = u.pages;
    if (u.regions != null) {
      const rg = accessReqNormalizeCountries_(u.regions);
      if (rg.error) return { error: 'regions inválido pro user ' + u.username + ': ' + rg.error };
      if (rg.list.length) c.regions = rg.list;
    }
    const fromReq = String(u.fromRequest == null ? '' : u.fromRequest).trim();
    if (fromReq) {
      if (!ACCESS_REQ_ID_RE_.test(fromReq)) return { error: 'fromRequest inválido pro user ' + u.username + ': ' + fromReq.slice(0, 40) };
      if (usedIds[fromReq.toUpperCase()]) return { error: 'a solicitação ' + fromReq + ' aparece em dois usuários' };
      usedIds[fromReq.toUpperCase()] = true;
      const emptyHash = !String(u.passwordHash == null ? '' : u.passwordHash).trim();
      let req;
      try { req = findReq(fromReq); } catch (e) {
        if (emptyHash) return { error: 'não consegui ler a solicitação ' + fromReq + ': ' + String(e && e.message || e) };
        Logger.log('[Access Requests] ⚠ não li a solicitação ' + fromReq + ' (' + e + ') — sigo sem marcar');
        req = null;
      }
      const pending = !!req && req.status === 'pending';
      if (emptyHash) {
        if (!req) return { error: 'solicitação ' + fromReq + ' não encontrada (user ' + u.username + ')' };
        if (!pending) return { error: 'a solicitação ' + fromReq + ' não está pendente (' + (req.status || '?') + ') — defina uma senha pro user ' + u.username };
        if (!/^[a-f0-9]{64}$/.test(req.passwordHash)) return { error: 'a solicitação ' + fromReq + ' está sem senha guardada — defina uma senha pro user ' + u.username };
        c.passwordHash = req.passwordHash;
        out.resolvedUsers.push({ username: String(u.username == null ? '' : u.username).toLowerCase().trim(), passwordHash: req.passwordHash });
      }
      if (pending) {
        out.approvals.push({ id: req.id, username: String(u.username == null ? '' : u.username).toLowerCase().trim(),
          hashFromRequest: emptyHash, email: req.email, fullName: req.fullName, lang: req.lang });
      } else if (req) {
        Logger.log('[Access Requests] fromRequest ' + fromReq + ' já está ' + req.status + ' — só publico o user, sem marcar de novo');
      }
    }
    clean.push(c);
  }
  data.users = clean;
  return out;
}

/**
 * Lê os USERS de um auth.js gerado pelo buildAuthJsContent_ (ou editado à mão, com cuidado):
 * pega o bloco 'const USERS = [ ... ];' e interpreta os objetos (chaves sem aspas ou com aspas,
 * strings "..." ou '...', arrays de strings, vírgula sobrando, comentários). Lança erro se não entender.
 * → [{ username, passwordHash, fullName, pages?, regions? }] (username/hash em minúsculas)
 */
function parseAuthJsUsers_(text) {
  const src = String(text == null ? '' : text);
  const m0 = /const\s+USERS\s*=\s*\[/.exec(src);
  if (!m0) throw new Error('bloco "const USERS = [" não encontrado');
  let i = m0.index + m0[0].length - 1;   // no '['
  const toks = [];
  let depth = 0;
  while (i < src.length) {
    const ch = src[i];
    if (/\s/.test(ch)) { i++; continue; }
    if (ch === '/' && src[i + 1] === '/') { const nl = src.indexOf('\n', i); i = nl < 0 ? src.length : nl + 1; continue; }
    if (ch === '/' && src[i + 1] === '*') { const e = src.indexOf('*/', i + 2); if (e < 0) throw new Error('comentário sem fim'); i = e + 2; continue; }
    if ('{}[],:'.indexOf(ch) >= 0) {
      toks.push({ t: ch });
      i++;
      if (ch === '[' || ch === '{') depth++;
      else if (ch === ']' || ch === '}') { depth--; if (depth === 0) break; }
      continue;
    }
    if (ch === '"' || ch === "'") {
      let j = i + 1;
      while (j < src.length && src[j] !== ch) { if (src[j] === '\\') j++; j++; }
      if (j >= src.length) throw new Error('string sem fim na posição ' + i);
      let body = src.slice(i + 1, j);
      if (ch === "'") {   // '...' → "..." pro JSON.parse: \' vira ', " ganha barra
        let conv = '';
        for (let k = 0; k < body.length; k++) {
          if (body[k] === '\\' && k + 1 < body.length) { conv += body[k + 1] === "'" ? "'" : '\\' + body[k + 1]; k++; }
          else conv += body[k] === '"' ? '\\"' : body[k];
        }
        body = conv;
      }
      toks.push({ t: 's', v: JSON.parse('"' + body + '"') });
      i = j + 1;
      continue;
    }
    const m = /^(?:[A-Za-z_$][\w$]*|-?\d+(?:\.\d+)?)/.exec(src.slice(i, i + 64));
    if (!m) throw new Error('caractere inesperado "' + ch + '" na posição ' + i);
    toks.push({ t: 'id', v: m[0] });
    i += m[0].length;
  }
  if (depth !== 0) throw new Error('bloco USERS sem fechamento');
  let p = 0;
  const peek = function () { return toks[p]; };
  const expect = function (t) { const k = toks[p++]; if (!k || k.t !== t) throw new Error('esperava "' + t + '" no token ' + (p - 1)); return k; };
  const value = function () {
    const k = peek();
    if (!k) throw new Error('fim inesperado');
    if (k.t === 's') { p++; return k.v; }
    if (k.t === 'id') {
      p++;
      if (k.v === 'true') return true;
      if (k.v === 'false') return false;
      if (k.v === 'null') return null;
      if (/^-?\d/.test(k.v)) return Number(k.v);
      throw new Error('valor não suportado: ' + k.v);
    }
    if (k.t === '[') {
      p++;
      const arr = [];
      while (peek() && peek().t !== ']') {
        arr.push(value());
        if (peek() && peek().t === ',') p++; else break;
      }
      expect(']');
      return arr;
    }
    if (k.t === '{') {
      p++;
      const o = {};
      while (peek() && peek().t !== '}') {
        const key = toks[p++];
        if (!key || (key.t !== 'id' && key.t !== 's')) throw new Error('chave inválida no token ' + (p - 1));
        expect(':');
        o[key.v] = value();
        if (peek() && peek().t === ',') p++; else break;
      }
      expect('}');
      return o;
    }
    throw new Error('token inesperado "' + k.t + '"');
  };
  const arr = value();
  if (!Array.isArray(arr)) throw new Error('USERS não é uma lista');
  return arr.filter(function (o) { return o && typeof o === 'object' && typeof o.username === 'string' && o.username.trim(); })
    .map(function (o) {
      const u = {
        username: o.username.toLowerCase().trim(),
        passwordHash: String(o.passwordHash == null ? '' : o.passwordHash).toLowerCase().trim(),
        fullName: String(o.fullName == null ? '' : o.fullName).trim(),
      };
      if (Array.isArray(o.pages)) u.pages = o.pages.map(function (x) { return String(x); });
      if (Array.isArray(o.regions)) u.regions = o.regions.map(function (x) { return String(x); });
      return u;
    });
}

/**
 * Merge à prova de auth.js velho: quando o painel manda `removed` (usernames que o admin apagou
 * DE PROPÓSITO), quem está no auth.js ATUAL do GitHub e não veio em `users` nem em `removed` é
 * MANTIDO (o painel pode ter carregado um auth.js velho do cache do CDN e não conhecer um aprovado
 * recente — sem isso, o próximo "Salvar e publicar" apagaria a pessoa). Sem `removed` = como antes.
 * Muta data.users (acrescenta no fim). → { kept:[usernames], warnings:[] }
 */
function accessReqMergeServerUsers_(data, ghFile) {
  const res = { kept: [], warnings: [] };
  if (!Array.isArray(data.removed)) return res;
  let serverUsers;
  let serverText = '';
  try {
    const b64 = String((ghFile && ghFile.content) || '').replace(/\s+/g, '');
    if (!b64) throw new Error('o GitHub não mandou o conteúdo do auth.js');
    serverText = Utilities.newBlob(Utilities.base64Decode(b64)).getDataAsString('UTF-8');
    serverUsers = parseAuthJsUsers_(serverText);
  } catch (e) {
    Logger.log('[Access Requests] ⚠ merge: não li os usuários do auth.js atual (' + e + ') — sigo sem merge');
    res.warnings.push('não consegui ler o auth.js atual pra conferir usuários novos — publiquei só a lista do painel (' + String(e && e.message || e) + ')');
    return res;
  }
  const inPayload = {};
  data.users.forEach(function (u) { if (u && u.username) inPayload[String(u.username).toLowerCase().trim()] = true; });
  const removed = {};
  data.removed.forEach(function (x) { if (x != null) removed[String(x).toLowerCase().trim()] = true; });
  // admins do auth.js atual: quem for mantido continua admin (o painel velho nem sabe que a pessoa existe)
  const serverAdmins = {};
  const am = /const\s+ADMIN_USERNAMES\s*=\s*\[([^\]]*)\]/.exec(serverText);
  if (am) {
    const are = /["']([^"']+)["']/g;
    let x;
    while ((x = are.exec(am[1]))) serverAdmins[x[1].toLowerCase().trim()] = true;
  }
  const adminsNow = {};
  (Array.isArray(data.admins) ? data.admins : []).forEach(function (a) { adminsNow[String(a).toLowerCase().trim()] = true; });
  serverUsers.forEach(function (su) {
    const key = su.username;
    if (!key || inPayload[key] || removed[key]) return;
    if (!/^[a-z0-9._-]+$/.test(key) || !/^[a-f0-9]{64}$/.test(su.passwordHash) || !su.fullName) {
      res.warnings.push('usuário "' + key + '" do auth.js atual está mal formado — não mantive');
      return;
    }
    const u = { username: key, passwordHash: su.passwordHash, fullName: su.fullName };
    if (Array.isArray(su.pages) && su.pages.length) {
      // restrito continua restrito: lista de páginas sumir = acesso TOTAL, então nada de
      // descartar a lista inteira por causa de 1 entrada estranha ou de mais de 20 páginas
      const pl = [];
      su.pages.forEach(function (p) { const v = String(p == null ? '' : p).toLowerCase().trim(); if (v && pl.indexOf(v) < 0) pl.push(v); });
      if (!pl.length) {
        res.warnings.push('usuário "' + key + '" do auth.js atual tem lista de páginas vazia/estranha — não mantive');
        return;
      }
      u.pages = pl;
    }
    if (Array.isArray(su.regions)) {
      const rl = [];   // só os países conhecidos; desconhecido some (região é conveniência, não segurança)
      su.regions.forEach(function (r) { const n = accessReqCanonicalCountry_(r); if (n && rl.indexOf(n) < 0) rl.push(n); });
      if (rl.length) u.regions = rl;
    }
    data.users.push(u);
    inPayload[key] = true;
    res.kept.push(key);
    if (serverAdmins[key] && !adminsNow[key] && Array.isArray(data.admins)) {
      data.admins.push(key);
      adminsNow[key] = true;
    }
  });
  if (res.kept.length) Logger.log('[Access Requests] merge: mantidos do auth.js atual: ' + res.kept.join(', '));
  return res;
}

/**
 * DEPOIS do commit ok: marca as solicitações (fromRequest pendentes) como approved — final username/
 * páginas/regiões, quem e quando, hash apagado — e manda o e-mail pra pessoa (a menos que
 * notifyRequesters === false). Falha aqui vira `warnings`, nunca derruba o commit.
 * Acrescenta approvedRequests / resolvedUsers / keptFromServer na resposta.
 */
function accessReqAfterCommit_(data, prep, merge, out) {
  out.approvedRequests = [];
  out.resolvedUsers = (prep && prep.resolvedUsers) || [];
  out.keptFromServer = (merge && merge.kept) || [];
  const warnings = ((merge && merge.warnings) || []).slice();
  // lista nova de usernames pro requestAccess barrar repetido já (sem esperar o Pages atualizar)
  try {
    CacheService.getScriptCache().put(ACCESS_REQ.usersCacheKey,
      JSON.stringify(data.users.map(function (u) { return String(u.username).toLowerCase().trim(); })), 600);
  } catch (e) {}
  const approvals = (prep && prep.approvals) || [];
  if (approvals.length) {
    const actor = String(data.actorUsername || '').toLowerCase().trim();
    const byUser = {};
    data.users.forEach(function (u) { byUser[String(u.username).toLowerCase().trim()] = u; });
    const done = [];
    try {
      accessReqWithLock_(function () {
        const ctx = accessReqSheet_(true);
        const rows = accessReqRows_(ctx);
        const now = new Date();
        approvals.forEach(function (a) {
          const r = rows.find(function (x) { return x.id === a.id; });
          if (!r || r.status !== 'pending') { warnings.push('a solicitação ' + a.id + ' não estava mais pendente — não marquei de novo'); return; }
          const u = byUser[a.username] || {};
          const pages = Array.isArray(u.pages) ? u.pages.map(function (p) { return String(p).toLowerCase().trim(); }) : [];
          const regions = Array.isArray(u.regions) ? u.regions.slice() : [];
          accessReqSetCells_(ctx, r.row, {
            'Status': 'approved', 'Resolved At': now, 'Resolved By': accessReqCell_(actor),
            'Final Username': accessReqCell_(a.username), 'Final Pages': accessReqCell_(pages.join(', ')),
            'Final Regions': accessReqCell_(regions.join(', ')), 'Password Hash': '',
          });
          done.push({ a: a, pages: pages });
          out.approvedRequests.push(a.id);
        });
      });
    } catch (e) {
      Logger.log('[Access Requests] ⚠ commit ok, mas não marquei as solicitações: ' + (e && e.stack || e));
      warnings.push('auth.js commitado, mas não consegui marcar as solicitações como aprovadas: ' + String(e && e.message || e));
    }
    if (out.approvedRequests.length) Logger.log('[Access Requests] aprovadas por ' + actor + ': ' + out.approvedRequests.join(', '));
    if (data.notifyRequesters !== false) {
      done.forEach(function (d) {
        try { accessReqMailApproved_(d.a.email, d.a.lang, d.a.fullName, d.a.username, d.pages, d.a.hashFromRequest); } catch (e) {
          Logger.log('[Access Requests] ⚠ e-mail de aprovação de ' + d.a.id + ' falhou: ' + e);
          warnings.push('não consegui mandar o e-mail de aprovação de ' + d.a.id + ': ' + String(e && e.message || e));
        }
      });
    }
  }
  if (warnings.length) out.warnings = warnings;
  return out;
}

/** ▶ Rodar no editor (opcional): cria/abre a planilha de solicitações e loga o link + quem recebe o aviso. */
function setupAccessRequests() {
  const ctx = accessReqWithLock_(function () { return accessReqSheet_(true); });
  const url = ctx.ss.getUrl();
  Logger.log('[Access Requests] planilha: ' + url);
  Logger.log('[Access Requests] aviso de nova solicitação vai pra: ' + accessReqNotifyTo_());
  return url;
}


// ================================================================
// v5.34: RECRUITMENT — leitura da aba "Recruitment"
//
// Aba tem múltiplas seções (resumo current, lista de vagas current,
// resumo histórico, lista histórica). Aqui pegamos só as duas
// primeiras (as "current") — que é o que importa pro recruitment.html.
//
// Identificamos as seções pelos cabeçalhos:
//   - Summary current:   "Country | Open | Shortlisted | Training |
//                          Offboarding | Currently Active | Offboarded | Hired"
//   - Demand current:    "Country | Sourcing City | Demand Raised On | ..."
//
// Parsing é defensivo a mudanças menores na ordem das colunas — usa
// `indexOf` por nome de coluna em vez de índices fixos.
// ================================================================

function getRecruitmentData_() {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = getSheetWithFallback_(ss, CONFIG.recruitmentSheet,
    ['Recruitment', 'RECRUITMENT', 'recruitment', 'Recrutamento']);
  if (!sheet) {
    return { summary: [], demand: [], error: 'aba Recruitment não encontrada' };
  }

  const data = sheet.getDataRange().getValues();
  let summary = [];
  let demand = [];
  let summaryHeaderRow = -1;
  let demandHeaderRow = -1;

  // Primeira passada: localiza as linhas de header de cada seção.
  for (let i = 0; i < data.length; i++) {
    const row = data[i].map(c => String(c == null ? '' : c).trim());
    // Summary current: tem 'Currently Active'
    if (summaryHeaderRow < 0 &&
        row.indexOf('Country') >= 0 &&
        row.indexOf('Currently Active') >= 0 &&
        row.indexOf('Open') >= 0) {
      summaryHeaderRow = i;
    }
    // Demand current: tem 'Sourcing City' e 'Demand Raised On'
    if (demandHeaderRow < 0 &&
        row.indexOf('Country') >= 0 &&
        row.indexOf('Sourcing City') >= 0 &&
        row.indexOf('Demand Raised On') >= 0) {
      demandHeaderRow = i;
    }
    if (summaryHeaderRow >= 0 && demandHeaderRow >= 0) break;
  }

  // --- Parse summary section ---
  if (summaryHeaderRow >= 0) {
    const headers = data[summaryHeaderRow].map(c => String(c == null ? '' : c).trim());
    const idx = name => headers.indexOf(name);
    const cols = {
      country: idx('Country'),
      open: idx('Open'),
      shortlisted: idx('Shortlisted'),
      training: idx('Training'),
      offboarding: idx('Offboarding'),
      currentlyActive: idx('Currently Active'),
      offboarded: idx('Offboarded'),
      hired: idx('Hired'),
    };
    for (let i = summaryHeaderRow + 1; i < data.length; i++) {
      const row = data[i];
      const country = String(row[cols.country] || '').trim();
      if (!country) break;                  // bloco terminou
      if (country === 'Sum' || country === 'Total') continue;  // pula linha de soma
      // Se virou outro header de seção, para
      if (country === 'Country') break;
      summary.push({
        country: country,
        open:            Number(row[cols.open]) || 0,
        shortlisted:     Number(row[cols.shortlisted]) || 0,
        training:        Number(row[cols.training]) || 0,
        offboarding:     Number(row[cols.offboarding]) || 0,
        currentlyActive: Number(row[cols.currentlyActive]) || 0,
        offboarded:      Number(row[cols.offboarded]) || 0,
        hired:           Number(row[cols.hired]) || 0,
      });
    }
  }

  // --- Parse demand section ---
  if (demandHeaderRow >= 0) {
    const headers = data[demandHeaderRow].map(c => String(c == null ? '' : c).trim());
    const idx = name => headers.indexOf(name);
    const cols = {
      country: idx('Country'),
      city:    idx('Sourcing City'),
      raisedOn: idx('Demand Raised On'),
      candidate: headers.findIndex(h => /Shortlisted.*Candidate.*Name/i.test(h)),
      status:  idx('Status'),
      remarks: idx('Remarks'),
      totalLeads: idx('TOTAL LEADS'),
      leadsCalled: headers.findIndex(h => /LEADS CALLED/i.test(h)),
    };
    for (let i = demandHeaderRow + 1; i < data.length; i++) {
      const row = data[i];
      const country = String(row[cols.country] || '').trim();
      if (!country) break;                  // bloco terminou
      if (country === 'Country') break;     // próximo header de seção
      const status = String(row[cols.status] || '').trim();
      // Filtra histórico — só interessam vagas "current" (Open/Shortlisted/On Hold)
      // Se status for Hired/Cancelled/Replaced, ignora
      const isCurrent = /^(open|shortlisted|on hold|in progress)$/i.test(status);
      if (!isCurrent) continue;
      demand.push({
        country: country,
        city:    String(row[cols.city] || '').trim(),
        raisedOn: row[cols.raisedOn] instanceof Date
                    ? Utilities.formatDate(row[cols.raisedOn], 'America/Sao_Paulo', 'yyyy-MM-dd')
                    : String(row[cols.raisedOn] || '').trim(),
        candidate: cols.candidate >= 0 ? String(row[cols.candidate] || '').trim() : '',
        status:    status,
        remarks:   cols.remarks >= 0 ? String(row[cols.remarks] || '').trim() : '',
        totalLeads: cols.totalLeads >= 0 ? (Number(row[cols.totalLeads]) || 0) : 0,
        leadsCalled: cols.leadsCalled >= 0 ? (Number(row[cols.leadsCalled]) || 0) : 0,
      });
    }
  }

  return {
    summary: summary,
    demand: demand,
    generatedAt: new Date().toISOString(),
  };
}


// ================================================================
// FOGO CRUZADO — Overlay de risco/crime no mapa do dashboard (v5.41)
// ================================================================
/**
 * Proxy + cache pra API do Fogo Cruzado (https://api.fogocruzado.org.br/docs).
 * Dataset gratuito de tiroteios/disparos com cobertura nas regiões metropolitanas
 * de RJ (desde 2016), PE (2018), BA (2022) e PA (2023). Requer cadastro free.
 *
 * SETUP (uma vez):
 *   1. User cria conta em https://api.fogocruzado.org.br/sign-up e aguarda aprovação.
 *   2. No Apps Script: Project Settings → Script Properties, adiciona:
 *      - FOGO_CRUZADO_EMAIL    = email da conta
 *      - FOGO_CRUZADO_PASSWORD = senha
 *
 * Sem as credenciais setadas, o endpoint retorna error explicativo (não quebra
 * o dashboard — o overlay simplesmente fica desabilitado).
 *
 * Cache:
 *   - Token JWT: 50min (validade é 1h, deixa margem)
 *   - Resultado da query: 6h (dataset é diário, não precisa ser tempo real)
 *   - State UUIDs: persistido em ScriptProperties (descoberto 1x)
 */
const FC_API_BASE = 'https://api-service.fogocruzado.org.br/api/v2';
const FC_TARGET_STATES = ['Rio de Janeiro', 'Pernambuco', 'Bahia', 'Pará'];
const FC_TOKEN_CACHE_KEY = 'fogo_cruzado_token';
const FC_TOKEN_CACHE_SEC = 50 * 60;      // 50min (token vive 1h)
const FC_RESULT_CACHE_PREFIX = 'fogo_cruzado_result_';
const FC_RESULT_CACHE_SEC = 6 * 3600;    // 6h
const FC_STATE_IDS_PROP = 'FOGO_CRUZADO_STATE_IDS';

function getCrimeOverlay_(days) {
  const props = PropertiesService.getScriptProperties();
  const email = props.getProperty('FOGO_CRUZADO_EMAIL');
  const pass  = props.getProperty('FOGO_CRUZADO_PASSWORD');
  if (!email || !pass) {
    return {
      success: false,
      error: 'Credenciais Fogo Cruzado não configuradas. Setar FOGO_CRUZADO_EMAIL e FOGO_CRUZADO_PASSWORD em Script Properties.',
      points: [],
    };
  }

  // Cache check antes de qualquer chamada externa
  const cache = CacheService.getScriptCache();
  const cacheKey = FC_RESULT_CACHE_PREFIX + days;
  const cached = cache.get(cacheKey);
  if (cached) {
    try {
      const parsed = JSON.parse(cached);
      parsed._fromCache = true;
      return parsed;
    } catch (e) { /* cache corrompido, refaz */ }
  }

  try {
    const stateIds = fogoCruzadoStateIds_();
    if (!stateIds || stateIds.length === 0) {
      return { success: false, error: 'Não foi possível descobrir UUIDs dos estados.', points: [] };
    }

    // Janela de datas (YYYY-MM-DD, fuso UTC pra simplicidade — API usa BRT)
    const today = new Date();
    const start = new Date(today.getTime() - days * 86400000);
    const fmt = function (d) { return Utilities.formatDate(d, 'America/Sao_Paulo', 'yyyy-MM-dd'); };
    const initialdate = fmt(start);
    const finaldate = fmt(today);

    // Pagina cada estado. Limite total pra evitar payload gigante.
    const MAX_POINTS = 5000;
    const TAKE = 200;
    const points = [];
    let totalRaw = 0;

    for (let i = 0; i < stateIds.length && points.length < MAX_POINTS; i++) {
      const stateId = stateIds[i];
      let page = 1;
      while (points.length < MAX_POINTS) {
        const url = FC_API_BASE + '/occurrences'
          + '?order=DESC'
          + '&page=' + page
          + '&take=' + TAKE
          + '&idState=' + encodeURIComponent(stateId)
          + '&initialdate=' + initialdate
          + '&finaldate=' + finaldate;
        const res = fogoCruzadoAuthedFetch_(url);
        if (!res || res.code !== 200 || !Array.isArray(res.data)) break;

        totalRaw += res.data.length;
        res.data.forEach(function (o) {
          if (points.length >= MAX_POINTS) return;
          const lat = parseFloat(o.latitude);
          const lng = parseFloat(o.longitude);
          if (!isFinite(lat) || !isFinite(lng)) return;
          const victims = Array.isArray(o.victims) ? o.victims : [];
          const deaths = victims.filter(function (v) { return v && String(v.situation || '').toLowerCase() === 'dead'; }).length;
          points.push({
            lat: lat,
            lng: lng,
            date: o.date || '',
            city: (o.city && o.city.name) || '',
            state: (o.state && o.state.name) || '',
            reason: (o.contextInfo && o.contextInfo.mainReason && o.contextInfo.mainReason.name) || '',
            policeAction: !!o.policeAction,
            victims: victims.length,
            deaths: deaths,
          });
        });

        const meta = res.pageMeta || {};
        if (!meta.hasNextPage) break;
        page++;
        if (page > 50) break; // hard stop defensivo
      }
    }

    const result = {
      success: true,
      points: points,
      days: days,
      generatedAt: new Date().toISOString(),
      windowStart: initialdate,
      windowEnd: finaldate,
      totalRawFetched: totalRaw,
      capped: points.length >= MAX_POINTS,
    };
    // CacheService tem limite de 100KB por valor — só cacheia se couber
    try {
      const serialized = JSON.stringify(result);
      if (serialized.length < 95000) {
        cache.put(cacheKey, serialized, FC_RESULT_CACHE_SEC);
      } else {
        Logger.log('[Fogo Cruzado] resultado grande demais pra cache (' + serialized.length + 'b)');
      }
    } catch (e) { /* skip cache */ }
    return result;
  } catch (e) {
    Logger.log('[Fogo Cruzado] erro: ' + e.message);
    return { success: false, error: 'Erro ao consultar Fogo Cruzado: ' + e.message, points: [] };
  }
}

/**
 * Retorna array de UUIDs dos 4 estados-alvo. Descobre via /states na 1ª vez
 * e persiste em ScriptProperties. Se a aba states mudar, basta apagar a property.
 */
function fogoCruzadoStateIds_() {
  const props = PropertiesService.getScriptProperties();
  const cached = props.getProperty(FC_STATE_IDS_PROP);
  if (cached) {
    try { return JSON.parse(cached); } catch (e) { /* refaz */ }
  }
  const res = fogoCruzadoAuthedFetch_(FC_API_BASE + '/states');
  if (!res || !Array.isArray(res.data)) return [];
  const targetSet = {};
  FC_TARGET_STATES.forEach(function (n) { targetSet[n.toLowerCase()] = true; });
  const ids = res.data
    .filter(function (s) { return s && s.name && targetSet[String(s.name).toLowerCase()]; })
    .map(function (s) { return s.id; });
  if (ids.length > 0) {
    props.setProperty(FC_STATE_IDS_PROP, JSON.stringify(ids));
  }
  return ids;
}

/**
 * GET autenticado: pega token do cache (ou faz login), chama URL com Bearer.
 * Se der 401, força refresh do token e tenta 1x mais.
 */
function fogoCruzadoAuthedFetch_(url) {
  let token = fogoCruzadoToken_(false);
  let res = fogoCruzadoRawFetch_(url, token);
  if (res && res.code === 401) {
    // Token expirou — força novo login e tenta de novo
    token = fogoCruzadoToken_(true);
    res = fogoCruzadoRawFetch_(url, token);
  }
  return res;
}

function fogoCruzadoRawFetch_(url, token) {
  const opts = {
    method: 'get',
    headers: { 'Authorization': 'Bearer ' + token },
    muteHttpExceptions: true,
  };
  const r = UrlFetchApp.fetch(url, opts);
  const txt = r.getContentText();
  try {
    const j = JSON.parse(txt);
    j.code = j.code || r.getResponseCode();
    return j;
  } catch (e) {
    return { code: r.getResponseCode(), error: txt.slice(0, 200) };
  }
}

/**
 * Login no Fogo Cruzado, retorna accessToken. Cacheia por 50min.
 * forceRefresh=true ignora o cache.
 */
function fogoCruzadoToken_(forceRefresh) {
  const cache = CacheService.getScriptCache();
  if (!forceRefresh) {
    const t = cache.get(FC_TOKEN_CACHE_KEY);
    if (t) return t;
  }
  const props = PropertiesService.getScriptProperties();
  const email = props.getProperty('FOGO_CRUZADO_EMAIL');
  const pass  = props.getProperty('FOGO_CRUZADO_PASSWORD');
  if (!email || !pass) throw new Error('FOGO_CRUZADO_EMAIL/PASSWORD não configurados');

  const r = UrlFetchApp.fetch(FC_API_BASE + '/auth/login', {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({ email: email, password: pass }),
    muteHttpExceptions: true,
  });
  const code = r.getResponseCode();
  let j;
  try { j = JSON.parse(r.getContentText()); } catch (e) {
    throw new Error('Login Fogo Cruzado retornou resposta inválida (code ' + code + ')');
  }
  if (code !== 200 && code !== 201) {
    throw new Error('Login Fogo Cruzado falhou: ' + (j && j.msg ? j.msg : 'code ' + code));
  }
  const token = j && j.data && j.data.accessToken;
  if (!token) throw new Error('Login Fogo Cruzado: accessToken não veio na resposta');
  cache.put(FC_TOKEN_CACHE_KEY, token, FC_TOKEN_CACHE_SEC);
  return token;
}


// ================================================================
// DOCUMENTOS DOS MOTORISTAS (v5.76) — driver-docs.html
//
// O motorista escolhe país -> nome -> preenche documento (CPF/DNI/...)
// + habilitação (CNH) e sobe as fotos. As fotos vão pro Drive em:
//
//   Drive / LATAM Driver Documents / <País> / <Nome do motorista> /
//
// (as pastas são criadas sob demanda conforme os motoristas respondem)
// e uma linha de metadados vai pra aba 'Driver Documents' da MASTERSHEET.
//
// PRIVACIDADE: são documentos de identidade. Ao contrário dos outros
// uploads do projeto, estes arquivos NAO recebem "anyone with link" —
// ficam restritos a quem tem acesso ao Drive da conta do script.
// ================================================================

/** Sanitiza um nome pra virar nome de pasta no Drive (mantém acentos). */
function safeDocsFolderName_(name) {
  const clean = String(name || '')
    .replace(/[\/\\\r\n\t]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, 120);
  return clean || 'Sem nome';
}

/**
 * Pasta do motorista no Drive: raiz > país > nome do motorista.
 * Cria o que estiver faltando. Retorna o Folder do motorista.
 */
function getDriverDocsFolder_(country, driverName) {
  const rootName = CONFIG.driverDocsFolderName;
  const rootIt = DriveApp.getFoldersByName(rootName);
  const root = rootIt.hasNext() ? rootIt.next() : DriveApp.createFolder(rootName);

  const countryName = safeDocsFolderName_(country);
  const cIt = root.getFoldersByName(countryName);
  const countryFolder = cIt.hasNext() ? cIt.next() : root.createFolder(countryName);

  const driverFolderName = safeDocsFolderName_(driverName);
  const dIt = countryFolder.getFoldersByName(driverFolderName);
  return dIt.hasNext() ? dIt.next() : countryFolder.createFolder(driverFolderName);
}

// v6.02: documentos do CARRO (registration + insurance), depois dos do motorista. Colunas N/O,
// acrescentadas no fim da aba que já existe (driverDocsCarCols_).
const DRIVER_DOCS_CAR_HEADERS_ = ['Registration URL', 'Insurance URL'];

/** Colunas (1-based) de Registration/Insurance na aba; cria no fim se ainda não existem. */
function driverDocsCarCols_(sheet) {
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const head = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h) { return String(h || '').trim(); });
  return DRIVER_DOCS_CAR_HEADERS_.map(function(name) {
    let i = head.indexOf(name);
    if (i < 0) {
      head.push(name);
      i = head.length - 1;
      sheet.getRange(1, i + 1).setValue(name).setFontWeight('bold').setBackground('#f0f0f0');
    }
    return i + 1;
  });
}

/** Garante a aba 'Driver Documents' com cabeçalho. */
function ensureDriverDocsSheet_() {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  let sheet = ss.getSheetByName(CONFIG.driverDocsSheet);
  if (sheet) return sheet;

  sheet = ss.insertSheet(CONFIG.driverDocsSheet);
  const headers = [
    'Timestamp', 'Session ID', 'Country', 'Driver Name', 'Driver Email',
    'Doc Type', 'Doc Number', 'License Number', 'License Expiry',
    'Folder URL', 'Front URL', 'Back URL', 'Extra URLs'
  ].concat(DRIVER_DOCS_CAR_HEADERS_);
  sheet.appendRow(headers);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#f0f0f0');
  sheet.setFrozenRows(1);
  return sheet;
}

/**
 * Sobe uma foto (base64) pra pasta do motorista.
 * fileObj: { name, base64, slot }  slot: 'cnh-frente' | 'cnh-verso' | 'extra'
 * Retorna a URL do arquivo no Drive (privada — sem sharing público).
 */
function uploadDriverDocFile_(folder, fileObj, driverName) {
  if (!fileObj || !fileObj.base64) return '';

  const cleanBase64 = String(fileObj.base64).replace(/^data:[^;]+;base64,/, '');
  const mimeMatch = String(fileObj.base64).match(/^data:([^;]+);base64,/);
  const mime = mimeMatch ? mimeMatch[1] : 'image/jpeg';
  let ext = String(mime.split('/')[1] || 'jpg').toLowerCase();
  if (ext === 'jpeg') ext = 'jpg';

  const ts = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyy-MM-dd_HH-mm');
  const safeDriver = String(driverName || 'motorista')
    .replace(/[^a-z0-9]/gi, '_').toLowerCase().slice(0, 40);
  const safeSlot = String(fileObj.slot || 'doc')
    .replace(/[^a-z0-9-]/gi, '_').toLowerCase();
  const filename = safeSlot + '_' + safeDriver + '_' + ts + '.' + ext;

  const blob = Utilities.newBlob(Utilities.base64Decode(cleanBase64), mime, filename);
  const file = folder.createFile(blob);
  // Sem setSharing de propósito: documento de identidade não vira link público.
  return file.getUrl();
}

/**
 * Salva o envio de documentos de um motorista.
 *
 * Payload:
 * {
 *   type: 'submitDriverDocs',
 *   country: 'Brazil',
 *   driverName: 'Fulano de Tal',
 *   driverEmail: 'fulano@...',
 *   docType: 'CPF',                 // rótulo do documento no país (CPF/DNI/RUT/...)
 *   docNumber: '123.456.789-00',
 *   licenseNumber: '01234567890',
 *   licenseExpiry: '2028-04-30',    // opcional, YYYY-MM-DD
 *   files: [ { name, base64, slot }, ... ]   // slot: cnh-frente | cnh-verso | extra
 * }
 */
function submitDriverDocs_(data) {
  if (!data || !String(data.driverName || '').trim()) {
    return { success: false, error: 'driverName obrigatório' };
  }
  if (!String(data.country || '').trim()) {
    return { success: false, error: 'country obrigatório' };
  }
  // v6.02: carOnly = motorista que já tinha mandado os documentos dele manda só os do carro.
  const carOnly = data.carOnly === true;
  if (!carOnly && !String(data.docNumber || '').trim()) {
    return { success: false, error: 'número do documento obrigatório' };
  }
  if (!carOnly && !String(data.licenseNumber || '').trim()) {
    return { success: false, error: 'número da habilitação obrigatório' };
  }
  const files = Array.isArray(data.files) ? data.files.slice(0, 8) : [];
  if (files.length === 0) {
    return { success: false, error: 'nenhuma foto enviada' };
  }
  const hasSlot = function(slot) { return files.some(function(f) { return f && f.slot === slot && f.base64; }); };
  if (carOnly && !hasSlot('car-registration') && !hasSlot('car-insurance')) {
    return { success: false, error: 'faltam as fotos dos documentos do carro' };
  }

  const driverName = String(data.driverName).trim();
  const country = String(data.country).trim();

  let folder;
  try {
    folder = getDriverDocsFolder_(country, driverName);
  } catch (err) {
    Logger.log('[Driver Docs] erro criando pasta: ' + err);
    return { success: false, error: 'não foi possível criar a pasta no Drive: ' + err };
  }

  let frontUrl = '', backUrl = '', regUrl = '', insUrl = '';
  const extras = [];
  let failed = 0;
  for (let i = 0; i < files.length; i++) {
    try {
      const url = uploadDriverDocFile_(folder, files[i], driverName);
      if (!url) { failed++; continue; }
      const slot = String(files[i].slot || '');
      if (slot === 'cnh-frente' && !frontUrl) frontUrl = url;
      else if (slot === 'cnh-verso' && !backUrl) backUrl = url;
      else if (slot === 'car-registration' && !regUrl) regUrl = url;
      else if (slot === 'car-insurance' && !insUrl) insUrl = url;
      else extras.push(url);
    } catch (err) {
      failed++;
      Logger.log('[Driver Docs] erro upload arquivo #' + (i + 1) + ': ' + err);
    }
  }

  const uploaded = (frontUrl ? 1 : 0) + (backUrl ? 1 : 0) + (regUrl ? 1 : 0) + (insUrl ? 1 : 0) + extras.length;
  if (uploaded === 0) {
    return { success: false, error: 'falha ao subir as fotos pro Drive' };
  }

  const sheet = ensureDriverDocsSheet_();
  const sessionId = Utilities.getUuid();
  const row = [
    new Date(),
    sessionId,
    country,
    driverName,
    String(data.driverEmail || '').trim(),
    String(data.docType || '').trim(),
    String(data.docNumber || '').trim(),
    String(data.licenseNumber || '').trim(),
    String(data.licenseExpiry || '').trim(),
    folder.getUrl(),
    frontUrl,
    backUrl,
    extras.join('\n')
  ];

  const lock = LockService.getScriptLock();
  let gotLock = false;
  try { gotLock = lock.tryLock(20000); } catch (e) { gotLock = false; }
  try {
    // v6.02: Registration/Insurance nas colunas achadas pelo nome (aba antiga ganha as 2 no fim).
    if (regUrl || insUrl) {
      const carCols = driverDocsCarCols_(sheet);
      while (row.length < Math.max(carCols[0], carCols[1])) row.push('');
      row[carCols[0] - 1] = regUrl;
      row[carCols[1] - 1] = insUrl;
    }
    sheet.appendRow(row);
  } finally {
    if (gotLock) { try { lock.releaseLock(); } catch (e) {} }
  }

  Logger.log('[Driver Docs] ' + (carOnly ? '[só carro] ' : '') + country + ' / ' + driverName + ' — ' + uploaded +
             ' arquivo(s), ' + failed + ' falha(s), pasta ' + folder.getUrl());

  return {
    success: true,
    sessionId: sessionId,
    folderUrl: folder.getUrl(),
    uploaded: uploaded,
    failed: failed,
    car: { registration: !!regUrl, insurance: !!insUrl },
    message: 'Documentos recebidos'
  };
}

/**
 * Lista quem já enviou documentos (só nome/país/data — NUNCA número de
 * documento, porque este endpoint é público como todos os GET do Web App).
 * Usado pelo driver-docs.html pra avisar "você já enviou em ...".
 */
function getDriverDocsStatus_() {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = ss.getSheetByName(CONFIG.driverDocsSheet);
  if (!sheet || sheet.getLastRow() < 2) return [];

  const data = sheet.getDataRange().getValues();
  // Headers: Timestamp | Session ID | Country | Driver Name | ... | Doc Number (G) | ... | Registration URL | Insurance URL
  // v6.02: timestamp = último envio dos documentos DO MOTORISTA (linha com número do documento);
  // carTimestamp = último envio com registration E insurance do carro.
  const head = (data[0] || []).map(function(h) { return String(h || '').trim(); });
  const iReg = head.indexOf(DRIVER_DOCS_CAR_HEADERS_[0]), iIns = head.indexOf(DRIVER_DOCS_CAR_HEADERS_[1]);
  const byName = {};
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[0]) continue;
    const name = String(row[3] || '').trim();
    if (!name) continue;
    const tsRaw = row[0];
    const ts = (tsRaw instanceof Date) ? tsRaw.toISOString() : String(tsRaw || '');
    const key = name.toLowerCase();
    const b = byName[key] || (byName[key] = { name: name, country: String(row[2] || '').trim(), timestamp: '', carTimestamp: '' });
    if (String(row[6] || '').trim() && ts > b.timestamp) { b.timestamp = ts; b.country = String(row[2] || '').trim() || b.country; }
    if (iReg >= 0 && iIns >= 0 && String(row[iReg] || '').trim() && String(row[iIns] || '').trim() && ts > b.carTimestamp) b.carTimestamp = ts;
  }
  Object.keys(byName).forEach(function(k) { if (!byName[k].timestamp) delete byName[k]; });
  return Object.keys(byName).map(function (k) { return byName[k]; });
}

// ================================================================
// v5.91: HR GLOBAL (2027) — cadastro global dos motoristas Street View
// ----------------------------------------------------------------
// Formulário público driver-registration.html → POST saveGlobalDriver.
// Grava numa planilha NOVA ("HR Global"), NUNCA na Mastersheet. A Mastersheet
// só é LIDA, pra copiar a aba HR pra cá (setupHrGlobal / syncHrGlobalFromMastersheet).
//
// Abas da planilha HR Global:
//   Busca                   → digita nome/e-mail/telefone/documento e vê a ficha inteira
//   Todos                   → 1 linha por motorista (a fonte; o formulário escreve aqui)
//   <país> (Brazil, …)      → FILTER de Todos por país (só leitura; criada sob demanda)
//   Respostas do formulário → log de cada envio (append-only, com o que mudou)
//
// SETUP (uma vez, no editor do Apps Script): rodar setupHrGlobal(). Cria a planilha
// na conta dona do script, copia a HR e loga a URL. O id fica em Script Properties
// (HR_GLOBAL_SPREADSHEET_ID). Pra usar uma planilha que já existe, crie a propriedade
// com o id antes de rodar. Pode rodar de novo: não duplica (casa por e-mail/nome) e
// só completa células vazias — nunca apaga nem sobrescreve o que já está na HR Global.
// ================================================================
const HR_GLOBAL = {
  propKey: 'HR_GLOBAL_SPREADSHEET_ID',
  title: 'HR Global — Street View Drivers',
  allSheet: 'Todos',
  searchSheet: 'Busca',
  logSheet: 'Respostas do formulário',
  program: 'Street View',
  searchMaxMatches: 8,
  regionOrder: ['LATAM', 'NA', 'APAC', 'EMEA'],
  regionColors: { LATAM: '#16A34A', NA: '#2563EB', APAC: '#D97706', EMEA: '#7C3AED' },
};

// Colunas da aba Todos, nesta ordem. Os nomes vindos da HR da Mastersheet ficam IGUAIS
// (inclusive o typo "Full Adress") pra cópia casar 1:1; os outros são do formulário
// global. Coluna nova que aparecer na HR da Mastersheet entra no fim, sozinha.
const HRG_HEADERS_ = [
  'Driver Full Name', 'Region', 'Country', 'Country Code', 'Situation', 'Type', 'Program',
  'First and Second Name', 'Surname', 'Corporate E-mail', 'Personal E-mail', 'Phone Number',
  'State / Province', 'City', 'Zip Code', 'Full Adress', 'Nationality', 'Date of Birth', 'Age',
  'Id Type', 'Id Number', 'Driver License Number', 'Driver License Expiry', 'Emergency Contact',
  'Company Tax ID', 'CNPJ (Brazil)', 'Preferred Language', 'Driver Notes',
  'Per Hour Salary (USD)', 'Previous Rate (USD)', 'Joining Date/Renovation Date', 'First Joining Date', 'End Date',
  'Ramp Card Last 4', 'Virtual Ramp Card Last 4', 'Previous Corporate E-mail', 'PAYHAWK NAME', 'Feedback',
  'FILE LINK', 'Document URL (do not edit)', 'Home Lat', 'Home Lng',
  'Source', 'Form Status', 'Form Submitted At', 'Last Updated',
];
// Datas ficam como TEXTO yyyy-MM-dd (igual Work Confirmations): não escorregam de fuso e
// leem igual em qualquer locale. Colunas de controle não entram no "o que mudou" do log.
const HRG_DATE_HEADERS_ = ['Date of Birth', 'Driver License Expiry', 'Joining Date/Renovation Date', 'First Joining Date', 'End Date'];
const HRG_META_HEADERS_ = ['Source', 'Form Status', 'Form Submitted At', 'Last Updated', 'Program', 'Type'];
const HRG_LOG_HEADERS_ = ['Submitted At', 'Result', 'Region', 'Country', 'Driver Full Name', 'Personal E-mail',
                          'Corporate E-mail', 'Changes', 'Lang', 'Payload (JSON)'];

// Países por região — ISO alfa-2 : nome em inglês (= valor gravado na coluna Country).
// ⚠ MESMA lista do REGIONS em driver-registration.html: mudou lá, muda aqui.
const HRG_REGIONS_ = {
  LATAM: 'AR:Argentina|BO:Bolivia|BR:Brazil|CL:Chile|CO:Colombia|CR:Costa Rica|CU:Cuba|DO:Dominican Republic|EC:Ecuador|SV:El Salvador|GT:Guatemala|HT:Haiti|HN:Honduras|JM:Jamaica|MX:Mexico|NI:Nicaragua|PA:Panama|PY:Paraguay|PE:Peru|PR:Puerto Rico|UY:Uruguay|VE:Venezuela|AG:Antigua and Barbuda|AW:Aruba|BS:Bahamas|BB:Barbados|BZ:Belize|KY:Cayman Islands|CW:Curaçao|DM:Dominica|GD:Grenada|GY:Guyana|KN:Saint Kitts and Nevis|LC:Saint Lucia|VC:Saint Vincent and the Grenadines|SR:Suriname|TT:Trinidad and Tobago',
  NA: 'US:United States|CA:Canada|BM:Bermuda',
  APAC: 'AU:Australia|NZ:New Zealand|JP:Japan|KR:South Korea|TW:Taiwan|HK:Hong Kong|MO:Macao|CN:China|MN:Mongolia|IN:India|PK:Pakistan|BD:Bangladesh|LK:Sri Lanka|NP:Nepal|BT:Bhutan|MV:Maldives|AF:Afghanistan|TH:Thailand|VN:Vietnam|KH:Cambodia|LA:Laos|MM:Myanmar|MY:Malaysia|SG:Singapore|ID:Indonesia|PH:Philippines|BN:Brunei|TL:Timor-Leste|PG:Papua New Guinea|FJ:Fiji|WS:Samoa|TO:Tonga|VU:Vanuatu|SB:Solomon Islands|NC:New Caledonia|PF:French Polynesia|GU:Guam|KI:Kiribati|FM:Micronesia|MH:Marshall Islands|NR:Nauru|PW:Palau',
  EMEA: 'GB:United Kingdom|IE:Ireland|FR:France|DE:Germany|ES:Spain|PT:Portugal|IT:Italy|NL:Netherlands|BE:Belgium|LU:Luxembourg|CH:Switzerland|AT:Austria|DK:Denmark|NO:Norway|SE:Sweden|FI:Finland|IS:Iceland|PL:Poland|CZ:Czechia|SK:Slovakia|HU:Hungary|RO:Romania|BG:Bulgaria|GR:Greece|CY:Cyprus|MT:Malta|SI:Slovenia|HR:Croatia|BA:Bosnia and Herzegovina|RS:Serbia|ME:Montenegro|MK:North Macedonia|AL:Albania|XK:Kosovo|EE:Estonia|LV:Latvia|LT:Lithuania|UA:Ukraine|MD:Moldova|BY:Belarus|RU:Russia|AD:Andorra|MC:Monaco|SM:San Marino|LI:Liechtenstein|VA:Vatican City|TR:Turkey|GE:Georgia|AM:Armenia|AZ:Azerbaijan|KZ:Kazakhstan|UZ:Uzbekistan|KG:Kyrgyzstan|TJ:Tajikistan|TM:Turkmenistan|IL:Israel|PS:Palestine|JO:Jordan|LB:Lebanon|SY:Syria|IQ:Iraq|IR:Iran|SA:Saudi Arabia|AE:United Arab Emirates|QA:Qatar|BH:Bahrain|KW:Kuwait|OM:Oman|YE:Yemen|EG:Egypt|MA:Morocco|DZ:Algeria|TN:Tunisia|LY:Libya|SD:Sudan|SS:South Sudan|ET:Ethiopia|ER:Eritrea|DJ:Djibouti|SO:Somalia|KE:Kenya|UG:Uganda|TZ:Tanzania|RW:Rwanda|BI:Burundi|NG:Nigeria|GH:Ghana|CI:Côte d’Ivoire|SN:Senegal|ML:Mali|BF:Burkina Faso|NE:Niger|TD:Chad|CM:Cameroon|CF:Central African Republic|GA:Gabon|CG:Congo - Brazzaville|CD:Congo - Kinshasa|GQ:Equatorial Guinea|ST:São Tomé and Príncipe|AO:Angola|ZM:Zambia|ZW:Zimbabwe|MW:Malawi|MZ:Mozambique|MG:Madagascar|MU:Mauritius|SC:Seychelles|KM:Comoros|ZA:South Africa|NA:Namibia|BW:Botswana|LS:Lesotho|SZ:Eswatini|BJ:Benin|TG:Togo|LR:Liberia|SL:Sierra Leone|GN:Guinea|GW:Guinea-Bissau|GM:Gambia|MR:Mauritania|CV:Cape Verde',
};

let HRG_COUNTRY_INDEX_ = null;
function hrgCountryIndex_() {
  if (HRG_COUNTRY_INDEX_) return HRG_COUNTRY_INDEX_;
  const byCode = {}, byName = {};
  Object.keys(HRG_REGIONS_).forEach(function (region) {
    HRG_REGIONS_[region].split('|').forEach(function (pair) {
      const k = pair.indexOf(':');
      const rec = { code: pair.slice(0, k), name: pair.slice(k + 1), region: region };
      byCode[rec.code] = rec;
      byName[normCountry_(rec.name)] = rec;
    });
  });
  // Como aparece na HR da Mastersheet ("México") ou digitado no "outro país"
  const alias = { brasil: 'BR', 'estados unidos': 'US', usa: 'US', 'united states of america': 'US', uk: 'GB',
                  england: 'GB', 'great britain': 'GB', espana: 'ES', deutschland: 'DE', korea: 'KR', 'republic of korea': 'KR',
                  'czech republic': 'CZ', turkiye: 'TR', 'ivory coast': 'CI', 'cote d\'ivoire': 'CI', macau: 'MO' };
  Object.keys(alias).forEach(function (a) { if (!byName[a]) byName[a] = byCode[alias[a]]; });
  HRG_COUNTRY_INDEX_ = { byCode: byCode, byName: byName };
  return HRG_COUNTRY_INDEX_;
}
/** 'BR' | 'Brazil' | 'Brasil' | 'México' → { code, name, region } ou null. */
function hrgCountry_(v) {
  const s = String(v == null ? '' : v).trim();
  if (!s) return null;
  const idx = hrgCountryIndex_();
  return (s.length === 2 && idx.byCode[s.toUpperCase()]) || idx.byName[normCountry_(s)] || null;
}

function hrgKey_(h) { return String(h == null ? '' : h).toLowerCase().replace(/\s+/g, ' ').trim(); }
function hrgColMap_(headers) {
  const m = {};
  headers.forEach(function (h, i) { const k = hrgKey_(h); if (k && m[k] == null) m[k] = i; });
  return m;
}
function hrgColLetter_(n) {
  let s = '';
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}
/** Garante que a aba tem pelo menos n linhas (getRange além do fim dá erro). */
function hrgEnsureRows_(sheet, n) {
  const max = sheet.getMaxRows();
  if (max < n) sheet.insertRowsAfter(max, Math.max(n - max, 200));
}
function hrgSheetRef_(name) { return "'" + String(name).replace(/'/g, "''") + "'"; }
function hrgPad2_(x) { x = String(x); return x.length < 2 ? '0' + x : x; }

/**
 * Valor seguro pra célula. Texto que o Sheets converteria sozinho — fórmula (=, +, -, @,
 * vindo de formulário público!), telefone "+55…", documento com zero à esquerda, data —
 * ganha apóstrofo, que força texto (igual digitar na planilha).
 */
function hrgCell_(v) {
  if (v == null) return '';
  if (v instanceof Date || typeof v === 'number' || typeof v === 'boolean') return v;
  const s = String(v).replace(/\r\n?/g, '\n').trim();
  if (!s) return '';
  if (/^[=+\-@]/.test(s) || /^[\d\s.,:\/()\-]+$/.test(s)) return "'" + s;
  return s;
}

/** Date | 'yyyy-mm-dd' | 'dd/mm/yyyy' (padrão da HR) → 'yyyy-MM-dd'. Outro formato volta como veio. */
function hrgDate_(v, tz) {
  if (v instanceof Date) return isNaN(v.getTime()) ? '' : Utilities.formatDate(v, tz || Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const s = String(v == null ? '' : v).trim();
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return m[1] + '-' + hrgPad2_(m[2]) + '-' + hrgPad2_(m[3]);
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return m[3] + '-' + hrgPad2_(m[2]) + '-' + hrgPad2_(m[1]);
  return s;
}

/** Abre a HR Global (id em Script Properties). createIfMissing=true cria (só o setup usa). */
function hrGlobalSs_(createIfMissing) {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty(HR_GLOBAL.propKey);
  if (id) {
    try { return SpreadsheetApp.openById(id); } catch (e) {
      if (!createIfMissing) throw new Error('HR Global: não consegui abrir a planilha ' + id + ' (' + e + ')');
      Logger.log('[HR Global] ⚠ o id salvo não abre (' + e + ') — criando outra planilha');
    }
  }
  if (!createIfMissing) throw new Error('HR Global ainda não configurada — rode setupHrGlobal() no editor do Apps Script');
  const ss = SpreadsheetApp.create(HR_GLOBAL.title);
  ss.setSpreadsheetLocale('en_US');   // planilha global; e fórmulas com vírgula
  ss.setSpreadsheetTimeZone(Session.getScriptTimeZone());
  props.setProperty(HR_GLOBAL.propKey, ss.getId());
  Logger.log('[HR Global] planilha criada: ' + ss.getUrl());
  return ss;
}

/**
 * Garante a aba Todos com todas as colunas de HRG_HEADERS_ (+ extras, ex.: coluna nova
 * da HR). Coluna que falta vai pro fim. Retorna { sheet, headers, added }.
 */
function hrgEnsureAll_(ss, extraHeaders) {
  let sheet = ss.getSheetByName(HR_GLOBAL.allSheet);
  if (!sheet) {
    const sheets = ss.getSheets();
    // planilha recém-criada: reaproveita a "Sheet1" vazia
    if (sheets.length === 1 && sheets[0].getLastRow() === 0 && sheets[0].getLastColumn() === 0) {
      sheet = sheets[0];
      sheet.setName(HR_GLOBAL.allSheet);
    } else {
      sheet = ss.insertSheet(HR_GLOBAL.allSheet);
    }
  }
  const lastCol = sheet.getLastColumn();
  const headers = lastCol ? sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) { return String(h == null ? '' : h).trim(); }) : [];
  const have = {};
  headers.forEach(function (h) { if (h) have[hrgKey_(h)] = true; });
  const add = [];
  HRG_HEADERS_.concat(extraHeaders || []).forEach(function (h) {
    h = String(h == null ? '' : h).trim();
    const k = hrgKey_(h);
    if (h && !have[k]) { have[k] = true; add.push(h); }
  });
  if (add.length) {
    const need = headers.length + add.length;
    if (sheet.getMaxColumns() < need) sheet.insertColumnsAfter(sheet.getMaxColumns(), need - sheet.getMaxColumns());
    sheet.getRange(1, headers.length + 1, 1, add.length).setValues([add]);
    Array.prototype.push.apply(headers, add);
    sheet.getRange(1, 1, 1, headers.length)
      .setFontWeight('bold').setFontColor('#FFFFFF').setBackground('#1A365D').setWrap(true).setVerticalAlignment('middle');
    sheet.setFrozenRows(1);
    sheet.setFrozenColumns(1);
    sheet.setColumnWidths(1, headers.length, 170);
    sheet.setColumnWidth(1, 240);
    const col = hrgColMap_(headers);
    HRG_DATE_HEADERS_.forEach(function (h) {
      const k = col[hrgKey_(h)];
      if (k != null) sheet.getRange(2, k + 1, Math.max(1, sheet.getMaxRows() - 1), 1).setNumberFormat('yyyy-mm-dd');
    });
    Logger.log('[HR Global] Todos: +' + add.length + ' coluna(s): ' + add.join(', '));
  }
  return { sheet: sheet, headers: headers, added: add.length };
}

/** Índice das linhas de Todos: e-mail (corporativo e pessoal) e nome|país. */
function hrgIndex_(data, col) {
  const byEmail = {}, byName = {};
  const iCorp = col[hrgKey_('Corporate E-mail')], iPers = col[hrgKey_('Personal E-mail')];
  const iName = col[hrgKey_('Driver Full Name')], iCountry = col['country'];
  data.forEach(function (r, i) { hrgIndexAdd_(byEmail, byName, r, i, iCorp, iPers, iName, iCountry); });
  return { byEmail: byEmail, byName: byName, iCorp: iCorp, iPers: iPers, iName: iName, iCountry: iCountry };
}
function hrgIndexAdd_(byEmail, byName, r, i, iCorp, iPers, iName, iCountry) {
  [iCorp, iPers].forEach(function (k) {
    if (k == null) return;
    const e = String(r[k] == null ? '' : r[k]).trim().toLowerCase();
    if (e && byEmail[e] == null) byEmail[e] = i;
  });
  const key = hrgPersonKey_(r[iName], r[iCountry], true);   // v5.99: nome sem acento/caixa/espaço extra + país
  if (key && byName[key] == null) byName[key] = i;
}

/**
 * v5.96: acha a MESMA pessoa em Todos quando o e-mail não bate (ex.: motorista importado da planilha
 * da equipe dos EUA que responde o formulário com outro e-mail pessoal). Regra:
 *   mesmo país + 1º e último nome iguais (aceita nome do meio a mais/a menos: "David Quinn" = "David Yorkett Quinn")
 *   + data de nascimento IGUAL nos dois lados  → casa (se houver mais de uma, a 1ª: é a mesma pessoa repetida);
 *   sem nascimento de um dos lados → só casa com nome COMPLETO igual, UMA linha só e que ainda não veio do formulário.
 * Nascimento diferente nunca casa. Devolve o índice em rows ou null.
 */
function hrgFindPerson_(rows, col, p, tz) {
  const toks = function (s) {
    return normCountry_(String(s == null ? '' : s).replace(/^'/, '')).replace(/[^a-z0-9\- ]+/g, ' ').split(/\s+/).filter(String);
  };
  const want = toks(p.name);
  if (want.length < 2) return null;
  const kN = col[hrgKey_('Driver Full Name')], kC = col['country'], kD = col[hrgKey_('Date of Birth')], kS = col['source'];
  if (kN == null || kC == null) return null;
  const cc = normCountry_(p.country), dob = String(p.dob || '').trim(), full = want.join(' ');
  const byDob = [], byFull = [];
  rows.forEach(function (r, i) {
    if (normCountry_(r[kC]) !== cc) return;
    const t = toks(r[kN]);
    if (t.length < 2 || t[0] !== want[0] || t[t.length - 1] !== want[want.length - 1]) return;
    const raw = kD == null ? '' : r[kD];
    const d = raw instanceof Date ? hrgDate_(raw, tz) : String(raw == null ? '' : raw).replace(/^'/, '').trim();
    if (dob && d) { if (d === dob) byDob.push(i); return; }
    if (t.join(' ') === full && !/form/i.test(String(kS == null ? '' : r[kS] || ''))) byFull.push(i);
  });
  if (byDob.length) return byDob[0];
  return byFull.length === 1 ? byFull[0] : null;
}

// ---------- v5.99: mesma pessoa / duplicatas na HR Global ----------
/** Nome pra comparar: sem acento, caixa, pontuação nem espaço extra ("  José  da-Silva " → "jose da silva"). */
function hrgNameKey_(s) {
  return normCountry_(String(s == null ? '' : s).replace(/^'/, '')).replace(/[^a-z0-9]+/g, ' ').trim();
}
/** Chave "nome|país" (país pelo código ISO quando dá: "United States" = "US" = "USA"). '' sem nome.
 *  v5.99: loose (só o índice das cópias) = nome sem letra/dígito ("-", escrita não latina) usa o texto como era antes —
 *  senão a cópia da HR/EUA não acharia a própria linha e duplicaria a cada rodada. Duplicata/formulário não usam. */
function hrgPersonKey_(name, country, loose) {
  const n = hrgNameKey_(name) || (loose ? normCountry_(String(name == null ? '' : name).replace(/^'/, '')).replace(/\s+/g, ' ').trim() : '');
  if (!n) return '';
  const c = hrgCountry_(String(country == null ? '' : country).replace(/^'/, ''));
  return n + '|' + (c ? c.code : normCountry_(String(country == null ? '' : country).replace(/^'/, '')));
}
/** Valor de célula pra comparar com o que uma importação antiga gravou (sem ', caixa, quebra de linha, "Home :"). */
function hrgFixKey_(v) {
  return String(v == null ? '' : v).replace(/^'/, '').replace(/\r\n?/g, '\n').replace(/\s*\n\s*/g, ' / ')
    .replace(/^home\s*:\s*/i, '').replace(/\s+/g, ' ').trim().toLowerCase();
}
/** E-mail pessoal (gmail, yahoo, hotmail…)? O corporativo/oficial é o que fica numa junção. */
function hrgFreeMail_(e) {
  return /@(gmail|googlemail|yahoo|ymail|rocketmail|hotmail|outlook|live|msn|icloud|me|mac|aol|proton|protonmail|pm|gmx|mail|zoho|yandex|uol|bol|terra|ig)\./i.test(String(e || ''));
}
/** 'yyyy-mm-dd' com dia e mês trocados (data americana × brasileira)? */
function hrgDobSwap_(a, b) {
  return a.length === 10 && b.length === 10 && a.slice(0, 4) === b.slice(0, 4) && a.slice(5, 7) === b.slice(8, 10) && a.slice(8, 10) === b.slice(5, 7);
}
/** Qual ficha fica numa junção: e-mail corporativo > veio das importações (EUA/Mastersheet) > ativa > mais preenchida. */
function hrgDupScore_(corp, src, sit, filled) {
  return (corp && String(corp).indexOf('@') > 0 && !hrgFreeMail_(corp) ? 8 : 0) +
         (/NA (Drivers sheet|Master Sheet|roster)|Mastersheet HR/i.test(String(src || '')) ? 4 : 0) +
         (/^activ/i.test(String(sit || '').trim()) ? 2 : 0) + Math.min(Number(filled) || 0, 999) / 1000;
}
/** Descrição de uma linha de Todos pra achar duplicata. g(cabeçalho) → texto da célula. */
function hrgDupItem_(g, filled) {
  const corp = g('Corporate E-mail').toLowerCase(), pers = g('Personal E-mail').toLowerCase(), src = g('Source');
  const dob = hrgDate_(g('Date of Birth'));
  return {
    emails: [corp, pers].filter(function (e) { return e.indexOf('@') > 0; }),
    pkey: hrgPersonKey_(g('Driver Full Name') || (g('First and Second Name') + ' ' + g('Surname')), g('Country Code') || g('Country')),
    corp: corp.indexOf('@') > 0 && !hrgFreeMail_(corp) ? corp : '',
    dob: /^\d{4}-\d{2}-\d{2}$/.test(dob) ? dob : '',
    naImport: /NA (Drivers sheet|Master Sheet|roster)/i.test(src),
    score: hrgDupScore_(corp, src, g('Situation'), filled),
  };
}
/**
 * Grupos de fichas da MESMA pessoa: mesmo nome+país (pkey) e, com byEmail, o mesmo e-mail em qualquer coluna.
 * items[i] = { emails, pkey, corp, dob, naImport, score } (null = linha vazia). Não é a mesma pessoa (→ conflicts, nunca
 * junta): 2 e-mails corporativos diferentes, ou 2 nascimentos diferentes (sem ser dia/mês trocados) quando nenhuma das
 * fichas veio da planilha dos EUA. Cada grupo vem ordenado: [a que fica, ...as outras].
 */
function hrgDupGroups_(items, byEmail) {
  const parent = items.map(function (x, i) { return i; });
  const find = function (i) { while (parent[i] !== i) { parent[i] = parent[parent[i]]; i = parent[i]; } return i; };
  const first = {};
  const link = function (key, i) {
    if (first[key] == null) { first[key] = i; return; }
    const a = find(first[key]), b = find(i);
    if (a !== b) parent[b] = a;
  };
  items.forEach(function (it, i) {
    if (!it) return;
    if (it.pkey) link('p:' + it.pkey, i);
    if (byEmail) (it.emails || []).forEach(function (e) { if (e) link('e:' + e, i); });
  });
  const byRoot = {};
  items.forEach(function (it, i) { if (it) { const r = find(i); (byRoot[r] = byRoot[r] || []).push(i); } });
  const groups = [], conflicts = [];
  Object.keys(byRoot).forEach(function (r) {
    const g = byRoot[r];
    if (g.length < 2) return;
    const corps = {};
    g.forEach(function (i) { if (items[i].corp) corps[items[i].corp] = true; });
    let bad = Object.keys(corps).length > 1;
    for (let a = 0; a < g.length && !bad; a++) {
      for (let b = a + 1; b < g.length && !bad; b++) {
        const A = items[g[a]], B = items[g[b]];
        if (A.dob && B.dob && A.dob !== B.dob && !hrgDobSwap_(A.dob, B.dob) && !A.naImport && !B.naImport) bad = true;
      }
    }
    g.sort(function (a, b) { return (items[b].score - items[a].score) || (a - b); });
    (bad ? conflicts : groups).push(g);
  });
  const byFirst = function (a, b) { return Math.min.apply(null, a) - Math.min.apply(null, b); };
  return { groups: groups.sort(byFirst), conflicts: conflicts.sort(byFirst) };
}
/** keep[i] = false pra 2ª, 3ª… ficha da mesma pessoa (rede de segurança dos leitores). */
function hrgDupKeepMask_(items) {
  const keep = items.map(function () { return true; });
  hrgDupGroups_(items, true).groups.forEach(function (g) { g.slice(1).forEach(function (i) { keep[i] = false; }); });
  return keep;
}
/** getHrGlobal (hr-global.html): tira da lista a 2ª ficha da mesma pessoa. rows = [{ n, v:[...] }] (muda no lugar). Retorna quantas. */
function hrgHideDupRows_(headers, rows) {
  const col = hrgColMap_(headers);
  const keep = hrgDupKeepMask_(rows.map(function (o) {
    const g = function (h) { const k = col[hrgKey_(h)]; return k == null ? '' : String(o.v[k] == null ? '' : o.v[k]).trim(); };
    return hrgDupItem_(g, o.v.filter(function (x) { return x !== '' && x != null; }).length);
  }));
  let hidden = 0;
  for (let i = rows.length - 1; i >= 0; i--) if (!keep[i]) { rows.splice(i, 1); hidden++; }
  return hidden;
}
/** Plano 2027: tira a 2ª ficha da mesma pessoa (mesmo e-mail ou nome+país) da lista de motoristas. */
function p27DedupeDrivers_(drivers) {
  const list = drivers || [];
  try {   // v5.99: rede de segurança nunca derruba o Plano 2027 (erro → lista como veio)
    const keep = hrgDupKeepMask_(list.map(function (d) {
      const e = String(d.email || '').trim().toLowerCase();
      return { emails: e ? [e] : [], pkey: hrgPersonKey_(d.name, d.cc || d.country), corp: e && !hrgFreeMail_(e) ? e : '', dob: '',
               naImport: /NA (Drivers sheet|Master Sheet|roster)/i.test(String(d.src || '')), score: hrgDupScore_(e, d.src, d.sit, 0) };
    }));
    return list.filter(function (d, i) { return keep[i]; });
  } catch (e) { Logger.log('[Plano 2027] dedupe: ' + e); return list; }
}
/**
 * Formulário (saveGlobalDriver_): acha a pessoa pelo NOME (sem acento/caixa/espaço extra) + país quando o e-mail não bate
 * — ex.: veio da planilha dos EUA com o e-mail oficial e se cadastra com o pessoal. Não casa com: e-mail corporativo
 * diferente dos dois lados, ou nascimento diferente (a não ser dia/mês trocados, ou ficha vinda da planilha dos EUA, cujas
 * datas não são confiáveis). Mais de uma ficha com esse nome → a que ficaria numa junção. p = { name, country, dob, corp }.
 */
function hrgFindByName_(rows, col, p, tz) {
  const want = hrgPersonKey_(p.name, p.country);
  if (!want || want.split('|')[0].indexOf(' ') < 0) return null;   // nome + sobrenome, no mínimo
  const kN = col[hrgKey_('Driver Full Name')], kC = col['country'], kCC = col[hrgKey_('Country Code')];
  if (kN == null) return null;
  const txt = function (r, h) {
    const k = col[hrgKey_(h)], v = k == null ? '' : r[k];
    return v instanceof Date ? hrgDate_(v, tz) : String(v == null ? '' : v).replace(/^'/, '').trim();
  };
  const corpIn = String(p.corp || '').toLowerCase(), dobIn = String(p.dob || '');
  let best = null, bestScore = -1;
  rows.forEach(function (r, i) {
    if (hrgPersonKey_(r[kN], (kCC != null && r[kCC]) || (kC != null ? r[kC] : '')) !== want) return;
    const corp = txt(r, 'Corporate E-mail').toLowerCase(), src = txt(r, 'Source');
    if (corpIn && corp && corp !== corpIn && !hrgFreeMail_(corp) && !hrgFreeMail_(corpIn)) return;
    const d = hrgDate_(txt(r, 'Date of Birth'));
    if (dobIn && /^\d{4}-\d{2}-\d{2}$/.test(d) && d !== dobIn && !hrgDobSwap_(d, dobIn) && !/NA (Drivers sheet|Master Sheet|roster)/i.test(src)) return;
    const sc = hrgDupScore_(corp, src, txt(r, 'Situation'), 0);
    if (sc > bestScore) { best = i; bestScore = sc; }
  });
  return best;
}
/**
 * Junta as fichas duplicadas de Todos. opts: { dryRun, byEmail } (sem byEmail = só nome+país, o caso CERTO).
 * Fica a melhor ficha (hrgDupScore_); as células vazias dela recebem o valor da(s) outra(s) (casa = par Lat/Lng junto);
 * e-mail da outra que não está na que fica → "Corporate E-mail" (oficial, se vazio) / "Personal E-mail" (se vazio) /
 * "Driver Notes" ("Also registered as …"); Source junta as duas; valor diferente dos dois lados fica registrado no log
 * "Respostas do formulário" (Result = "Duplicate merged"). Apaga as outras de baixo pra cima. Retorna o resumo.
 */
function hrgDedupe_(ss, opts) {
  opts = opts || {};
  const all = hrgEnsureAll_(ss);
  const sheet = all.sheet, H = all.headers, nC = H.length, col = hrgColMap_(H);
  const tz = ss.getSpreadsheetTimeZone();
  const res = { dryRun: !!opts.dryRun, byEmail: !!opts.byEmail, groups: 0, removed: 0, merges: [], conflicts: [] };
  const last = sheet.getLastRow();
  if (last < 3) return res;
  const data = sheet.getRange(2, 1, last - 1, nC).getValues();
  const K = function (h) { const k = col[hrgKey_(h)]; return k == null ? -1 : k; };
  const txt = function (v) { return v instanceof Date ? hrgDate_(v, tz) : String(v == null ? '' : v).replace(/^'/, '').trim(); };
  const blank = function (v) { return txt(v) === ''; };
  const items = data.map(function (r) {
    const n = r.filter(function (v) { return !blank(v); }).length;
    if (!n) return null;
    return hrgDupItem_(function (h) { const k = K(h); return k < 0 ? '' : txt(r[k]); }, n);
  });
  const dg = hrgDupGroups_(items, !!opts.byEmail);
  const kName = K('Driver Full Name'), kCountry = K('Country'), kRegion = K('Region'), kCorp = K('Corporate E-mail'), kPers = K('Personal E-mail');
  const kNotes = K('Driver Notes'), kSrc = K('Source'), kUpd = K('Last Updated'), kLat = K('Home Lat'), kLng = K('Home Lng');
  const noFill = {}, noDiff = {};
  [kSrc, kUpd, kCorp, kPers, kLat, kLng].forEach(function (k) { if (k >= 0) noFill[k] = true; });
  HRG_META_HEADERS_.concat(['Last Updated', 'Home Lat', 'Home Lng', 'Age']).forEach(function (h) { const k = K(h); if (k >= 0) noDiff[k] = true; });
  const rich = [K('FILE LINK'), K('Document URL (do not edit)')].filter(function (k) { return k >= 0; });
  // v5.99: ficha ATIVA que fica não herda data de saída / motivo da saída de uma ficha inativa (vai só pro log)
  const kSit = K('Situation'), exitCols = {};
  ['End Date', 'Feedback'].forEach(function (h) { const k = K(h); if (k >= 0) exitCols[k] = true; });
  const isAct = function (r) { return kSit >= 0 && /^activ/i.test(txt(r[kSit])); };
  const nowTxt = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');
  const fills = [], richCopies = [], dels = [], logRows = [];
  res.conflicts = dg.conflicts.map(function (g) {
    return { rows: g.map(function (i) { return i + 2; }), country: kCountry >= 0 ? txt(data[g[0]][kCountry]) : '',
             why: 'e-mails corporativos ou nascimentos diferentes — confira à mão' };
  });
  dg.groups.forEach(function (g) {
    const ki = g[0], before = data[ki], keep = before.slice(), others = g.slice(1);
    const filled = {}, diffs = [], extra = [], have = {};
    [kCorp, kPers].forEach(function (k) { if (k >= 0 && !blank(keep[k])) have[txt(keep[k]).toLowerCase()] = true; });
    others.forEach(function (oi) {
      const o = data[oi];
      const exitSkip = isAct(before) && !isAct(o);
      for (let c = 0; c < nC; c++) {
        if (noFill[c] || blank(o[c])) continue;
        if (exitSkip && exitCols[c]) { diffs.push(H[c] + ' (inactive row, not copied): ' + txt(o[c]).slice(0, 80)); continue; }
        if (blank(keep[c])) { keep[c] = o[c]; filled[c] = true; if (rich.indexOf(c) >= 0) richCopies.push([oi + 2, ki + 2, c + 1]); }
        else if (!noDiff[c] && txt(keep[c]).toLowerCase() !== txt(o[c]).toLowerCase()) diffs.push(H[c] + ': ' + txt(keep[c]).slice(0, 80) + ' | ' + txt(o[c]).slice(0, 80));
      }
      if (kLat >= 0 && kLng >= 0 && blank(keep[kLat]) && blank(keep[kLng]) && !blank(o[kLat]) && !blank(o[kLng])) {
        keep[kLat] = o[kLat]; keep[kLng] = o[kLng]; filled[kLat] = filled[kLng] = true;
      }
      [[kCorp, kCorp >= 0 ? o[kCorp] : ''], [kPers, kPers >= 0 ? o[kPers] : '']].forEach(function (p) {
        const e = txt(p[1]).toLowerCase();
        if (e.indexOf('@') < 1 || have[e]) return;
        have[e] = true;
        if (kCorp >= 0 && p[0] === kCorp && blank(keep[kCorp]) && !hrgFreeMail_(e)) { keep[kCorp] = e; filled[kCorp] = true; }
        else if (kPers >= 0 && blank(keep[kPers])) { keep[kPers] = e; filled[kPers] = true; }
        else extra.push(e);
      });
    });
    if (extra.length) {
      const kN2 = kNotes >= 0 ? kNotes : K('Feedback');
      if (kN2 >= 0) keep[kN2] = [txt(keep[kN2]), 'Also registered as ' + extra.join(', ')].filter(String).join(' · ');
    }
    const srcs = [];
    g.forEach(function (i) { txt(data[i][kSrc]).split(/\s*\+\s*/).forEach(function (s) { if (s && srcs.indexOf(s) < 0) srcs.push(s); }); });
    if (kSrc >= 0) keep[kSrc] = srcs.join(' + ');
    if (kUpd >= 0) keep[kUpd] = nowTxt;
    for (let c = 0; c < nC; c++) if (txt(keep[c]) !== txt(before[c])) fills.push([ki + 2, c + 1, hrgCell_(keep[c])]);
    others.forEach(function (oi) { dels.push(oi + 2); });
    const changes = ['kept row ' + (ki + 2) + ' (' + (txt(before[kSrc]) || '?') + ')',
      'removed row(s) ' + others.map(function (oi) { return (oi + 2) + ' (' + (txt(data[oi][kSrc]) || '?') + ')'; }).join(', ')]
      .concat(Object.keys(filled).length ? ['filled: ' + Object.keys(filled).map(function (c) { return H[c]; }).join(', ')] : [],
              extra.length ? ['also registered as ' + extra.join(', ')] : [], diffs.length ? ['kept | other: ' + diffs.join(' · ')] : []);
    logRows.push([nowTxt, 'Duplicate merged', kRegion >= 0 ? txt(keep[kRegion]) : '', kCountry >= 0 ? txt(keep[kCountry]) : '',
      kName >= 0 ? txt(keep[kName]) : '', kPers >= 0 ? txt(keep[kPers]) : '', kCorp >= 0 ? txt(keep[kCorp]) : '',
      changes.join('\n'), '', JSON.stringify({ kept: ki + 2, removed: others.map(function (oi) { return oi + 2; }), sources: srcs })]);
    res.merges.push({ kept: ki + 2, removed: others.map(function (oi) { return oi + 2; }), name: kName >= 0 ? txt(keep[kName]) : '',
                      country: kCountry >= 0 ? txt(keep[kCountry]) : '', filled: Object.keys(filled).map(function (c) { return H[c]; }),
                      alsoRegisteredAs: extra.length, differences: diffs.length });
  });
  res.groups = dg.groups.length;
  res.removed = dels.length;
  if (!opts.dryRun && dels.length) {
    fills.forEach(function (f) { sheet.getRange(f[0], f[1]).setValue(f[2]); });
    richCopies.forEach(function (rc) {
      try { sheet.getRange(rc[1], rc[2]).setRichTextValues(sheet.getRange(rc[0], rc[2]).getRichTextValues()); } catch (e) { Logger.log('[HR Global] link da linha ' + rc[0] + ' não copiado: ' + e); }
    });
    dels.sort(function (a, b) { return b - a; }).forEach(function (n) { sheet.deleteRow(n); });
    const lg = hrgEnsureLog_(ss);
    logRows.forEach(function (r) { lg.appendRow(r.map(hrgCell_)); });
  }
  Logger.log('[HR Global] duplicatas' + (res.dryRun ? ' (prévia)' : '') + ': ' + res.groups + ' grupo(s), ' + res.removed + ' ficha(s) ' +
             (res.dryRun ? 'a juntar' : 'juntada(s)') + ' (linhas ' + dels.join(', ') + ')' + (res.conflicts.length ? ' · ' + res.conflicts.length + ' pra conferir' : ''));
  return res;
}
/**
 * ▶ Rodar no editor (v5.99): junta as fichas DUPLICADAS da HR Global (aba Todos) numa só e apaga as outras.
 * Mesma pessoa = mesmo nome (sem acento/caixa/espaço extra) + mesmo país, OU o mesmo e-mail em qualquer coluna de e-mail.
 * Fica a ficha com e-mail corporativo/oficial e vinda das importações; nada se perde (ver hrgDedupe_). Cada junção vai
 * pro log "Respostas do formulário". dedupeHrGlobal(true) / previewDedupeHrGlobal() = só mostra o que faria.
 */
function dedupeHrGlobal(dryRun) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const r = hrgDedupe_(hrGlobalSs_(false), { dryRun: dryRun === true, byEmail: true });
    Logger.log(JSON.stringify(r, null, 1));
    return r;
  } finally { lock.releaseLock(); }
}
/** ▶ Rodar no editor: prévia do dedupeHrGlobal (não apaga nada). */
function previewDedupeHrGlobal() { return dedupeHrGlobal(true); }

let _hrgRateMemo = null;
/**
 * US$/h da HR Global (aba Todos, "Per Hour Salary (USD)") por e-mail (corporativo ou pessoal) e — só EUA/Canadá — por
 * nome normalizado (nome repetido com valores diferentes = não usa). É o valor/hora do payroll dos motoristas NA (a
 * cópia da planilha dos EUA não tem a coluna Pay). Lê a HR Global 1× por execução. 0 = não achou.
 */
function hrgRateFor_(email, name) {
  if (!_hrgRateMemo) {
    const m = { byEmail: {}, byName: {} };
    _hrgRateMemo = m;
    try {
      const sh = hrGlobalSs_(false).getSheetByName(HR_GLOBAL.allSheet);
      if (sh && sh.getLastRow() > 1) {
        const vals = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
        const col = hrgColMap_(vals[0]);
        let kR = col[hrgKey_('Per Hour Salary (USD)')];
        if (kR == null) Object.keys(col).forEach(function (h) { if (kR == null && /per hour|hourly/.test(h) && !/previous/.test(h)) kR = col[h]; });
        const kN = col[hrgKey_('Driver Full Name')], kC = col['country'];
        const kE = [col[hrgKey_('Corporate E-mail')], col[hrgKey_('Personal E-mail')]];
        if (kR != null) {
          for (let i = 1; i < vals.length; i++) {
            const r = vals[i];
            const rate = naHourlyRate_(typeof r[kR] === 'string' ? r[kR].replace(/^'/, '') : r[kR]);
            if (!rate) continue;
            kE.forEach(function (k) { const e = k == null ? '' : String(r[k] || '').trim().toLowerCase(); if (e && !m.byEmail[e]) m.byEmail[e] = rate; });
            if (kN != null && isNaCountry_(kC == null ? '' : r[kC])) {
              const n = hrgNameKey_(r[kN]);
              if (n) m.byName[n] = (m.byName[n] == null || m.byName[n] === rate) ? rate : 0;
            }
          }
        }
      }
    } catch (e) { Logger.log('[Payroll] ⚠ HR Global sem valor/hora pros EUA/Canadá: ' + e); }
  }
  const e = String(email || '').trim().toLowerCase();
  if (e && _hrgRateMemo.byEmail[e]) return _hrgRateMemo.byEmail[e];
  const n = hrgNameKey_(name);
  return (n && _hrgRateMemo.byName[n]) || 0;
}

/**
 * Copia a aba HR da Mastersheet pra Todos. Linha nova → acrescenta; linha que já existe
 * (mesmo e-mail, ou mesmo nome+país) → só preenche as células VAZIAS (nunca sobrescreve
 * o que o motorista atualizou pelo formulário nem o que alguém editou na HR Global).
 */
function syncHrGlobalFromMastersheet_(ss) {
  const master = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const src = getSheetWithFallback_(master, CONFIG.hrSheet, ['HR & Vendors Database', 'HR VENDORS DATABASE', 'HR Vendors Database']);
  if (!src || src.getLastRow() < 2) throw new Error('aba HR da Mastersheet não encontrada ou vazia');
  const srcTz = master.getSpreadsheetTimeZone();
  const nRows = src.getLastRow(), nCols = src.getLastColumn();
  const vals = src.getRange(1, 1, nRows, nCols).getValues();   // getValues lê TODAS as linhas, inclusive as escondidas pelo filtro
  const srcH = vals[0].map(function (h) { return String(h == null ? '' : h).trim(); });
  const iName = hrNameCol_(srcH);
  const iCountry = findHeader_(srcH, ['Country']);
  const iCorp = findHeader_(srcH, ['Corporate E-mail']);
  const iPers = findHeader_(srcH, ['Personal E-mail']);
  if (iName < 0) throw new Error('coluna do nome não encontrada na HR');
  // FILE LINK é hyperlink/chip: o texto vem no getValues, a URL só no RichText
  const iLink = findHeader_(srcH, ['FILE LINK']);
  let links = null;
  if (iLink >= 0) {
    links = src.getRange(1, iLink + 1, nRows, 1).getRichTextValues().map(function (r) {
      const rt = r[0];
      if (!rt) return '';
      let u = rt.getLinkUrl();
      if (!u) { const runs = rt.getRuns(); for (let i = 0; i < runs.length && !u; i++) u = runs[i].getLinkUrl(); }
      return u || '';
    });
  }

  const extra = srcH.filter(function (h, j) { return h && j !== iName && j !== iCountry; });
  const all = hrgEnsureAll_(ss, extra);
  const sheet = all.sheet, H = all.headers, nC = H.length, col = hrgColMap_(H);
  const tz = ss.getSpreadsheetTimeZone();
  const nowTxt = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');
  const isDate = {};
  HRG_DATE_HEADERS_.forEach(function (h) { isDate[hrgKey_(h)] = true; });
  const last = sheet.getLastRow();
  const data = last > 1 ? sheet.getRange(2, 1, last - 1, nC).getValues() : [];
  const idx = hrgIndex_(data, col);
  const put = function (row, header, v) { const k = col[hrgKey_(header)]; if (k != null) row[k] = v; };

  const newRows = [], newLinks = [], fills = [];
  let skipped = 0, same = 0;
  for (let r = 1; r < vals.length; r++) {
    const row = vals[r];
    const name = String(row[iName] == null ? '' : row[iName]).trim();
    const corp = iCorp >= 0 ? String(row[iCorp] || '').trim().toLowerCase() : '';
    const pers = iPers >= 0 ? String(row[iPers] || '').trim().toLowerCase() : '';
    if (!name && !corp && !pers) { skipped++; continue; }
    const c = iCountry >= 0 ? hrgCountry_(row[iCountry]) : null;
    const out = new Array(nC).fill('');
    srcH.forEach(function (h, j) {
      if (!h) return;
      const target = j === iName ? col[hrgKey_('Driver Full Name')] : j === iCountry ? col['country'] : col[hrgKey_(h)];
      if (target == null) return;
      let v = row[j];
      if (j === iCountry) v = c ? c.name : String(v == null ? '' : v).trim();
      else if (isDate[hrgKey_(h)] || v instanceof Date) v = hrgDate_(v, srcTz);
      out[target] = hrgCell_(v);
    });
    put(out, 'Region', c ? c.region : '');
    put(out, 'Country Code', c ? c.code : '');
    put(out, 'Program', HR_GLOBAL.program);
    put(out, 'Source', 'Mastersheet HR');
    put(out, 'Last Updated', hrgCell_(nowTxt));

    // mesmo motorista? e-mail primeiro, depois nome+país
    let hit = null;
    [corp, pers].forEach(function (e) { if (hit == null && e && idx.byEmail[e] != null) hit = idx.byEmail[e]; });
    if (hit == null && name) { const key = hrgPersonKey_(name, c ? c.name : row[iCountry], true); if (key && idx.byName[key] != null) hit = idx.byName[key]; }   // v5.99

    if (hit == null) {
      newRows.push(out);
      newLinks.push(links ? links[r] : '');
      hrgIndexAdd_(idx.byEmail, idx.byName, out, -newRows.length, idx.iCorp, idx.iPers, idx.iName, idx.iCountry);
    } else if (hit < 0) {
      // duplicada dentro da própria HR: completa a linha nova que já vai entrar
      const tgt = newRows[-hit - 1];
      for (let k = 0; k < nC; k++) if (tgt[k] === '' && out[k] !== '') tgt[k] = out[k];
    } else {
      const cur = data[hit];
      let changed = false;
      for (let k = 0; k < nC; k++) {
        if (k === col[hrgKey_('Last Updated')] || k === col[hrgKey_('Source')]) continue;
        if ((cur[k] === '' || cur[k] == null) && out[k] !== '') { fills.push([hit + 2, k + 1, out[k]]); cur[k] = out[k]; changed = true; }
      }
      if (changed) fills.push([hit + 2, col[hrgKey_('Last Updated')] + 1, hrgCell_(nowTxt)]); else same++;
    }
  }

  // Linhas novas entram agrupadas: região → país → nome
  const order = newRows.map(function (r, i) { return i; });
  const rk = function (r) { const reg = String(r[col['region']] || ''); const p = HR_GLOBAL.regionOrder.indexOf(reg); return p < 0 ? 9 : p; };
  const iN = col[hrgKey_('Driver Full Name')], iC = col['country'];
  order.sort(function (a, b) {
    const A = newRows[a], B = newRows[b];
    return (rk(A) - rk(B)) || String(A[iC]).localeCompare(String(B[iC])) || String(A[iN]).localeCompare(String(B[iN]));
  });
  if (newRows.length) {
    const start = sheet.getLastRow() + 1;
    hrgEnsureRows_(sheet, start + newRows.length);
    sheet.getRange(start, 1, newRows.length, nC).setValues(order.map(function (i) { return newRows[i]; }));
    const kLink = col[hrgKey_('FILE LINK')];
    if (kLink != null && order.some(function (i) { return !!newLinks[i]; })) {
      const rich = order.map(function (i) {
        const text = String(newRows[i][kLink] || '').replace(/^'/, '');
        const b = SpreadsheetApp.newRichTextValue().setText(text || (newLinks[i] ? 'link' : ''));
        return [newLinks[i] ? b.setLinkUrl(newLinks[i]).build() : b.build()];
      });
      sheet.getRange(start, kLink + 1, newRows.length, 1).setRichTextValues(rich);
    }
  }
  fills.forEach(function (f) { sheet.getRange(f[0], f[1]).setValue(f[2]); });

  const res = { added: newRows.length, filled: fills.length ? new Set(fills.map(function (f) { return f[0]; })).size : 0, same: same, skipped: skipped, columns: all.added };
  Logger.log('[HR Global] cópia da HR: ' + JSON.stringify(res));
  return res;
}

/** Nome de aba válido pro país (sem [ ] * ? / \ :). */
function hrgTabName_(country) {
  return String(country || '').replace(/[\[\]\*\?\/\\:]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 90);
}
function hrgTabSortKey_(tabName) {
  const c = hrgCountry_(tabName);
  const p = c ? HR_GLOBAL.regionOrder.indexOf(c.region) : -1;
  return (p < 0 ? 9 : p) + '|' + normCountry_(tabName);
}

/** Aba do país = FILTER de Todos (cabeçalho + linhas do país, por nome). Só leitura. */
function hrgEnsureCountryTab_(ss, country, H, rewrite) {
  const name = hrgTabName_(country);
  if (!name || name === HR_GLOBAL.allSheet || name === HR_GLOBAL.searchSheet || name === HR_GLOBAL.logSheet) return null;
  let sh = ss.getSheetByName(name);
  const isNew = !sh;
  if (isNew) {
    // entra na posição certa (Busca, Todos, países por região/nome, log)
    const key = hrgTabSortKey_(name);
    const sheets = ss.getSheets();
    let pos = sheets.length;
    for (let i = 0; i < sheets.length; i++) {
      const n = sheets[i].getName();
      if (n === HR_GLOBAL.searchSheet || n === HR_GLOBAL.allSheet) continue;
      if (n === HR_GLOBAL.logSheet || hrgTabSortKey_(n) > key) { pos = i; break; }
    }
    sh = ss.insertSheet(name, pos);
  }
  if (!isNew && !rewrite) return sh;
  const nC = H.length, L = hrgColLetter_(nC);
  const kC = hrgColMap_(H)['country'];
  const cc = hrgColLetter_(kC + 1);
  const all = hrgSheetRef_(HR_GLOBAL.allSheet);
  const q = '"' + String(country).replace(/"/g, '""') + '"';
  const head = all + '!A1:' + L + '1';
  const f = '=IFERROR({' + head + ';SORT(FILTER(' + all + '!A2:' + L + ',' + all + '!' + cc + '2:' + cc + '=' + q + '),1,TRUE)},' + head + ')';
  sh.clear();
  if (sh.getMaxColumns() < nC) sh.insertColumnsAfter(sh.getMaxColumns(), nC - sh.getMaxColumns());
  const allSh = ss.getSheetByName(HR_GLOBAL.allSheet);
  if (allSh) hrgEnsureRows_(sh, allSh.getMaxRows());   // o FILTER precisa de linha livre pra espalhar
  sh.getRange(1, 1).setFormula(f);
  sh.getRange(1, 1, 1, nC).setFontWeight('bold').setFontColor('#FFFFFF').setBackground('#1A365D').setWrap(true);
  sh.setFrozenRows(1);
  sh.setFrozenColumns(1);
  sh.setColumnWidths(1, nC, 170);
  sh.setColumnWidth(1, 240);
  const col = hrgColMap_(H);
  HRG_DATE_HEADERS_.forEach(function (h) {
    const k = col[hrgKey_(h)];
    if (k != null) sh.getRange(2, k + 1, Math.max(1, sh.getMaxRows() - 1), 1).setNumberFormat('yyyy-mm-dd');
  });
  const c = hrgCountry_(country);
  if (c) sh.setTabColor(HR_GLOBAL.regionColors[c.region] || null);
  if (!sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).length) {
    sh.protect().setDescription('Gerada a partir da aba ' + HR_GLOBAL.allSheet + ' — edite lá').setWarningOnly(true);
  }
  return sh;
}

/** Aba Busca: digita qualquer pedaço (nome, e-mail, telefone, documento, cidade) e vê a ficha. */
function hrgEnsureSearch_(ss, H) {
  let sh = ss.getSheetByName(HR_GLOBAL.searchSheet);
  const keep = sh ? sh.getRange('B3').getValue() : '';
  if (!sh) sh = ss.insertSheet(HR_GLOBAL.searchSheet, 0);
  sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(function (p) { p.remove(); });
  sh.clear();
  sh.getRange('B3').clearDataValidations();
  const nC = H.length, L = hrgColLetter_(nC), max = HR_GLOBAL.searchMaxMatches;
  const all = hrgSheetRef_(HR_GLOBAL.allSheet);
  const text = 'BYROW(' + all + '!A2:' + L + ',LAMBDA(r,TEXTJOIN(" ",TRUE,r)))';
  const match = 'ISNUMBER(SEARCH(TRIM($B$3),' + text + '))';
  const cols = Math.max(sh.getMaxColumns(), max + 1);
  if (sh.getMaxColumns() < cols) sh.insertColumnsAfter(sh.getMaxColumns(), cols - sh.getMaxColumns());
  if (sh.getMaxRows() < nC + 10) sh.insertRowsAfter(sh.getMaxRows(), nC + 10 - sh.getMaxRows());

  sh.getRange('A1').setValue('🔎 Busca rápida — HR Global').setFontSize(15).setFontWeight('bold').setFontColor('#1A365D');
  sh.getRange('A2').setValue('Digite qualquer pedaço do nome, e-mail, telefone, documento ou cidade na célula amarela (ou escolha um nome na lista). Mostra até ' + max + ' pessoas lado a lado.')
    .setFontColor('#64748B').setWrap(false);
  sh.getRange('A3').setValue('Buscar').setFontWeight('bold');
  sh.getRange('B3').setValue(keep).setBackground('#FEF9C3').setFontSize(12).setFontWeight('bold')
    .setBorder(true, true, true, true, false, false, '#CA8A04', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  sh.getRange('A4').setValue('Encontrados').setFontWeight('bold');
  sh.getRange('B4').setFormula('=IF(LEN(TRIM($B$3))=0,"",SUMPRODUCT(--' + match + '))').setHorizontalAlignment('left');
  sh.getRange('A6').setFormula('=TRANSPOSE(' + all + '!A1:' + L + '1)');
  sh.getRange('B6').setFormula('=IF(LEN(TRIM($B$3))=0,"",IFERROR(ARRAY_CONSTRAIN(TRANSPOSE(FILTER(' + all + '!A2:' + L + ',' + match + ')),' + nC + ',' + max + '),"Nada encontrado"))');

  sh.setColumnWidth(1, 230);
  sh.setColumnWidths(2, max, 280);
  sh.getRange(6, 1, nC, 1).setFontWeight('bold').setBackground('#F1F5F9').setFontColor('#334155').setVerticalAlignment('top');
  sh.getRange(6, 2, nC, max).setWrap(true).setVerticalAlignment('top');
  sh.getRange(6, 1, 1, max + 1).setBackground('#DBEAFE').setFontWeight('bold').setFontSize(12);
  const col = hrgColMap_(H);
  HRG_DATE_HEADERS_.forEach(function (h) {
    const k = col[hrgKey_(h)];
    if (k != null) sh.getRange(6 + k, 2, 1, max).setNumberFormat('yyyy-mm-dd');
  });
  sh.setFrozenRows(6);
  sh.setFrozenColumns(1);
  // lista de nomes pra escolher (aceita texto livre também)
  const allSheet = ss.getSheetByName(HR_GLOBAL.allSheet);
  if (allSheet) {
    sh.getRange('B3').setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInRange(allSheet.getRange('A2:A'), true).setAllowInvalid(true).build());
  }
  sh.setTabColor('#CA8A04');
  const p = sh.protect().setDescription('Busca — só a célula amarela é pra digitar').setWarningOnly(true);
  p.setUnprotectedRanges([sh.getRange('B3')]);
  return sh;
}

function hrgEnsureLog_(ss) {
  let sh = ss.getSheetByName(HR_GLOBAL.logSheet);
  if (!sh) {
    sh = ss.insertSheet(HR_GLOBAL.logSheet);
    sh.getRange(1, 1, 1, HRG_LOG_HEADERS_.length).setValues([HRG_LOG_HEADERS_])
      .setFontWeight('bold').setFontColor('#FFFFFF').setBackground('#334155');
    sh.setFrozenRows(1);
    sh.setColumnWidth(8, 420);
    sh.setTabColor('#64748B');
  }
  return sh;
}

/** Recria fórmulas (Busca + abas de país) e reordena as abas. Rodar quando mexer em colunas de Todos. */
function hrgRebuildViews_(ss) {
  const all = hrgEnsureAll_(ss);
  const H = all.headers, kC = hrgColMap_(H)['country'];
  const last = all.sheet.getLastRow();
  const countries = {};
  if (last > 1) {
    all.sheet.getRange(2, kC + 1, last - 1, 1).getValues().forEach(function (r) {
      const s = String(r[0] == null ? '' : r[0]).trim();
      if (s) countries[s] = true;
    });
  }
  hrgEnsureSearch_(ss, H);
  hrgEnsureLog_(ss);
  Object.keys(countries).forEach(function (c) { hrgEnsureCountryTab_(ss, c, H, true); });
  // ordem: Busca, Todos, países (LATAM → NA → APAC → EMEA, alfabético), log, resto
  const names = ss.getSheets().map(function (s) { return s.getName(); });
  const tabs = names.filter(function (n) { return countries[n] || hrgCountry_(n); })
    .sort(function (a, b) { return hrgTabSortKey_(a) < hrgTabSortKey_(b) ? -1 : 1; });
  const want = [HR_GLOBAL.searchSheet, HR_GLOBAL.allSheet].concat(tabs, [HR_GLOBAL.logSheet]);
  let pos = 1;
  want.forEach(function (n) {
    const sh = ss.getSheetByName(n);
    if (!sh) return;
    ss.setActiveSheet(sh);
    ss.moveActiveSheet(pos++);
  });
  ss.setActiveSheet(ss.getSheetByName(HR_GLOBAL.searchSheet));
  return { countries: Object.keys(countries).length, columns: H.length };
}

/** ▶ RODAR NO EDITOR (uma vez): cria a HR Global, copia a HR da Mastersheet e monta as abas. */
function setupHrGlobal() {
  const ss = hrGlobalSs_(true);
  const r = syncHrGlobalFromMastersheet_(ss);
  const v = hrgRebuildViews_(ss);
  const msg = '[HR Global] pronto → ' + ss.getUrl() + ' · ' + r.added + ' motorista(s) copiado(s), ' + r.filled +
              ' completado(s), ' + r.same + ' já estavam iguais · ' + v.countries + ' aba(s) de país · ' + v.columns + ' colunas';
  Logger.log(msg);
  return msg;
}
/** ▶ Pode rodar no editor quando quiser (ou num gatilho): traz da HR o que for novo, sem sobrescrever. */
function syncHrGlobalFromMastersheet() {
  const ss = hrGlobalSs_(false);
  const r = syncHrGlobalFromMastersheet_(ss);
  if (r.added || r.columns) hrgRebuildViews_(ss);
  return r;
}
/** ▶ Recria Busca/abas de país (ex.: depois de adicionar ou renomear coluna em Todos). */
function rebuildHrGlobalViews() { return hrgRebuildViews_(hrGlobalSs_(false)); }

/**
 * POST saveGlobalDriver (driver-registration.html).
 * data: { lang, hp (honeypot — tem que vir vazio), f: { region, countryCode, countryOther, state, city, zip,
 *         address, firstNames, surname, dob, nationality, personalEmail, corporateEmail, phone, idType, idNumber,
 *         licenseNumber, licenseExpiry, emergencyName, emergencyRelation, emergencyPhone, companyTaxId, notes, consent } }
 * Casa com quem já está em Todos SÓ por e-mail (corporativo ou pessoal) e atualiza as células que mudaram,
 * registrando "antes → depois" no log. Sem e-mail conhecido = linha nova ("New — review").
 */
function saveGlobalDriver_(data) {
  const fail = function (m) { return { success: false, version: 'v5.91', error: m }; };
  if (!data || typeof data !== 'object') return fail('payload inválido');
  if (String(data.hp || '').trim()) return { success: true, version: 'v5.91', mode: 'ignored' };   // robô
  const f = (data.f && typeof data.f === 'object') ? data.f : {};
  const str = function (k, max) { return String(f[k] == null ? '' : f[k]).replace(/\s+/g, ' ').trim().slice(0, max || 200); };
  const emailOk = function (e) { return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e); };

  const region = str('region', 10).toUpperCase();
  if (!HRG_REGIONS_[region]) return fail('região inválida');
  let c = hrgCountry_(str('countryCode', 2));
  let country = '';
  if (c) {
    if (c.region !== region) return fail('o país não é dessa região');
    country = c.name;
  } else {
    country = str('countryOther', 60);
    if (!country) return fail('país obrigatório');
    c = hrgCountry_(country);
    if (c) country = c.name;
  }
  const first = str('firstNames', 80), sur = str('surname', 80);
  if (!first || !sur) return fail('nome e sobrenome obrigatórios');
  const pEmail = str('personalEmail', 120).toLowerCase();
  if (!emailOk(pEmail)) return fail('e-mail pessoal inválido');
  const cEmail = str('corporateEmail', 120).toLowerCase();
  if (cEmail && !emailOk(cEmail)) return fail('e-mail corporativo inválido');
  const phone = str('phone', 40);
  if (phone.replace(/\D/g, '').length < 6) return fail('telefone inválido');
  if (f.consent !== true) return fail('consentimento obrigatório');

  const dob = hrgDate_(str('dob', 10));
  let age = '';
  if (/^\d{4}-\d{2}-\d{2}$/.test(dob)) {
    const now = new Date(), y = +dob.slice(0, 4), m = +dob.slice(5, 7), d = +dob.slice(8, 10);
    age = now.getFullYear() - y - ((now.getMonth() + 1 < m || (now.getMonth() + 1 === m && now.getDate() < d)) ? 1 : 0);
    if (age < 14 || age > 100) return fail('data de nascimento inválida');
  }
  const emName = str('emergencyName', 80), emRel = str('emergencyRelation', 40), emPhone = str('emergencyPhone', 40);
  const em = (emName + (emRel ? ' (' + emRel + ')' : '') + (emPhone ? ((emName || emRel) ? ' · ' : '') + emPhone : '')).trim();
  const taxId = str('companyTaxId', 40);
  const lang = String(data.lang || '').slice(0, 5);
  const notes = String(f.notes == null ? '' : f.notes).replace(/\r\n?/g, '\n').trim().slice(0, 1000);

  const vals = {
    'Driver Full Name': first + ' ' + sur,
    'First and Second Name': first, 'Surname': sur,
    'Region': region, 'Country': country, 'Country Code': c ? c.code : '',
    'Program': HR_GLOBAL.program,
    'State / Province': str('state', 80), 'City': str('city', 80), 'Zip Code': str('zip', 20), 'Full Adress': str('address', 300),
    'Phone Number': phone, 'Personal E-mail': pEmail, 'Corporate E-mail': cEmail,
    'Nationality': (hrgCountry_(str('nationality', 60)) || {}).name || str('nationality', 60),
    'Date of Birth': dob, 'Age': age,
    'Id Type': str('idType', 40), 'Id Number': str('idNumber', 40),
    'Driver License Number': str('licenseNumber', 40), 'Driver License Expiry': hrgDate_(str('licenseExpiry', 10)),
    'Emergency Contact': em,
    'Company Tax ID': taxId, 'CNPJ (Brazil)': c && c.code === 'BR' ? taxId : '',
    'Preferred Language': lang, 'Driver Notes': notes,
  };

  const lock = LockService.getScriptLock();
  let locked = false;
  try { locked = lock.tryLock(20000); } catch (e) { locked = false; }
  if (!locked) return fail('servidor ocupado — tente de novo em 1 minuto');
  try {
    const ss = hrGlobalSs_(false);
    const all = hrgEnsureAll_(ss);
    const sheet = all.sheet, H = all.headers, nC = H.length, col = hrgColMap_(H);
    const tz = ss.getSpreadsheetTimeZone();
    const nowTxt = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');
    const last = sheet.getLastRow();
    const rows = last > 1 ? sheet.getRange(2, 1, last - 1, nC).getValues() : [];
    const idx = hrgIndex_(rows, col);
    let hit = null;
    [cEmail, pEmail].forEach(function (e) { if (hit == null && e && idx.byEmail[e] != null) hit = idx.byEmail[e]; });
    // v5.96: e-mail diferente do que já está na planilha (ex.: veio da planilha dos EUA) → nome + país + nascimento
    let byPerson = false;
    // v5.99: mesmo nome (sem acento/caixa/espaço extra) + país → mesma ficha (não duplica quem veio dos EUA com o e-mail oficial)
    if (hit == null) { hit = hrgFindByName_(rows, col, { name: first + ' ' + sur, country: country, dob: dob, corp: cEmail }, tz); byPerson = hit != null; }
    if (hit == null) { hit = hrgFindPerson_(rows, col, { name: first + ' ' + sur, country: country, dob: dob }, tz); byPerson = hit != null; }

    vals['Form Submitted At'] = nowTxt;
    vals['Last Updated'] = nowTxt;
    const isMeta = {};
    HRG_META_HEADERS_.forEach(function (h) { isMeta[hrgKey_(h)] = true; });
    const changes = [];
    const ADDR = { 'City': 1, 'State / Province': 1, 'Zip Code': 1 };
    let mode, addrChanged = false;
    if (hit == null) {
      mode = 'created';
      vals['Type'] = 'Driver';
      vals['Source'] = 'Form';
      vals['Form Status'] = 'New — review';
      const out = new Array(nC).fill('');
      Object.keys(vals).forEach(function (h) {
        const k = col[hrgKey_(h)];
        if (k != null && vals[h] !== '' && vals[h] != null) out[k] = hrgCell_(vals[h]);
      });
      hrgEnsureRows_(sheet, last + 2);
      sheet.getRange(last + 1, 1, 1, nC).setValues([out]);
    } else {
      mode = 'updated';
      const cur = rows[hit], rowNum = hit + 2;
      const src = String(cur[col['source']] || '');
      if (!/form/i.test(src)) vals['Source'] = src ? src + ' + Form' : 'Form';
      vals['Form Status'] = 'Updated by driver';
      if (byPerson) changes.push('(mesma pessoa por nome + país + nascimento — e-mail diferente do que estava na planilha)');
      // Resposta do motorista vale por cima do que veio da planilha da equipe/Mastersheet; campo que ele
      // deixou vazio NÃO apaga o que já tinha. Só as células que mudaram (preserva links/fórmulas).
      Object.keys(vals).forEach(function (h) {
        const k = col[hrgKey_(h)], v = vals[h];
        if (k == null || v === '' || v == null) return;
        const old = String(cur[k] instanceof Date ? hrgDate_(cur[k], tz) : (cur[k] == null ? '' : cur[k])).replace(/^'/, '').trim();
        if (old === String(v)) return;
        if (ADDR[h]) addrChanged = true;
        if (!isMeta[hrgKey_(h)]) changes.push(h + ': ' + (old || '∅') + ' → ' + v);
        sheet.getRange(rowNum, k + 1).setValue(hrgCell_(v));
      });
    }
    // v5.95: coordenada da casa (cidade/ZIP) pro mapa do Plano 2027 — não-fatal.
    // v5.96: endereço mudou pelo formulário → recalcula (se o Maps não achar, fica a coordenada anterior).
    try { hrgGeocodeRowIfMissing_(sheet, col, mode === 'created' ? last + 1 : hit + 2, addrChanged); } catch (eGeo) { Logger.log('[HR Global] geocode do envio falhou: ' + eGeo); }
    hrgEnsureCountryTab_(ss, country, H, all.added > 0);
    if (all.added) hrgRebuildViews_(ss);
    const payload = {};
    Object.keys(f).forEach(function (k) { if (k !== 'consent') payload[k] = String(f[k] == null ? '' : f[k]).slice(0, 300); });
    payload.consent = true;
    hrgEnsureLog_(ss).appendRow([nowTxt, mode === 'created' ? 'New' : (changes.length ? 'Updated' : 'Same data'), region, country,
      first + ' ' + sur, pEmail, cEmail, changes.join('\n'), lang, JSON.stringify(payload)].map(hrgCell_));
    Logger.log('[HR Global] ' + mode + ' · ' + country + ' · ' + pEmail + (changes.length ? ' · ' + changes.length + ' mudança(s)' : ''));
    return { success: true, version: 'v5.91', mode: mode, changes: changes.length };
  } catch (err) {
    Logger.log('saveGlobalDriver_ erro: ' + err);
    return fail(String(err && err.message || err));
  } finally {
    lock.releaseLock();
  }
}

/** GET getHrGlobalStatus — só pra conferir o deploy/setup (não devolve dado pessoal). */
function getHrGlobalStatus_() {
  const id = PropertiesService.getScriptProperties().getProperty(HR_GLOBAL.propKey);
  if (!id) return { success: true, version: 'v5.91', configured: false };
  try {
    const ss = SpreadsheetApp.openById(id);
    const all = ss.getSheetByName(HR_GLOBAL.allSheet);
    const log = ss.getSheetByName(HR_GLOBAL.logSheet);
    return { success: true, version: 'v5.91', configured: true,
             drivers: all ? Math.max(0, all.getLastRow() - 1) : 0,
             submissions: log ? Math.max(0, log.getLastRow() - 1) : 0,
             tabs: ss.getSheets().length };
  } catch (e) {
    return { success: true, version: 'v5.91', configured: false, error: String(e) };
  }
}

// ================================================================
// v5.92/v5.93: hr-global.html — CONSULTA da HR Global (página leve).
// ----------------------------------------------------------------
// POST getHrGlobal → aba Todos inteira (valores como aparecem na planilha)
// + links da FILE LINK + últimos envios do formulário.
// v5.93: SEM chave (pedido do Lucas, 2026-11-24) — por enquanto a página fica só pro
// login "fuss" (gate client-side, como o resto do portal); depois abre pro time.
// ⚠ Traz documento/nascimento/endereço de todo mundo: quem chamar o endpoint direto
// (a URL do Web App está no GitHub) recebe os dados. A v5.92 tinha a chave
// HR_GLOBAL_VIEW_KEY — se precisar de novo, está no histórico do git (commit 98553a3).
// ================================================================
function hrgRichUrl_(rt) {
  if (!rt) return '';
  let u = rt.getLinkUrl();
  if (!u) {
    const runs = rt.getRuns();
    for (let k = 0; k < runs.length && !u; k++) u = runs[k].getLinkUrl();
  }
  return u || '';
}

/** POST getHrGlobal (hr-global.html). */
function getHrGlobal_() {
  const V = 'v5.93';
  try {
    const ss = hrGlobalSs_(false);
    const sh = ss.getSheetByName(HR_GLOBAL.allSheet);
    if (!sh) return { success: false, version: V, code: 'notConfigured', error: 'A aba ' + HR_GLOBAL.allSheet + ' não existe — rode setupHrGlobal()' };
    const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
    const trim = function (h) { return String(h == null ? '' : h).trim(); };
    const headers = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(trim);
    const rows = [];
    if (lastRow > 1) {
      const n = lastRow - 1;
      const vals = sh.getRange(2, 1, n, lastCol).getDisplayValues();
      const links = {};
      ['FILE LINK', 'Document URL (do not edit)'].forEach(function (h) {
        const c = headers.indexOf(h);
        if (c < 0) return;
        sh.getRange(2, c + 1, n, 1).getRichTextValues().forEach(function (r, i) {
          const u = hrgRichUrl_(r[0]);
          if (u) (links[i] = links[i] || {})[c] = u;
        });
      });
      vals.forEach(function (r, i) {
        if (!r.some(function (c) { return c !== ''; })) return;
        const o = { n: i + 2, v: r };
        if (links[i]) o.l = links[i];
        rows.push(o);
      });
    }
    // v5.99: rede de segurança — a 2ª ficha da mesma pessoa (mesmo e-mail ou nome+país) não aparece; dedupeHrGlobal() apaga de vez
    let dupHidden = 0;
    try { dupHidden = hrgHideDupRows_(headers, rows); } catch (e) { Logger.log('getHrGlobal_ dedupe: ' + e); }
    // Envios do formulário, do mais novo pro mais antigo (sem o Payload JSON: pesado e repetido)
    let log = { headers: [], rows: [], total: 0 };
    const lg = ss.getSheetByName(HR_GLOBAL.logSheet);
    if (lg && lg.getLastRow() > 1) {
      const lc = lg.getLastColumn(), total = lg.getLastRow() - 1;
      const lh = lg.getRange(1, 1, 1, lc).getDisplayValues()[0].map(trim);
      const keep = [];
      lh.forEach(function (h, i) { if (!/^payload/i.test(h)) keep.push(i); });
      const take = Math.min(500, total);
      const lv = lg.getRange(lg.getLastRow() - take + 1, 1, take, lc).getDisplayValues().reverse();
      log = {
        headers: keep.map(function (i) { return lh[i]; }),
        rows: lv.map(function (r) { return keep.map(function (i) { return r[i]; }); }),
        total: total,
      };
    }
    return { success: true, version: V, at: new Date().toISOString(), sheetUrl: ss.getUrl(), gid: sh.getSheetId(),
             headers: headers, rows: rows, log: log, dupHidden: dupHidden };
  } catch (err) {
    Logger.log('getHrGlobal_ erro: ' + err);
    return { success: false, version: V, error: String(err && err.message || err) };
  }
}

// ================================================================
// v5.94: PLANO 2027 (latamace.com/2027/) — planejamento do Street View 2027.
// ----------------------------------------------------------------
// Planilha PRÓPRIA "Plano 2027 — Street View" (conta dona do script; id em Script
// Properties PLAN2027_SPREADSHEET_ID). NUNCA grava na Mastersheet: só LÊ a VID Status
// (frota) e a HR Global (motoristas atuais).
// O escopo vem das planilhas da Google — "[ACE 2027] Scope & Recruiting" (NA) e
// "[LATAM] GSV New Hires 2027" —: o Lucas baixa .xlsx e sobe na página, que lê o
// arquivo no navegador e manda pronto (importPlan2027).
// Abas: Escopo (local × mês) · Vagas (1 linha por vaga) · Decisões (fica/sai por
// motorista) · Mapas (KML/KMZ → GeoJSON numa pasta do Drive) · Importações (log) ·
// Áreas Assignadas (área do My Maps → quem fica com ela; NÃO é a "Scope Assignments" da Mastersheet).
// setupPlan2027() cria tudo (e autoriza o geocoder); o 1º import também cria sozinho.
// ⚠ Endpoint aberto, igual HR Global v5.93: devolve nome/cidade/lat-lng dos motoristas.
// ================================================================
const P27_V_ = 'v6.10';   // v6.10: admissão CLT no fuso de SP (vinha 1 dia antes) · v6.09: drivers[].adm/admSrc (admissão CLT do Brasil) + fx.BRL · v6.08: assign/unassignPlan2027Area
const PLAN2027 = {
  propKey: 'PLAN2027_SPREADSHEET_ID',
  folderKey: 'PLAN2027_FOLDER_ID',
  title: 'Plano 2027 — Street View',
  folderTitle: 'Plano 2027 — mapas',
  scopeSheet: 'Escopo',
  slotsSheet: 'Vagas',
  decisionsSheet: 'Decisões',
  mapsSheet: 'Mapas',
  importsSheet: 'Importações',
  assignSheet: 'Áreas Assignadas',   // áreas do My Maps assignadas na página do plano (só aqui; nunca na Mastersheet)
};
const P27_MONTHS_ = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const P27_SCOPE_HEADERS_ = ['Key', 'Region', 'Country', 'Location', 'Scope Km'].concat(P27_MONTHS_)
  .concat(['Peak', 'Driver Months', 'Lat', 'Lng', 'Geo', 'Notes', 'Imported At', 'Source File']);
const P27_SLOT_HEADERS_ = ['Region', 'Country', 'Slot', 'Hiring Status', 'Order Month', 'Name', 'City', 'State',
  'Duration (mos)', 'Training', 'Training Date', 'Trainer', 'Xpense Email', 'Imported At', 'Source File'];
const P27_DECISION_HEADERS_ = ['Driver Key', 'Driver Name', 'Country', 'Decision', 'Target Location', 'Note', 'Updated At', 'Updated By'];
// v5.98: Month From/To = período do arquivo dentro de 2027 (1–12). Vazio = vale pro ano todo (mapas antigos continuam assim).
const P27_MAP_HEADERS_ = ['Uploaded At', 'Region', 'Label', 'Filename', 'File Id', 'Features', 'Uploaded By', 'Month From', 'Month To'];
const P27_IMPORT_HEADERS_ = ['Imported At', 'Region', 'Countries', 'Source File', 'Locations', 'Slots', 'By'];
const P27_DECISIONS_ = { keep: 1, release: 1, relocate: 1, undecided: 1, rehire: 1 };   // v5.97: rehire = chamar inativo de volta
// Áreas assignadas: 1 linha por área (Area Key = chave que a página monta — collection_area_id do KML ou
// centróide + nº de vértices; sem o fileId, pra valer de novo quando o mesmo mapa é subido outra vez).
// Kind: active (motorista ativo) · recall (inativo recomendado pra chamar de volta) · other (nome digitado).
const P27_ASSIGN_HEADERS_ = ['Area Key', 'Area Name', 'Folder', 'Map File Id', 'Map Label', 'Region', 'Lat', 'Lng', 'Location',
  'Assignee', 'Assignee Key', 'Kind', 'Assigned At', 'Assigned By'];
const P27_ASSIGN_KINDS_ = { active: 1, recall: 1, other: 1 };

/** Roteia os POST *Plan2027 (despachado no doPost ANTES do ensureSheetsExist). */
function plan2027Dispatch_(data) {
  try {
    switch (String(data.type)) {
      case 'getPlan2027': return getPlan2027_();
      case 'importPlan2027': return importPlan2027_(data);
      case 'geocodePlan2027': return geocodePlan2027_(data);
      case 'savePlan2027Geo': return savePlan2027Geo_(data);
      case 'savePlan2027Decision': return savePlan2027Decision_(data);
      case 'savePlan2027Map': return savePlan2027Map_(data);
      case 'getPlan2027Map': return getPlan2027Map_(data);
      case 'deletePlan2027Map': return deletePlan2027Map_(data);
      case 'updatePlan2027Map': return updatePlan2027Map_(data);   // v5.98: troca período/nome de um mapa já salvo
      case 'assignPlan2027Area': return assignPlan2027Area_(data);       // área do My Maps → pessoa (upsert)
      case 'unassignPlan2027Area': return unassignPlan2027Area_(data);   // tira a assignação
    }
    return { success: false, version: P27_V_, error: 'tipo desconhecido: ' + data.type };
  } catch (err) {
    if (!(err && err.code === 'notConfigured')) Logger.log('[Plano 2027] ' + data.type + ' erro: ' + (err && err.stack || err));
    return { success: false, version: P27_V_, code: (err && err.code) || '', error: String(err && err.message || err) };
  }
}

// ---------- helpers ----------
function p27Str_(v) { return String(v == null ? '' : v).trim(); }
/** Texto curto e seguro pra célula (corta + apóstrofo em fórmula/número, ver hrgCell_). */
function p27Text_(v, max) { return hrgCell_(p27Str_(v).slice(0, max || 300)); }
function p27Num_(v) {
  if (typeof v === 'number') return isFinite(v) ? v : null;
  const s = p27Str_(v).replace(/\s/g, '');
  if (!s) return null;
  // "1,234.5" (en) · "1.234,5" (pt) · "-23,55" (vírgula decimal)
  let t = s;
  if (/^-?\d{1,3}(,\d{3})+(\.\d+)?$/.test(t)) t = t.replace(/,/g, '');
  else if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(t)) t = t.replace(/\./g, '').replace(',', '.');
  else t = t.replace(',', '.');
  const n = Number(t);
  return isFinite(n) ? n : null;
}
/** Nome normalizado pra chave: minúsculo, sem acento, espaços simples. */
function p27Norm_(s) { return normCountry_(s).replace(/\s+/g, ' ').trim(); }
function p27Iso_(v) { return v instanceof Date && !isNaN(v.getTime()) ? v.toISOString() : p27Str_(v); }

/** Abre a planilha do Plano 2027. createIfMissing=true cria (setup/1º import). */
function plan2027Ss_(createIfMissing) {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty(PLAN2027.propKey);
  if (id) {
    try { return SpreadsheetApp.openById(id); } catch (e) {
      if (!createIfMissing) throw new Error('Plano 2027: não consegui abrir a planilha ' + id + ' (' + e + ')');
      Logger.log('[Plano 2027] ⚠ o id salvo não abre (' + e + ') — criando outra planilha');
    }
  }
  if (!createIfMissing) {
    const err = new Error('Plano 2027 ainda não tem planilha — importe a primeira planilha de escopo (ou rode setupPlan2027())');
    err.code = 'notConfigured';
    throw err;
  }
  const ss = SpreadsheetApp.create(PLAN2027.title);
  ss.setSpreadsheetLocale('en_US');
  ss.setSpreadsheetTimeZone(Session.getScriptTimeZone());
  props.setProperty(PLAN2027.propKey, ss.getId());
  Logger.log('[Plano 2027] planilha criada: ' + ss.getUrl());
  p27Sheet_(ss, PLAN2027.scopeSheet, P27_SCOPE_HEADERS_);
  p27Sheet_(ss, PLAN2027.slotsSheet, P27_SLOT_HEADERS_);
  p27Sheet_(ss, PLAN2027.decisionsSheet, P27_DECISION_HEADERS_);
  p27Sheet_(ss, PLAN2027.mapsSheet, P27_MAP_HEADERS_);
  p27Sheet_(ss, PLAN2027.importsSheet, P27_IMPORT_HEADERS_);
  return ss;
}

/** Pasta do Drive dos mapas (GeoJSON). Fica privada — a página lê pelo getPlan2027Map. */
function p27Folder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty(PLAN2027.folderKey);
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { Logger.log('[Plano 2027] ⚠ pasta ' + id + ' não abre: ' + e); } }
  const f = DriveApp.createFolder(PLAN2027.folderTitle);
  props.setProperty(PLAN2027.folderKey, f.getId());
  return f;
}

/**
 * Aba com o cabeçalho garantido (coluna que falta vai pro fim; reaproveita a "Sheet1"
 * vazia da planilha nova). Retorna { sheet, headers, col } — col = hrgColMap_ (minúsculo).
 */
function p27Sheet_(ss, name, wanted) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    const ours = [PLAN2027.scopeSheet, PLAN2027.slotsSheet, PLAN2027.decisionsSheet, PLAN2027.mapsSheet, PLAN2027.importsSheet, PLAN2027.assignSheet];
    const spare = ss.getSheets().filter(function (s) {
      return ours.indexOf(s.getName()) < 0 && s.getLastRow() === 0 && s.getLastColumn() === 0;
    })[0];
    if (spare) { sh = spare; sh.setName(name); } else sh = ss.insertSheet(name);
  }
  const lastCol = sh.getLastColumn();
  const headers = lastCol ? sh.getRange(1, 1, 1, lastCol).getValues()[0].map(p27Str_) : [];
  const have = {};
  headers.forEach(function (h) { if (h) have[hrgKey_(h)] = true; });
  const add = wanted.filter(function (h) { return !have[hrgKey_(h)]; });
  if (add.length) {
    const need = headers.length + add.length;
    if (sh.getMaxColumns() < need) sh.insertColumnsAfter(sh.getMaxColumns(), need - sh.getMaxColumns());
    sh.getRange(1, headers.length + 1, 1, add.length).setValues([add]);
    Array.prototype.push.apply(headers, add);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold').setFontColor('#FFFFFF').setBackground('#1A365D');
    sh.setFrozenRows(1);
  }
  return { sheet: sh, headers: headers, col: hrgColMap_(headers) };
}

/** Linhas de dados (getValues) com a largura do cabeçalho. */
function p27Rows_(t) {
  const n = t.sheet.getLastRow() - 1;
  if (n < 1 || !t.headers.length) return [];
  return t.sheet.getRange(2, 1, n, t.headers.length).getValues();
}

/** Reescreve o corpo inteiro da aba (limpa as linhas antigas). */
function p27WriteBody_(t, rows) {
  const sh = t.sheet, w = t.headers.length;
  const old = sh.getLastRow() - 1;
  if (old > 0) sh.getRange(2, 1, old, Math.max(w, sh.getLastColumn())).clearContent();
  if (!rows.length) return;
  hrgEnsureRows_(sh, rows.length + 1);
  sh.getRange(2, 1, rows.length, w).setValues(rows.map(function (r) {
    const x = r.slice(0, w);
    while (x.length < w) x.push('');
    return x;
  }));
}

function p27Row_(t, obj) {
  return t.headers.map(function (h) { const v = obj[h]; return v == null ? '' : v; });
}

/** "Portland, Oregon (Hood River, Oregon)" → "Hood River, Oregon"; "Rosario (2x)" → "Rosario";
 *  "Cody/Worland, Wyoming" → "Cody, Wyoming"; "Santa Rosa - La pampa" → "Santa Rosa, La pampa". */
function p27GeoQuery_(loc) {
  let s = p27Str_(loc);
  const m = s.match(/\(([^)]*)\)/);
  if (m && m[1].indexOf(',') >= 0) s = m[1];
  s = s.replace(/\([^)]*\)/g, ' ');
  const parts = s.split('/');
  let first = parts[0].trim();
  if (first.indexOf(',') < 0 && parts.length > 1) {
    const last = parts[parts.length - 1];
    const k = last.indexOf(',');
    if (k >= 0) first += last.slice(k);
  }
  return first.replace(/\s+-\s+/g, ', ').replace(/\s+/g, ' ').replace(/,\s*$/, '').trim();
}

// ---------- leitura ----------
/** POST getPlan2027 → tudo que a página precisa numa chamada só. */
function getPlan2027_() {
  const warnings = [];
  let ss = null;
  try { ss = plan2027Ss_(false); } catch (e) { if (e.code !== 'notConfigured') throw e; }

  const scope = [], slots = [], decisions = {}, maps = [], imports = [];
  let assignments = [];
  if (ss) {
    const T = p27Sheet_(ss, PLAN2027.scopeSheet, P27_SCOPE_HEADERS_), c = T.col;
    p27Rows_(T).forEach(function (r) {
      const key = p27Str_(r[c['key']]);
      if (!key) return;
      const lat = p27Num_(r[c['lat']]), lng = p27Num_(r[c['lng']]);
      scope.push({
        key: key, region: p27Str_(r[c['region']]).toUpperCase(), cc: p27Str_(r[c['country']]).toUpperCase(),
        location: p27Str_(r[c['location']]), km: p27Num_(r[c['scope km']]) || 0,
        m: P27_MONTHS_.map(function (mo) { return p27Num_(r[c[mo.toLowerCase()]]) || 0; }),
        lat: lat, lng: lng, geo: p27Str_(r[c['geo']]), notes: p27Str_(r[c['notes']]),
      });
    });
    const S = p27Sheet_(ss, PLAN2027.slotsSheet, P27_SLOT_HEADERS_), s = S.col;
    p27Rows_(S).forEach(function (r) {
      const cc = p27Str_(r[s['country']]).toUpperCase();
      if (!cc) return;
      slots.push({
        region: p27Str_(r[s['region']]).toUpperCase(), cc: cc, slot: p27Num_(r[s['slot']]) || 0,
        status: p27Str_(r[s['hiring status']]), month: p27Str_(r[s['order month']]), name: p27Str_(r[s['name']]),
        city: p27Str_(r[s['city']]), state: p27Str_(r[s['state']]), dur: p27Num_(r[s['duration (mos)']]),
        training: p27Str_(r[s['training']]), trainingDate: p27Iso_(r[s['training date']]).slice(0, 10),
        trainer: p27Str_(r[s['trainer']]), email: p27Str_(r[s['xpense email']]).toLowerCase(),
      });
    });
    const D = p27Sheet_(ss, PLAN2027.decisionsSheet, P27_DECISION_HEADERS_), d = D.col;
    p27Rows_(D).forEach(function (r) {
      const key = p27Str_(r[d['driver key']]).toLowerCase();
      if (!key) return;
      decisions[key] = {
        decision: p27Str_(r[d['decision']]), target: p27Str_(r[d['target location']]), note: p27Str_(r[d['note']]),
        at: p27Iso_(r[d['updated at']]), by: p27Str_(r[d['updated by']]),
        name: p27Str_(r[d['driver name']]), country: p27Str_(r[d['country']]),
      };
    });
    const M = p27Sheet_(ss, PLAN2027.mapsSheet, P27_MAP_HEADERS_), mm = M.col;
    p27Rows_(M).forEach(function (r) {
      const id = p27Str_(r[mm['file id']]);
      if (!id) return;
      maps.push({
        at: p27Iso_(r[mm['uploaded at']]), region: p27Str_(r[mm['region']]).toUpperCase(), label: p27Str_(r[mm['label']]),
        filename: p27Str_(r[mm['filename']]), fileId: id, features: p27Num_(r[mm['features']]) || 0, by: p27Str_(r[mm['uploaded by']]),
        from: p27MapMonth_(r[mm['month from']]), to: p27MapMonth_(r[mm['month to']]),   // v5.98: null/null = ano todo
      });
    });
    const I = p27Sheet_(ss, PLAN2027.importsSheet, P27_IMPORT_HEADERS_), ii = I.col;
    p27Rows_(I).slice(-20).reverse().forEach(function (r) {
      imports.push({
        at: p27Iso_(r[ii['imported at']]), region: p27Str_(r[ii['region']]), countries: p27Str_(r[ii['countries']]),
        file: p27Str_(r[ii['source file']]), locations: p27Num_(r[ii['locations']]) || 0, slots: p27Num_(r[ii['slots']]) || 0,
        by: p27Str_(r[ii['by']]),
      });
    });
    // áreas do My Maps assignadas (aba própria) — erro aqui não derruba o resto do plano
    try { assignments = p27Assignments_(ss); } catch (e) { warnings.push('Áreas assignadas: ' + (e && e.message || e)); }
  }

  let drivers = [];
  try { drivers = p27Drivers_(); } catch (e) { warnings.push('HR Global: ' + (e && e.message || e)); }
  drivers = p27DedupeDrivers_(drivers);   // v5.99: mesma pessoa 2× na HR Global (form + planilha dos EUA) conta 1
  // v6.09: custo pra demitir (Brasil, CLT) — admissão da Mastersheet; sem ela, a da HR Global. A "First Joining Date"
  // NÃO serve: em vários é a entrada como PJ (2024), antes da carteira assinada (dez/2025 em diante)
  let adm = {};
  try { adm = p27BrAdmissions_(); } catch (e) { warnings.push('Mastersheet (admissão CLT): ' + (e && e.message || e)); }
  drivers.forEach(function (d) {
    const renov = /^\d{4}-\d{2}-\d{2}$/.test(d.renov || '') ? d.renov : '';
    delete d.renov;
    if (d.cc !== 'BR') return;
    const a = adm[String(d.email || '').toLowerCase()];
    if (a) { d.adm = a; d.admSrc = 'master'; } else if (renov) { d.adm = renov; d.admSrc = 'hrg'; }
  });
  let brl = null;
  try { brl = getUsdRate_('BRL'); } catch (e) { brl = null; }
  let fleet = {};
  try { fleet = p27Fleet_(); } catch (e) { warnings.push('Frota (VID Status): ' + (e && e.message || e)); }

  return {
    success: true, version: P27_V_, at: new Date().toISOString(), configured: !!ss,
    sheetUrl: ss ? ss.getUrl() : '', scope: scope, slots: slots, decisions: decisions, maps: maps, imports: imports,
    assignments: assignments,   // sempre array: a página usa a presença do campo pra saber que o backend já assigna áreas
    drivers: drivers, fleet: fleet, warnings: warnings,
    fx: { BRL: brl },   // v6.09: US$ 1 = R$ x (open.er-api, cache de 1h); null = sem cotação
  };
}

/** v6.09: admissão CLT dos motoristas do Brasil na Mastersheet (RH do portal), pela coluna "Joining Date/Renovation Date".
 *  Corporate E-mail (minúsculo) → 'yyyy-MM-dd'. Mesmo e-mail em 2 linhas (recontratado) = a admissão mais recente. */
function p27BrAdmissions_() {
  const vals = getHrValues_();
  const col = hrgColMap_((vals[0] || []).map(p27Str_));
  const iE = col[hrgKey_('Corporate E-mail')], iJ = col[hrgKey_('Joining Date/Renovation Date')], iC = col[hrgKey_('Country')];
  const out = {};
  if (iE == null || iJ == null || iC == null) return out;
  for (let i = 1; i < vals.length; i++) {
    const r = vals[i], e = p27Str_(r[iE]).toLowerCase(), c = hrgCountry_(r[iC]);
    if (!e || !c || c.code !== 'BR') continue;
    const d = hrgDate_(r[iJ], 'America/Sao_Paulo');   // v6.10: no fuso do script a meia-noite de SP virava o dia anterior
    if (/^\d{4}-\d{2}-\d{2}$/.test(d) && (!out[e] || d > out[e])) out[e] = d;
  }
  return out;
}

/** Motoristas da HR Global (aba Todos), enxutos: só o que o plano usa. */
function p27Drivers_() {
  const ss = hrGlobalSs_(false);
  const sh = ss.getSheetByName(HR_GLOBAL.allSheet);
  if (!sh || sh.getLastRow() < 2) return [];
  const vals = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  const col = hrgColMap_(vals[0].map(p27Str_));
  const g = function (r, h) { const i = col[hrgKey_(h)]; return i == null ? '' : r[i]; };
  const out = [];
  for (let i = 1; i < vals.length; i++) {
    const r = vals[i];
    const name = p27Str_(g(r, 'Driver Full Name')) || (p27Str_(g(r, 'First and Second Name')) + ' ' + p27Str_(g(r, 'Surname'))).trim();
    if (!name) continue;
    const corp = p27Str_(g(r, 'Corporate E-mail')).toLowerCase(), pers = p27Str_(g(r, 'Personal E-mail')).toLowerCase();
    if (isNonFieldEmail_(corp) || isNonFieldEmail_(pers)) continue;   // v5.99: não-campo (folha, mas fora do plano de campo)
    const c = hrgCountry_(g(r, 'Country Code')) || hrgCountry_(g(r, 'Country'));
    const rawLat = g(r, 'Home Lat'), rawLng = g(r, 'Home Lng');
    const lat = p27Num_(rawLat), lng = p27Num_(rawLng);
    const ok = lat !== null && lng !== null && Math.abs(lat) <= 90 && Math.abs(lng) <= 180 && !(lat === 0 && lng === 0);
    out.push({
      key: corp || pers || ('name:' + p27Norm_(name) + '|' + (c ? c.code : '')),
      row: i + 1, name: name, region: c ? c.region : p27Str_(g(r, 'Region')).toUpperCase(),
      cc: c ? c.code : '', country: c ? c.name : p27Str_(g(r, 'Country')),
      sit: p27Str_(g(r, 'Situation')), type: p27Str_(g(r, 'Type')),
      city: p27Str_(g(r, 'City')), state: p27Str_(g(r, 'State / Province')),
      lat: ok ? lat : null, lng: ok ? lng : null, badGeo: !ok && (p27Str_(rawLat) !== '' || p27Str_(rawLng) !== ''),
      email: corp || pers, rate: p27Num_(g(r, 'Per Hour Salary (USD)')),
      since: hrgDate_(g(r, 'First Joining Date')) || hrgDate_(g(r, 'Joining Date/Renovation Date')),
      renov: c && c.code === 'BR' ? hrgDate_(g(r, 'Joining Date/Renovation Date')) : '',   // v6.09: admissão CLT (reserva, se a Mastersheet não tiver)
      end: hrgDate_(g(r, 'End Date')), src: p27Str_(g(r, 'Source')),   // v5.97: pros inativos (saiu quando / turma 2023)
      why: p27Str_(g(r, 'Feedback')).slice(0, 200), notes: p27Str_(g(r, 'Driver Notes')).slice(0, 160),   // v5.98: motivo da saída / status na planilha dos EUA (chamar de volta?)
    });
  }
  return out;
}

/** Frota por país (ISO2) da curadoria do ops-map (aba VID Status da Mastersheet — só leitura). */
function p27Fleet_() {
  const out = {};
  getVidStatus_().forEach(function (v) {
    const c = hrgCountry_(v.country) || hrgCountry_(clientCountryName_(v.country));
    const k = c ? c.code : normCountry_(v.country);
    if (!out[k]) out[k] = { active: 0, inactive: 0, cancelled: 0 };
    out[k][v.status] = (out[k][v.status] || 0) + 1;
  });
  return out;
}

// ---------- escrita ----------
/**
 * POST importPlan2027 — data: { region, fileName, by,
 *   locations: [{ country, location, km, months:[12] }],
 *   slots: [{ country, status, month, name, city, state, duration, training, trainingDate, trainer, email }] }
 * Substitui SÓ os países que vieram no arquivo (Escopo e Vagas). Lat/Lng/Notes de um local
 * que já existia (mesma chave) são mantidos — não precisa geocodificar de novo.
 */
function importPlan2027_(data) {
  const region = p27Str_(data.region).toUpperCase();
  if (!HRG_REGIONS_[region]) return { success: false, version: P27_V_, error: 'região inválida: ' + region };
  const locsIn = Array.isArray(data.locations) ? data.locations : [];
  const slotsIn = Array.isArray(data.slots) ? data.slots : [];
  if (!locsIn.length && !slotsIn.length) return { success: false, version: P27_V_, error: 'o arquivo não tem locais nem vagas' };
  if (locsIn.length > 3000 || slotsIn.length > 10000) return { success: false, version: P27_V_, error: 'arquivo grande demais' };

  const file = p27Text_(data.fileName, 200), by = p27Text_(data.by, 80);
  const skipped = [];
  const ccOf = function (v, what) {
    const c = hrgCountry_(v);
    if (c && c.region === region) return c.code;
    skipped.push(what + ': país "' + p27Str_(v) + '" não é de ' + region);
    return '';
  };
  const countries = {};
  const locs = [];
  locsIn.forEach(function (l) {
    const location = p27Str_(l && l.location).slice(0, 200);
    if (!location) return;
    const cc = ccOf(l.country, location);
    if (!cc) return;
    const months = P27_MONTHS_.map(function (_, i) {
      const n = p27Num_(l.months && l.months[i]);
      return n && n > 0 ? Math.min(n, 999) : 0;
    });
    countries[cc] = true;
    locs.push({ cc: cc, location: location, km: Math.max(0, p27Num_(l.km) || 0), months: months });
  });
  const slots = [];
  slotsIn.forEach(function (s) {
    if (!s) return;
    const cc = ccOf(s.country, 'vaga ' + p27Str_(s.city));
    if (!cc) return;
    countries[cc] = true;
    slots.push({ cc: cc, s: s });
  });
  const ccList = Object.keys(countries).sort();
  if (!ccList.length) return { success: false, version: P27_V_, error: 'nenhum país de ' + region + ' no arquivo', skipped: skipped.slice(0, 20) };

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = plan2027Ss_(true);
    const now = new Date();

    // Escopo
    const T = p27Sheet_(ss, PLAN2027.scopeSheet, P27_SCOPE_HEADERS_), c = T.col;
    const prev = {}, keepRows = [];
    p27Rows_(T).forEach(function (r) {
      const reg = p27Str_(r[c['region']]).toUpperCase(), cc = p27Str_(r[c['country']]).toUpperCase();
      if (reg === region && countries[cc]) prev[p27Str_(r[c['key']])] = r;
      else if (p27Str_(r[c['key']])) keepRows.push(r);
    });
    const seen = {};
    let needGeo = 0;
    const newRows = locs.map(function (l) {
      let key = region + '|' + l.cc + '|' + p27Norm_(l.location);
      seen[key] = (seen[key] || 0) + 1;
      if (seen[key] > 1) key += '#' + seen[key];
      const p = prev[key];
      const o = {
        'Key': key, 'Region': region, 'Country': l.cc, 'Location': hrgCell_(l.location), 'Scope Km': l.km,
        'Peak': Math.max.apply(null, l.months), 'Driver Months': l.months.reduce(function (a, b) { return a + b; }, 0),
        'Imported At': now, 'Source File': file,
      };
      P27_MONTHS_.forEach(function (mo, i) { o[mo] = l.months[i] || ''; });
      if (p) ['Lat', 'Lng', 'Geo', 'Notes'].forEach(function (h) { o[h] = p[c[h.toLowerCase()]]; });
      if (o['Lat'] === '' || o['Lat'] == null) needGeo++;
      return p27Row_(T, o);
    });
    p27WriteBody_(T, keepRows.concat(newRows));

    // Vagas
    const S = p27Sheet_(ss, PLAN2027.slotsSheet, P27_SLOT_HEADERS_), sc = S.col;
    const keepSlots = p27Rows_(S).filter(function (r) {
      const reg = p27Str_(r[sc['region']]).toUpperCase(), cc = p27Str_(r[sc['country']]).toUpperCase();
      return cc && !(reg === region && countries[cc]);
    });
    const seq = {};
    const newSlots = slots.map(function (x) {
      const s = x.s;
      seq[x.cc] = (seq[x.cc] || 0) + 1;
      const dur = p27Num_(String(s.duration == null ? '' : s.duration).replace(/[^\d.,-]/g, ''));
      return p27Row_(S, {
        'Region': region, 'Country': x.cc, 'Slot': seq[x.cc], 'Hiring Status': p27Text_(s.status, 60),
        'Order Month': p27Text_(s.month, 30), 'Name': p27Text_(s.name, 120), 'City': p27Text_(s.city, 160),
        'State': p27Text_(s.state, 120), 'Duration (mos)': dur == null ? '' : dur, 'Training': p27Text_(s.training, 60),
        'Training Date': p27Text_(s.trainingDate, 30), 'Trainer': p27Text_(s.trainer, 120),
        'Xpense Email': p27Text_(String(s.email || '').toLowerCase(), 160), 'Imported At': now, 'Source File': file,
      });
    });
    p27WriteBody_(S, keepSlots.concat(newSlots));

    const I = p27Sheet_(ss, PLAN2027.importsSheet, P27_IMPORT_HEADERS_);
    I.sheet.appendRow(p27Row_(I, {
      'Imported At': now, 'Region': region, 'Countries': ccList.join(', '), 'Source File': file,
      'Locations': newRows.length, 'Slots': newSlots.length, 'By': by,
    }));
    Logger.log('[Plano 2027] import ' + region + ' (' + ccList.join(',') + '): ' + newRows.length + ' locais, ' + newSlots.length + ' vagas, ' + needGeo + ' sem coordenada');
    return { success: true, version: P27_V_, countries: ccList, locations: newRows.length, slots: newSlots.length,
             needGeo: needGeo, skipped: skipped.slice(0, 20), skippedCount: skipped.length };
  } finally {
    lock.releaseLock();
  }
}

/**
 * POST geocodePlan2027 — geocodifica (Google, serviço Maps do Apps Script) os locais sem
 * Lat/Lng, até ~20 s por chamada; a página chama de novo enquanto remaining > 0.
 * Local não encontrado fica com Geo="not found" (a página deixa posicionar na mão).
 */
function geocodePlan2027_(data) {
  const ss = plan2027Ss_(false);
  const T = p27Sheet_(ss, PLAN2027.scopeSheet, P27_SCOPE_HEADERS_), c = T.col;
  const rows = p27Rows_(T);
  const todo = [];
  rows.forEach(function (r, i) {
    const geo = p27Str_(r[c['geo']]);
    if (p27Str_(r[c['key']]) && p27Num_(r[c['lat']]) === null && geo !== 'not found' && geo !== 'manual') todo.push(i);
  });
  const t0 = Date.now(), maxN = Math.min(Number(data && data.max) || 80, 200);
  const results = [];
  let error = '';
  for (let k = 0; k < todo.length && results.length < maxN && Date.now() - t0 < 20000; k++) {
    const i = todo[k], r = rows[i];
    const cc = hrgCountry_(r[c['country']]);
    const q = p27GeoQuery_(r[c['location']]) + (cc ? ', ' + cc.name : '');
    let lat = '', lng = '', geo = 'not found';
    try {
      const gc = Maps.newGeocoder();
      if (cc) gc.setRegion(cc.code.toLowerCase());
      const resp = gc.geocode(q);
      if (resp && resp.status === 'OK' && resp.results && resp.results.length) {
        const loc = resp.results[0].geometry.location;
        lat = Math.round(loc.lat * 1e6) / 1e6; lng = Math.round(loc.lng * 1e6) / 1e6; geo = 'google';
      } else if (resp && resp.status && resp.status !== 'ZERO_RESULTS') {
        error = 'geocoder: ' + resp.status;
        break;
      }
    } catch (e) {
      error = String(e && e.message || e);
      break;
    }
    if (c['lng'] === c['lat'] + 1 && c['geo'] === c['lat'] + 2) {
      T.sheet.getRange(i + 2, c['lat'] + 1, 1, 3).setValues([[lat, lng, geo]]);
    } else {
      T.sheet.getRange(i + 2, c['lat'] + 1).setValue(lat);
      T.sheet.getRange(i + 2, c['lng'] + 1).setValue(lng);
      T.sheet.getRange(i + 2, c['geo'] + 1).setValue(geo);
    }
    results.push({ key: p27Str_(r[c['key']]), q: q, lat: lat === '' ? null : lat, lng: lng === '' ? null : lng, geo: geo });
  }
  if (error) Logger.log('[Plano 2027] geocode parou: ' + error);
  return { success: !error || results.length > 0, version: P27_V_, done: results.length,
           remaining: Math.max(0, todo.length - results.length), results: results, error: error };
}

/** POST savePlan2027Geo — posição corrigida na mão. data: { key, lat, lng } (lat null = limpar). */
function savePlan2027Geo_(data) {
  const key = p27Str_(data.key);
  const lat = data.lat == null ? null : p27Num_(data.lat), lng = data.lng == null ? null : p27Num_(data.lng);
  if (!key) return { success: false, version: P27_V_, error: 'key obrigatória' };
  if (lat !== null && (lng === null || Math.abs(lat) > 90 || Math.abs(lng) > 180)) return { success: false, version: P27_V_, error: 'coordenada inválida' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = plan2027Ss_(false);
    const T = p27Sheet_(ss, PLAN2027.scopeSheet, P27_SCOPE_HEADERS_), c = T.col;
    const rows = p27Rows_(T);
    for (let i = 0; i < rows.length; i++) {
      if (p27Str_(rows[i][c['key']]) !== key) continue;
      T.sheet.getRange(i + 2, c['lat'] + 1).setValue(lat === null ? '' : Math.round(lat * 1e6) / 1e6);
      T.sheet.getRange(i + 2, c['lng'] + 1).setValue(lng === null ? '' : Math.round(lng * 1e6) / 1e6);
      T.sheet.getRange(i + 2, c['geo'] + 1).setValue(lat === null ? '' : 'manual');
      return { success: true, version: P27_V_ };
    }
    return { success: false, version: P27_V_, error: 'local não encontrado: ' + key };
  } finally { lock.releaseLock(); }
}

/**
 * POST savePlan2027Decision — upsert por motorista.
 * data: { items:[{ key, name, country, decision, target, note }], by }  (ou um item solto no data)
 * decision: keep | release | relocate | undecided | '' (vazio = volta pra "a decidir").
 */
function savePlan2027Decision_(data) {
  const items = Array.isArray(data.items) ? data.items : [data];
  if (!items.length || items.length > 1000) return { success: false, version: P27_V_, error: 'itens inválidos' };
  for (let k = 0; k < items.length; k++) {
    const it = items[k] || {};
    if (!p27Str_(it.key) || p27Str_(it.key).length > 200) return { success: false, version: P27_V_, error: 'key inválida' };
    if (p27Str_(it.decision) && !P27_DECISIONS_[p27Str_(it.decision)]) return { success: false, version: P27_V_, error: 'decisão inválida: ' + it.decision };
  }
  const by = p27Text_(data.by, 80);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = plan2027Ss_(true);
    const D = p27Sheet_(ss, PLAN2027.decisionsSheet, P27_DECISION_HEADERS_), c = D.col;
    const rows = p27Rows_(D);
    const at = {};
    rows.forEach(function (r, i) { const k = p27Str_(r[c['driver key']]).toLowerCase(); if (k) at[k] = i; });
    const now = new Date();
    items.forEach(function (it) {
      const key = p27Str_(it.key).toLowerCase();
      const row = p27Row_(D, {
        'Driver Key': hrgCell_(key), 'Driver Name': p27Text_(it.name, 120), 'Country': p27Text_(it.country, 60),
        'Decision': p27Str_(it.decision), 'Target Location': p27Text_(it.target, 200), 'Note': p27Text_(it.note, 1000),
        'Updated At': now, 'Updated By': by,
      });
      if (at[key] != null) rows[at[key]] = row;
      else { at[key] = rows.length; rows.push(row); }
    });
    // poucas mudanças → reescreve só as linhas tocadas; lote grande → corpo inteiro
    if (items.length <= 20) {
      items.forEach(function (it) {
        const i = at[p27Str_(it.key).toLowerCase()];
        hrgEnsureRows_(D.sheet, i + 2);
        D.sheet.getRange(i + 2, 1, 1, D.headers.length).setValues([rows[i]]);
      });
    } else {
      p27WriteBody_(D, rows);
    }
    return { success: true, version: P27_V_, at: now.toISOString(), saved: items.length };
  } finally { lock.releaseLock(); }
}

/** POST savePlan2027Map — data: { region, label, filename, geojson (texto), features, by, from?, to? (meses 1–12; sem = ano todo) }. */
function savePlan2027Map_(data) {
  const region = p27Str_(data.region).toUpperCase();
  if (!HRG_REGIONS_[region]) return { success: false, version: P27_V_, error: 'região inválida' };
  const per = p27MapPeriod_(data);
  if (per.error) return { success: false, version: P27_V_, error: per.error };
  const gj = String(data.geojson || '');
  if (!gj) return { success: false, version: P27_V_, error: 'geojson vazio' };
  try { JSON.parse(gj); } catch (e) { return { success: false, version: P27_V_, error: 'geojson inválido' }; }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = plan2027Ss_(true);
    const stamp = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyy-MM-dd_HH-mm-ss');
    const name = region + '_' + p27Str_(data.label || data.filename || 'mapa').replace(/[^a-z0-9]+/gi, '_').slice(0, 60) + '_' + stamp + '.geojson';
    const file = p27Folder_().createFile(Utilities.newBlob(gj, 'application/json', name));
    const M = p27Sheet_(ss, PLAN2027.mapsSheet, P27_MAP_HEADERS_);
    M.sheet.appendRow(p27Row_(M, {
      'Uploaded At': new Date(), 'Region': region, 'Label': p27Text_(data.label || data.filename, 120),
      'Filename': p27Text_(data.filename, 200), 'File Id': file.getId(), 'Features': p27Num_(data.features) || '',
      'Uploaded By': p27Text_(data.by, 80), 'Month From': per.from || '', 'Month To': per.to || '',
    }));
    return { success: true, version: P27_V_, fileId: file.getId(), from: per.from, to: per.to };
  } finally { lock.releaseLock(); }
}

/** Só serve arquivo que está na aba Mapas (o endpoint é aberto: não vira leitor de Drive). */
function p27MapRow_(fileId) {
  const id = p27Str_(fileId);
  if (!id) return null;
  const ss = plan2027Ss_(false);
  const M = p27Sheet_(ss, PLAN2027.mapsSheet, P27_MAP_HEADERS_);
  const rows = p27Rows_(M);
  for (let i = 0; i < rows.length; i++) if (p27Str_(rows[i][M.col['file id']]) === id) return { t: M, i: i };
  return null;
}

/** Mês 1–12 (aceita número, "3", "03", "Mar", "março"…) ou null. */
function p27MapMonth_(v) {
  if (v === '' || v == null) return null;
  const n = Number(v);
  if (isFinite(n) && n === Math.floor(n)) return n >= 1 && n <= 12 ? n : null;
  const k = normCountry_(v).slice(0, 3);
  const names = { jan: 1, fev: 2, feb: 2, mar: 3, abr: 4, apr: 4, mai: 5, may: 5, jun: 6, jul: 7, ago: 8, aug: 8, set: 9, sep: 9, out: 10, oct: 10, nov: 11, dez: 12, dec: 12, dic: 12, ene: 1 };
  return names[k] || null;
}
/** { from, to } dos dados do POST (os dois vazios = ano todo → null/null) ou { error }. */
function p27MapPeriod_(data) {
  const emptyF = data.from === '' || data.from == null, emptyT = data.to === '' || data.to == null;
  if (emptyF && emptyT) return { from: null, to: null };
  const f = p27MapMonth_(emptyF ? data.to : data.from), t = p27MapMonth_(emptyT ? data.from : data.to);
  if (!f || !t) return { error: 'mês inválido (use 1–12)' };
  if (f > t) return { error: 'período inválido: o mês inicial vem depois do final' };
  if (f === 1 && t === 12) return { from: null, to: null };   // ano inteiro = igual aos mapas antigos
  return { from: f, to: t };
}
/** POST updatePlan2027Map — data: { fileId, from?, to?, label? }: troca o período (e/ou o nome) de um mapa já salvo. */
function updatePlan2027Map_(data) {
  const per = p27MapPeriod_(data);
  if (per.error) return { success: false, version: P27_V_, error: per.error };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const hit = p27MapRow_(data.fileId);
    if (!hit) return { success: false, version: P27_V_, error: 'mapa não encontrado' };
    const c = hit.t.col, row = hit.i + 2;
    hit.t.sheet.getRange(row, c['month from'] + 1).setValue(per.from || '');
    hit.t.sheet.getRange(row, c['month to'] + 1).setValue(per.to || '');
    if (data.label != null && p27Str_(data.label)) hit.t.sheet.getRange(row, c['label'] + 1).setValue(p27Text_(data.label, 120));
    return { success: true, version: P27_V_, fileId: p27Str_(data.fileId), from: per.from, to: per.to };
  } finally { lock.releaseLock(); }
}

/** POST getPlan2027Map — data: { fileId } → { geojson (texto) }. */
function getPlan2027Map_(data) {
  const hit = p27MapRow_(data.fileId);
  if (!hit) return { success: false, version: P27_V_, error: 'mapa não encontrado' };
  return { success: true, version: P27_V_, geojson: DriveApp.getFileById(p27Str_(data.fileId)).getBlob().getDataAsString() };
}

/** POST deletePlan2027Map — tira da aba e manda o arquivo pra lixeira do Drive. */
function deletePlan2027Map_(data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const hit = p27MapRow_(data.fileId);
    if (!hit) return { success: false, version: P27_V_, error: 'mapa não encontrado' };
    hit.t.sheet.deleteRow(hit.i + 2);
    try { DriveApp.getFileById(p27Str_(data.fileId)).setTrashed(true); } catch (e) { Logger.log('[Plano 2027] lixeira: ' + e); }
    return { success: true, version: P27_V_ };
  } finally { lock.releaseLock(); }
}

// ---------- áreas do My Maps assignadas (só no Plano 2027) ----------
// Na aba Mapa da página dá pra clicar nas áreas (polígonos) do My Maps e "ASSIGNAR ÁREA PARA:" um
// motorista ativo, um inativo recomendado (chamar de volta) ou um nome digitado. Fica na aba
// "Áreas Assignadas" da planilha do plano — NUNCA na "Scope Assignments" da Mastersheet (essa é do
// country_scopes/ops-map). 1 linha por área; reassignar = troca a pessoa na mesma linha.

/** Linhas da aba Áreas Assignadas → [{ key, name, folder, fileId, mapLabel, region, lat, lng, location, assignee, assigneeKey, kind, at, by }]. */
function p27Assignments_(ss) {
  const A = p27Sheet_(ss, PLAN2027.assignSheet, P27_ASSIGN_HEADERS_), c = A.col;
  const out = [];
  p27Rows_(A).forEach(function (r) {
    const key = p27Str_(r[c['area key']]);
    if (!key) return;
    out.push({
      key: key, name: p27Str_(r[c['area name']]), folder: p27Str_(r[c['folder']]),
      fileId: p27Str_(r[c['map file id']]), mapLabel: p27Str_(r[c['map label']]), region: p27Str_(r[c['region']]).toUpperCase(),
      lat: p27Num_(r[c['lat']]), lng: p27Num_(r[c['lng']]), location: p27Str_(r[c['location']]),
      assignee: p27Str_(r[c['assignee']]), assigneeKey: p27Str_(r[c['assignee key']]), kind: p27Str_(r[c['kind']]) || 'other',
      at: p27Iso_(r[c['assigned at']]), by: p27Str_(r[c['assigned by']]),
    });
  });
  return out;
}

/**
 * POST assignPlan2027Area — data: { items:[{ key, name, folder, fileId, mapLabel, region, lat, lng, location }],
 *   assignee (nome), assigneeKey (chave/e-mail do motorista; vazio = nome digitado), kind: active|recall|other, by }.
 * Upsert pela chave da área: área já assignada troca de pessoa.
 */
function assignPlan2027Area_(data) {
  const items = Array.isArray(data.items) ? data.items : [];
  if (!items.length || items.length > 500) return { success: false, version: P27_V_, error: 'áreas inválidas (1–500 por vez)' };
  const who = p27Str_(data.assignee).replace(/\s+/g, ' ');
  if (!who || who.length > 120) return { success: false, version: P27_V_, error: 'nome de quem fica com a área é obrigatório (até 120 letras)' };
  const kind = p27Str_(data.kind) || 'other';
  if (!P27_ASSIGN_KINDS_[kind]) return { success: false, version: P27_V_, error: 'tipo inválido: ' + kind };
  for (let k = 0; k < items.length; k++) {
    const key = p27Str_(items[k] && items[k].key);
    if (!key || key.length > 200) return { success: false, version: P27_V_, error: 'chave de área inválida' };
  }
  const by = p27Text_(data.by, 80);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = plan2027Ss_(true);
    const A = p27Sheet_(ss, PLAN2027.assignSheet, P27_ASSIGN_HEADERS_), c = A.col;
    const rows = p27Rows_(A);
    const at = {};
    rows.forEach(function (r, i) { const k = p27Str_(r[c['area key']]); if (k && at[k] == null) at[k] = i; });
    const now = new Date(), touched = [];
    items.forEach(function (it) {
      const key = p27Str_(it.key);
      const lat = p27Num_(it.lat), lng = p27Num_(it.lng);
      const geo = lat !== null && lng !== null && Math.abs(lat) <= 90 && Math.abs(lng) <= 180;
      const row = p27Row_(A, {
        'Area Key': hrgCell_(key), 'Area Name': p27Text_(it.name, 160), 'Folder': p27Text_(it.folder, 120),
        'Map File Id': p27Text_(it.fileId, 120), 'Map Label': p27Text_(it.mapLabel, 120), 'Region': p27Text_(p27Str_(it.region).toUpperCase(), 10),
        'Lat': geo ? Math.round(lat * 1e5) / 1e5 : '', 'Lng': geo ? Math.round(lng * 1e5) / 1e5 : '', 'Location': p27Text_(it.location, 200),
        'Assignee': p27Text_(who, 120), 'Assignee Key': p27Text_(data.assigneeKey, 200), 'Kind': kind,
        'Assigned At': now, 'Assigned By': by,
      });
      if (at[key] != null) rows[at[key]] = row;
      else { at[key] = rows.length; rows.push(row); }
      if (touched.indexOf(at[key]) < 0) touched.push(at[key]);
    });
    // poucas áreas → só as linhas tocadas; lote grande → corpo inteiro (igual às decisões)
    if (touched.length <= 20) {
      touched.forEach(function (i) {
        hrgEnsureRows_(A.sheet, i + 2);
        A.sheet.getRange(i + 2, 1, 1, A.headers.length).setValues([rows[i]]);
      });
    } else {
      p27WriteBody_(A, rows);
    }
    return { success: true, version: P27_V_, at: now.toISOString(), saved: touched.length };
  } finally { lock.releaseLock(); }
}

/** POST unassignPlan2027Area — data: { keys:[chave da área] }: apaga a linha. Chave que não está na aba = ignora. */
function unassignPlan2027Area_(data) {
  const keys = (Array.isArray(data.keys) ? data.keys : [data.key]).map(p27Str_).filter(Boolean);
  if (!keys.length || keys.length > 500) return { success: false, version: P27_V_, error: 'chaves inválidas (1–500 por vez)' };
  const want = {};
  keys.forEach(function (k) { want[k] = true; });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    let ss;
    try { ss = plan2027Ss_(false); } catch (e) {
      if (e.code === 'notConfigured') return { success: true, version: P27_V_, removed: 0 };   // sem planilha = nada assignado
      throw e;
    }
    const A = p27Sheet_(ss, PLAN2027.assignSheet, P27_ASSIGN_HEADERS_), c = A.col;
    const rows = p27Rows_(A), keep = [], del = [];
    rows.forEach(function (r, i) { if (want[p27Str_(r[c['area key']])]) del.push(i + 2); else keep.push(r); });
    if (!del.length) return { success: true, version: P27_V_, removed: 0 };
    // poucas → deleteRow de baixo pra cima; muitas (ou apagaria toda linha não congelada) → reescreve o corpo
    if (del.length <= 20 && A.sheet.getMaxRows() - 1 > del.length) {
      del.reverse().forEach(function (n) { A.sheet.deleteRow(n); });
    } else {
      p27WriteBody_(A, keep);
    }
    return { success: true, version: P27_V_, removed: del.length };
  } finally { lock.releaseLock(); }
}

/**
 * Rodar UMA vez no editor depois do deploy da v5.94: cria a planilha + pasta dos mapas e
 * testa o geocoder (se o Google pedir autorização nova, é aqui que aparece).
 */
function setupPlan2027() {
  const ss = plan2027Ss_(true);
  [[PLAN2027.scopeSheet, P27_SCOPE_HEADERS_], [PLAN2027.slotsSheet, P27_SLOT_HEADERS_],
   [PLAN2027.decisionsSheet, P27_DECISION_HEADERS_], [PLAN2027.mapsSheet, P27_MAP_HEADERS_],
   [PLAN2027.importsSheet, P27_IMPORT_HEADERS_], [PLAN2027.assignSheet, P27_ASSIGN_HEADERS_]].forEach(function (p) { p27Sheet_(ss, p[0], p[1]); });
  const f = p27Folder_();
  try {
    const r = Maps.newGeocoder().setRegion('us').geocode('Huntsville, Alabama, United States');
    Logger.log('[Plano 2027] geocoder ok: ' + r.status + ' ' + JSON.stringify(r.results && r.results[0] && r.results[0].geometry.location));
  } catch (e) {
    Logger.log('[Plano 2027] ⚠ geocoder falhou: ' + e);
  }
  Logger.log('[Plano 2027] planilha: ' + ss.getUrl());
  Logger.log('[Plano 2027] pasta dos mapas: ' + f.getUrl());
  return ss.getUrl();
}

// ================================================================
// v5.95: HR Global ← motoristas dos EUA ("Drivers Master Sheet") + coordenada de casa.
// ----------------------------------------------------------------
// ▶ importHrGlobalUsMaster() no editor (rodar de novo é seguro). Mesma regra da cópia da
//   HR da Mastersheet: quem já está em Todos (mesmo e-mail, ou nome+país) só ganha célula
//   VAZIA preenchida — nunca sobrescreve o que o motorista mandou pelo formulário; quem
//   não está entra com Source "NA Master Sheet".
//   A planilha-fonte é uma cópia (Drive da conta dona do script) do arquivo que a equipe
//   dos EUA mantém. Ela também tem SSN e dados bancários em OUTRAS abas: aqui só se lê a
//   aba Drivers Master Sheet e só as colunas listadas em hrgImportUsMaster_ (lista
//   fechada de propósito). SSN/conta/routing NUNCA entram na HR Global (decisão do
//   Lucas, 2026-11-29); CNH e nascimento entram.
// ▶ geocodeHrGlobalHomes() preenche Home Lat/Lng (precisão de cidade/ZIP, via Maps) de
//   quem não tem — é o que põe o motorista no mapa do Plano 2027. O formulário também
//   já geocodifica cada envio novo (saveGlobalDriver_, não-fatal).
// ================================================================
const HRG_US_MASTER_ = {
  id: '1pw61uRpMYnqfyKRHa20u_XMnNVOBH4oh74unWJbuSP4',   // "Cópia de o bank info" (privada)
  tab: 'Drivers Master Sheet',
  source: 'NA Master Sheet',
};

/** Data dos EUA: Date | serial | 'MM/DD/YYYY' | 'MM-DD-YYYY' | 'yyyy-mm-dd' → 'yyyy-MM-dd'. */
function hrgUsDate_(v, tz) {
  if (v instanceof Date) return hrgDate_(v, tz);
  if (typeof v === 'number' && v > 20000 && v < 80000) {
    const d = new Date(Math.round((v - 25569) * 86400000));
    return d.getUTCFullYear() + '-' + hrgPad2_(d.getUTCMonth() + 1) + '-' + hrgPad2_(d.getUTCDate());
  }
  const s = String(v == null ? '' : v).trim();
  const m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
  if (m) return m[3] + '-' + hrgPad2_(m[1]) + '-' + hrgPad2_(m[2]);
  return hrgDate_(s, tz);
}

/** "Cidade, UF Zip, País" de uma linha de Todos (sem rua: precisão de cidade basta pro mapa). */
function hrgHomeQuery_(r, col) {
  const g = function (h) { const k = col[hrgKey_(h)]; return k == null ? '' : String(r[k] == null ? '' : r[k]).replace(/^'/, '').trim(); };
  const c = hrgCountry_(g('Country Code')) || hrgCountry_(g('Country'));
  let zip = g('Zip Code').replace(/\.0$/, '');
  if (c && c.code === 'US' && /^\d{3,4}$/.test(zip)) zip = ('00000' + zip).slice(-5);
  const city = g('City'), state = g('State / Province');
  if (!city && !zip) return null;
  const q = [city, [state, zip].filter(String).join(' '), c ? c.name : g('Country')].filter(String).join(', ');
  return { q: q, cc: c ? c.code : '' };
}
function hrgGeocode_(q, cc) {
  const geo = Maps.newGeocoder();
  if (cc) geo.setRegion(cc.toLowerCase());
  const res = geo.geocode(q);
  if (!res || res.status !== 'OK' || !res.results || !res.results.length) return null;
  const l = res.results[0].geometry.location;
  return { lat: Math.round(l.lat * 1e5) / 1e5, lng: Math.round(l.lng * 1e5) / 1e5 };
}
/** Geocodifica UMA linha de Todos se Home Lat/Lng estiverem vazios (force = recalcula mesmo com coordenada). true = gravou. */
function hrgGeocodeRowIfMissing_(sheet, col, rowNum, force) {
  const kLat = col[hrgKey_('Home Lat')], kLng = col[hrgKey_('Home Lng')];
  if (kLat == null || kLng == null) return false;
  const r = sheet.getRange(rowNum, 1, 1, sheet.getLastColumn()).getValues()[0];
  if (!force && (String(r[kLat]).trim() !== '' || String(r[kLng]).trim() !== '')) return false;
  const q = hrgHomeQuery_(r, col);
  if (!q) return false;
  const p = hrgGeocode_(q.q, q.cc);
  if (!p) return false;
  sheet.getRange(rowNum, kLat + 1).setValue(p.lat);
  sheet.getRange(rowNum, kLng + 1).setValue(p.lng);
  return true;
}

/**
 * Preenche Home Lat/Lng de quem não tem (pula Inactive, a não ser com opts.includeInactive — v5.97).
 * opts: { regions:['NA'], includeInactive, max, budgetMs }.
 * Retorna { done, notFound, remaining, errors }. Não loga endereço (só nº da linha).
 */
function hrgGeocodeHomes_(ss, opts) {
  opts = opts || {};
  const t0 = Date.now(), budget = opts.budgetMs || 240000, max = opts.max || 500;
  const all = hrgEnsureAll_(ss);
  const sheet = all.sheet, col = hrgColMap_(all.headers);
  const kLat = col[hrgKey_('Home Lat')], kLng = col[hrgKey_('Home Lng')], kSit = col['situation'], kReg = col['region'];
  const res = { done: 0, notFound: 0, remaining: 0, errors: 0 };
  const last = sheet.getLastRow();
  if (last < 2 || kLat == null || kLng == null) return res;
  const rows = sheet.getRange(2, 1, last - 1, all.headers.length).getValues();
  const nf = [];
  const memo = {};   // v5.98: mesma consulta (cidade repetida) geocodifica 1 vez só
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    if (String(r[kLat]).trim() !== '' || String(r[kLng]).trim() !== '') continue;
    if (!opts.includeInactive && kSit != null && /inactiv|inativ/i.test(String(r[kSit] || ''))) continue;
    if (opts.regions && opts.regions.indexOf(String(r[kReg] || '').trim()) < 0) continue;
    const q = hrgHomeQuery_(r, col);
    if (!q) continue;
    if (res.done + res.notFound >= max || Date.now() - t0 > budget) { res.remaining++; continue; }
    let p = null;
    if (Object.prototype.hasOwnProperty.call(memo, q.q)) p = memo[q.q];
    else {
      try { p = hrgGeocode_(q.q, q.cc); } catch (e) { res.errors++; res.remaining++; Logger.log('[HR Global] geocode linha ' + (i + 2) + ' falhou: ' + e); continue; }
      memo[q.q] = p;
    }
    if (!p) { res.notFound++; nf.push(i + 2); continue; }
    sheet.getRange(i + 2, kLat + 1).setValue(p.lat);
    sheet.getRange(i + 2, kLng + 1).setValue(p.lng);
    res.done++;
  }
  if (nf.length) Logger.log('[HR Global] casa não encontrada nas linhas: ' + nf.join(', '));
  Logger.log('[HR Global] geocode casas: ' + JSON.stringify(res));
  return res;
}

/** Lê a Drivers Master Sheet (EUA) e mescla em Todos. Retorna { added, filled, same, skipped, inactive }. */
function hrgImportUsMaster_(ss) {
  const srcSs = SpreadsheetApp.openById(HRG_US_MASTER_.id);
  const src = srcSs.getSheetByName(HRG_US_MASTER_.tab);
  if (!src || src.getLastRow() < 2) throw new Error('aba "' + HRG_US_MASTER_.tab + '" não encontrada ou vazia na planilha dos EUA');
  const srcTz = srcSs.getSpreadsheetTimeZone();
  const nRows = src.getLastRow(), nCols = src.getLastColumn();
  const vals = src.getRange(1, 1, nRows, nCols).getValues();
  const sh = vals[0].map(function (h) { return String(h == null ? '' : h).replace(/\s+/g, ' ').trim().toLowerCase(); });
  const fr = function () { for (let a = 0; a < arguments.length; a++) { for (let j = 0; j < sh.length; j++) if (arguments[a].test(sh[j])) return j; } return -1; };
  // Lista FECHADA de colunas (SSN / banco / routing ficam de fora sempre)
  const S = {
    name: fr(/^driver full name$/, /^dl full legal name$/), corp: fr(/^official email/), pers: fr(/^personal email/),
    phone: fr(/^phone number$/), home: fr(/^home location$/), addr: fr(/^home address$/), zip: fr(/^license zip/),
    dob: fr(/^date of birth$/), dl: fr(/^license number$/), dlExp: fr(/^dl expiration/), dlState: fr(/^license state$/),
    emerg: fr(/^emergency contact/), pay: fr(/^pay$/), join: fr(/^joining date$/), off: fr(/^offboarded\s*\/\s*resigned$/),
    offDate: fr(/^date offboarded$/), link: fr(/^file link$/), project: fr(/^project$/), role: fr(/^primary \/ secondary/),
    vid: fr(/^vid\s*-\s*\d+$/, /^vid$/), mapping: fr(/^mapping location$/),
  };
  if (S.name < 0) throw new Error('coluna "Driver full name" não encontrada na planilha dos EUA');
  let links = null;
  if (S.link >= 0) {
    links = src.getRange(1, S.link + 1, nRows, 1).getRichTextValues().map(function (r) { return hrgRichUrl_(r[0]) || ''; });
  }
  const us = hrgCountry_('US');
  const items = [];
  let skipped = 0, inactive = 0;
  for (let r = 1; r < vals.length; r++) {
    const row = vals[r];
    const s = function (j) { return j < 0 ? '' : String(row[j] == null ? '' : row[j]).replace(/\r\n?/g, '\n').trim(); };
    const name = s(S.name).replace(/\s+/g, ' ');
    const corp = s(S.corp).toLowerCase(), pers = s(S.pers).toLowerCase();
    if (!name && !corp && !pers) { skipped++; continue; }
    let city = s(S.home), state = '';
    const m = city.match(/^(.*?),\s*([A-Za-z][A-Za-z .]*)$/);
    if (m) { city = m[1].trim(); state = m[2].trim(); }
    let zip = s(S.zip).replace(/\.0$/, '');
    if (/^\d{3,4}$/.test(zip)) zip = ('00000' + zip).slice(-5);
    const pm = s(S.pay).match(/\$?\s*(\d+(?:\.\d+)?)\s*(?:\/\s*h|per\s*h|$)/i);
    const isOff = s(S.off) !== '';
    if (isOff) inactive++;
    const notes = [HRG_US_MASTER_.source, s(S.project), s(S.role).replace(/\s+/g, ' '),
                   s(S.vid) ? 'VID ' + s(S.vid) : '', s(S.mapping) ? 'mapping ' + s(S.mapping) : '',
                   s(S.dlState) ? 'DL ' + s(S.dlState) : ''].filter(String).join(' · ');
    const joined = S.join >= 0 ? hrgUsDate_(row[S.join], srcTz) : '';
    items.push({ url: links ? links[r] : '', v: {
      'Driver Full Name': name, 'Region': us.region, 'Country': us.name, 'Country Code': us.code,
      'Situation': isOff ? 'Inactive' : 'Active', 'Type': 'Driver', 'Program': HR_GLOBAL.program,
      'Corporate E-mail': corp, 'Personal E-mail': pers, 'Phone Number': s(S.phone),
      'State / Province': state, 'City': city, 'Zip Code': zip, 'Full Adress': s(S.addr),
      'Date of Birth': S.dob >= 0 ? hrgUsDate_(row[S.dob], srcTz) : '',
      'Driver License Number': s(S.dl).replace(/\s*\n\s*/g, ' '),
      'Driver License Expiry': S.dlExp >= 0 ? hrgUsDate_(row[S.dlExp], srcTz) : '',
      'Emergency Contact': s(S.emerg), 'Preferred Language': 'en', 'Driver Notes': notes,
      'Per Hour Salary (USD)': pm ? Number(pm[1]) : '',
      'First Joining Date': joined, 'Joining Date/Renovation Date': joined,
      'End Date': S.offDate >= 0 ? hrgUsDate_(row[S.offDate], srcTz) : '',
      'FILE LINK': s(S.link),
    } });
  }
  const res = hrgMergeUsRows_(ss, items, HRG_US_MASTER_.source, {});
  res.skipped = skipped; res.inactive = inactive;
  Logger.log('[HR Global] EUA (' + HRG_US_MASTER_.tab + '): ' + JSON.stringify(res));
  return res;
}

/**
 * Mescla pessoas dos EUA (já no formato de Todos: { v: {cabeçalho: valor}, url }) na aba Todos.
 * Acha a pessoa por e-mail → nome+país → nome+nascimento (v5.96); se já existe, só COMPLETA célula vazia.
 * opts.keepCols: cabeçalhos que nunca são completados em quem já existe (ex.: 'Situation' da lista de
 * ex-motoristas não pode marcar como Inactive quem voltou e respondeu o formulário). Retorna { added, filled, same }.
 */
function hrgMergeUsRows_(ss, items, source, opts) {
  opts = opts || {};
  const all = hrgEnsureAll_(ss);
  const sheet = all.sheet, H = all.headers, nC = H.length, col = hrgColMap_(H);
  const tz = ss.getSpreadsheetTimeZone();
  const nowTxt = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');
  const last = sheet.getLastRow();
  const data = last > 1 ? sheet.getRange(2, 1, last - 1, nC).getValues() : [];
  const idx = hrgIndex_(data, col);
  const kLink = col[hrgKey_('FILE LINK')], kSrc = col['source'], kUpd = col[hrgKey_('Last Updated')];
  const keep = {};
  (opts.keepCols || []).forEach(function (h) { const k = col[hrgKey_(h)]; if (k != null) keep[k] = true; });
  // v5.98: overwriteCols = a fonte manda (ex.: Situation/VID da planilha dos EUA); clearCols = apaga se tiver valor
  const over = [], clr = [];
  (opts.overwriteCols || []).forEach(function (h) { const k = col[hrgKey_(h)]; if (k != null) over.push(k); });
  (opts.clearCols || []).forEach(function (h) { const k = col[hrgKey_(h)]; if (k != null) clr.push(k); });

  const newRows = [], newLinks = [], fills = [], linkFills = [];
  const fixedRows = {};   // v5.99: linhas (nº na aba) com endereço corrigido por it.fix
  let same = 0;
  items.forEach(function (it) {
    const v = it.v, url = it.url || '';
    const name = String(v['Driver Full Name'] || ''), country = String(v['Country'] || '');
    const corp = String(v['Corporate E-mail'] || ''), pers = String(v['Personal E-mail'] || '');
    const out = new Array(nC).fill('');
    Object.keys(v).forEach(function (h) { const k = col[hrgKey_(h)]; if (k != null && v[h] !== '' && v[h] != null) out[k] = hrgCell_(v[h]); });

    let hit = null;
    [corp, pers].forEach(function (e) { if (hit == null && e && idx.byEmail[e] != null) hit = idx.byEmail[e]; });
    if (hit == null && name) { const key = hrgPersonKey_(name, country, true); if (key && idx.byName[key] != null) hit = idx.byName[key]; }   // v5.99: nome sem acento/caixa/espaço extra
    // v5.96: quem já respondeu o formulário com outro e-mail/nome do meio → nome + nascimento (não duplica ao rodar de novo)
    if (hit == null && name) hit = hrgFindPerson_(data, col, { name: name, country: country, dob: v['Date of Birth'] }, tz);

    if (hit == null) {
      out[kSrc] = source;
      out[kUpd] = hrgCell_(nowTxt);
      newRows.push(out);
      newLinks.push(url);
      hrgIndexAdd_(idx.byEmail, idx.byName, out, -newRows.length, idx.iCorp, idx.iPers, idx.iName, idx.iCountry);
    } else if (hit < 0) {
      const tgt = newRows[-hit - 1];
      for (let k = 0; k < nC; k++) if (tgt[k] === '' && out[k] !== '') tgt[k] = out[k];
      if (!newLinks[-hit - 1] && url) newLinks[-hit - 1] = url;
    } else {
      const cur = data[hit];
      let changed = false;
      const plain = function (x) { return String(x == null ? '' : x).replace(/^'/, '').trim(); };
      // overwriteIf(source atual) → false = essa ficha não é da fonte (ex.: veio do formulário): só completa vazio
      if (!opts.overwriteIf || opts.overwriteIf(String(cur[kSrc] == null ? '' : cur[kSrc]))) over.forEach(function (k) {
        if (out[k] !== '' && plain(cur[k]) !== plain(out[k])) { fills.push([hit + 2, k + 1, out[k]]); cur[k] = out[k]; changed = true; }
      });
      clr.forEach(function (k) {
        if (plain(cur[k]) !== '') { fills.push([hit + 2, k + 1, '']); cur[k] = ''; changed = true; }
      });
      // v5.99: it.fix = { cabeçalho: valor(es) que a importação ANTERIOR gravou da célula crua } → se a célula ainda tem
      // exatamente esse valor (ninguém editou, o formulário não mudou), troca pelo valor corrigido
      if (it.fix) Object.keys(it.fix).forEach(function (h) {
        const k = col[hrgKey_(h)];
        if (k == null || keep[k] || out[k] === '' || plain(cur[k]) === '') return;
        const was = [].concat(it.fix[h]).map(hrgFixKey_).filter(String);
        const now = hrgFixKey_(cur[k]);
        if (was.indexOf(now) < 0 || plain(cur[k]) === plain(out[k])) return;
        fills.push([hit + 2, k + 1, out[k]]); cur[k] = out[k]; changed = true; fixedRows[hit + 2] = true;
      });
      for (let k = 0; k < nC; k++) {
        if (k === kUpd || k === kSrc || k === kLink || keep[k]) continue;
        if ((cur[k] === '' || cur[k] == null) && out[k] !== '') { fills.push([hit + 2, k + 1, out[k]]); cur[k] = out[k]; changed = true; }
      }
      if (kLink != null && (cur[kLink] === '' || cur[kLink] == null) && out[kLink] !== '') {
        linkFills.push([hit + 2, String(out[kLink]).replace(/^'/, ''), url]); cur[kLink] = out[kLink]; changed = true;
      }
      if (changed) {
        const src0 = String(cur[kSrc] || '');
        if (src0.indexOf(source) < 0) fills.push([hit + 2, kSrc + 1, src0 ? src0 + ' + ' + source : source]);
        fills.push([hit + 2, kUpd + 1, hrgCell_(nowTxt)]);
      } else same++;
    }
  });

  const iN = col[hrgKey_('Driver Full Name')];
  const order = newRows.map(function (r, i) { return i; }).sort(function (a, b) { return String(newRows[a][iN]).localeCompare(String(newRows[b][iN])); });
  if (newRows.length) {
    const start = sheet.getLastRow() + 1;
    hrgEnsureRows_(sheet, start + newRows.length);
    sheet.getRange(start, 1, newRows.length, nC).setValues(order.map(function (i) { return newRows[i]; }));
    if (kLink != null && order.some(function (i) { return !!newLinks[i]; })) {
      sheet.getRange(start, kLink + 1, newRows.length, 1).setRichTextValues(order.map(function (i) {
        const text = String(newRows[i][kLink] || '').replace(/^'/, '');
        const b = SpreadsheetApp.newRichTextValue().setText(text || (newLinks[i] ? 'link' : ''));
        return [newLinks[i] ? b.setLinkUrl(newLinks[i]).build() : b.build()];
      }));
    }
  }
  fills.forEach(function (f) { sheet.getRange(f[0], f[1]).setValue(f[2]); });
  linkFills.forEach(function (f) {
    const b = SpreadsheetApp.newRichTextValue().setText(f[1] || 'link');
    sheet.getRange(f[0], kLink + 1, 1, 1).setRichTextValues([[f[2] ? b.setLinkUrl(f[2]).build() : b.build()]]);
  });
  const filledRows = {};
  fills.forEach(function (f) { filledRows[f[0]] = true; });
  linkFills.forEach(function (f) { filledRows[f[0]] = true; });
  return { added: newRows.length, filled: Object.keys(filledRows).length, same: same, fixed: Object.keys(fixedRows).map(Number) };
}

// v5.97: ex-motoristas dos EUA pro Plano 2027 ("Inativos" no mapa: vale chamar de volta?).
// Mesma planilha privada; a aba (hoje "Sheet95", turma de 2023, ninguém dela está na Drivers Master
// Sheet) não tem nome fixo e é achada pelo cabeçalho. Lista FECHADA de colunas: SSN, nº da carteira,
// bill code etc. NUNCA são lidos. Só "Driving Field Operator" (Ops Lead fica de fora). Entram como Inactive.
const HRG_US_ROSTER_ = { source: 'NA roster 2023', need: ['first name', 'last name', 'start date'] };

/** Lê a lista de ex-motoristas dos EUA e mescla em Todos como Inactive. Retorna { added, filled, same, skipped, tab }. */
function hrgImportUsRoster_(ss) {
  const srcSs = SpreadsheetApp.openById(HRG_US_MASTER_.id);
  const srcTz = srcSs.getSpreadsheetTimeZone();
  const nk = function (h) { return String(h == null ? '' : h).replace(/\s+/g, ' ').trim().toLowerCase(); };
  let src = null, sh = null;
  srcSs.getSheets().some(function (t) {
    if (t.getName() === HRG_US_MASTER_.tab || t.getLastRow() < 2 || t.getLastColumn() < 3) return false;
    const h = t.getRange(1, 1, 1, t.getLastColumn()).getValues()[0].map(nk);
    if (HRG_US_ROSTER_.need.every(function (n) { return h.indexOf(n) >= 0; })) { src = t; sh = h; return true; }
    return false;
  });
  if (!src) throw new Error('lista de ex-motoristas (cabeçalho FIRST NAME / LAST NAME / START DATE) não encontrada na planilha dos EUA');
  const fr = function (re) { for (let j = 0; j < sh.length; j++) if (re.test(sh[j])) return j; return -1; };
  const S = {
    first: fr(/^first name$/), middle: fr(/^middle name$/), last: fr(/^last name$/), suffix: fr(/^suffix$/),
    email: fr(/^email address$/), state: fr(/^license state$/), zip: fr(/^license zip( code)?$/),
    dob: fr(/^date of birth$/), job: fr(/^job title$/), start: fr(/^start date$/),
  };
  const vals = src.getRange(2, 1, src.getLastRow() - 1, src.getLastColumn()).getValues();
  const us = hrgCountry_('US');
  const items = [];
  let skipped = 0;
  vals.forEach(function (row) {
    const s = function (j) { return j < 0 ? '' : String(row[j] == null ? '' : row[j]).trim(); };
    const name = [s(S.first), s(S.middle), s(S.last), s(S.suffix)].filter(String).join(' ').replace(/\s+/g, ' ');
    const email = s(S.email).toLowerCase();
    if ((!name && !email) || (S.job >= 0 && s(S.job) && !/driv|field operator/i.test(s(S.job)))) { skipped++; return; }
    let zip = s(S.zip).replace(/\.0$/, '');
    if (/^\d{3,4}$/.test(zip)) zip = ('00000' + zip).slice(-5);
    const start = S.start >= 0 ? hrgUsDate_(row[S.start], srcTz) : '';
    items.push({ url: '', v: {
      'Driver Full Name': name, 'Region': us.region, 'Country': us.name, 'Country Code': us.code,
      'Situation': 'Inactive', 'Type': 'Driver', 'Program': HR_GLOBAL.program,
      'Corporate E-mail': email, 'State / Province': s(S.state), 'Zip Code': zip,
      'Date of Birth': S.dob >= 0 ? hrgUsDate_(row[S.dob], srcTz) : '', 'Preferred Language': 'en',
      'Driver Notes': [HRG_US_ROSTER_.source, s(S.job), s(S.state) ? 'DL ' + s(S.state) : ''].filter(String).join(' · '),
      'First Joining Date': start, 'Joining Date/Renovation Date': start,
    } });
  });
  const res = hrgMergeUsRows_(ss, items, HRG_US_ROSTER_.source, { keepCols: ['Situation'] });
  res.skipped = skipped; res.tab = src.getName();
  Logger.log('[HR Global] EUA ex-motoristas (' + src.getName() + '): ' + JSON.stringify(res));
  return res;
}

/** ▶ Rodar no editor: traz os motoristas dos EUA e geocodifica as casas sem coordenada. */
function importHrGlobalUsMaster() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = hrGlobalSs_(false);
    const r = hrgImportUsMaster_(ss);
    if (r.added) hrgRebuildViews_(ss);
    const g = hrgGeocodeHomes_(ss, {});
    const msg = '[HR Global] EUA: ' + r.added + ' novo(s), ' + r.filled + ' completado(s), ' + r.same + ' já iguais · casas geocodificadas: ' +
                g.done + (g.notFound ? ', ' + g.notFound + ' não achada(s)' : '') + (g.remaining ? ', faltam ' + g.remaining + ' (rode geocodeHrGlobalHomes())' : '');
    Logger.log(msg);
    return msg;
  } finally { lock.releaseLock(); }
}
/**
 * ▶ Rodar no editor (v5.97): traz os ex-motoristas dos EUA (lista de 2023 da planilha dos EUA) como
 * Inactive e geocodifica a casa deles pelo CEP/estado da carteira. É o que aparece no Plano 2027 em
 * "Inativos" (mapa) e "Só inativos" (Motoristas). Pode rodar de novo: não duplica, só completa vazio.
 */
function importHrGlobalUsRoster() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = hrGlobalSs_(false);
    const r = hrgImportUsRoster_(ss);
    if (r.added) hrgRebuildViews_(ss);
    const g = hrgGeocodeHomes_(ss, { regions: ['NA'], includeInactive: true });
    const msg = '[HR Global] EUA ex-motoristas (aba ' + r.tab + '): ' + r.added + ' novo(s), ' + r.filled + ' completado(s), ' + r.same +
                ' já iguais, ' + r.skipped + ' pulado(s) (Ops Lead/vazio) · casas geocodificadas: ' + g.done +
                (g.notFound ? ', ' + g.notFound + ' não achada(s)' : '') + (g.remaining ? ', faltam ' + g.remaining + ' (rode de novo)' : '');
    Logger.log(msg);
    return msg;
  } finally { lock.releaseLock(); }
}
/** ▶ Rodar no editor quando quiser: Home Lat/Lng de quem ainda não tem (todas as regiões, sem os Inactive). */
function geocodeHrGlobalHomes() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return hrgGeocodeHomes_(hrGlobalSs_(false), {}); } finally { lock.releaseLock(); }
}


// ================================================================
// v5.98: MASTERSHEET RH (LATAM + NA) — o RH que o portal lê
// ================================================================
// Pedido do Lucas (30/11/2026, teste com os motoristas dos EUA a partir de 01/12): cada planilha guarda
// as suas coisas, sem misturar. A Mastersheet continua só LATAM e a planilha dos EUA continua só dos EUA.
// A planilha nova "Mastersheet RH" (do Lucas) junta as duas e é dela que o portal lê os motoristas
// (app/login, check-in, dashboard, ops-map, perfil, cash, Ramp, timesheet…):
//   • aba RH  = LATAM (cópia da aba HR da Mastersheet, SÓ as colunas que o portal usa — levantamento
//               dos 13 leitores do Code udpt.gs) + os ATIVOS da América do Norte
//   • aba NA  = cópia automática da planilha dos EUA. Lista FECHADA de colunas: SSN, banco, routing e
//               nº da carteira NUNCA são lidos. Inativos entram só com o mínimo (nome, contato, cidade, saída).
//   • aba Log = cada sincronização
// Gatilho a cada 15 min (syncPortalHr): LATAM sempre; a planilha dos EUA ~1×/hora.
// Segurança: sem a planilha configurada, se ela não abrir ou se a cópia LATAM tiver > 3 h (gatilho parado),
// getHrValues_ usa a HR da Mastersheet ao vivo (+ os NA da cópia) — o portal nunca fica sem RH.
// Os registros do dia a dia (check-in, base, relatório semanal, cash…) continuam nas abas da Mastersheet.
// ▶ setupPortalHr() no editor, 1 vez: cria a planilha, sincroniza e instala o gatilho.
// ▶ importNaToHrGlobal() no editor: ativos + inativos NA na HR Global (ficha + Plano 2027 "chamar de volta").
// ▶ Fonte dos EUA: Script Property NA_SOURCE_SPREADSHEET_ID (padrão = cópia LIMPA de 30/11). Quando a conta
//   dona do script tiver acesso à planilha americana original, troque pelo id dela — a leitura é por cabeçalho.
const PORTAL_HR = {
  title: 'Mastersheet RH — LATAM + NA',
  propKey: 'PORTAL_HR_SPREADSHEET_ID',
  syncedKey: 'PORTAL_HR_SYNCED_AT',
  naSyncedKey: 'PORTAL_HR_NA_SYNCED_AT',
  hashKey: 'PORTAL_HR_HASH',
  naSourceKey: 'NA_SOURCE_SPREADSHEET_ID',
  naSourceDefault: '1ht5w951von7xUhRZEpgPh7uxXmKmI2IrFGKjiUw8qes',   // "NA Drivers — import portal (sem SSN-banco)", 30/11/2026
  hrTab: 'RH', naTab: 'NA', logTab: 'Log',
  vidHeader: 'Assigned VID',
  staleMs: 3 * 3600 * 1000,      // cópia LATAM mais velha que isso → LATAM ao vivo da Mastersheet
  naEveryMs: 50 * 60 * 1000,     // relê a planilha dos EUA no máx. 1×/50 min
  minLatamRows: 50,              // menos que isso = leitura suspeita da Mastersheet → não sobrescreve
  minNaActive: 5,                // menos que isso = leitura suspeita da planilha dos EUA → mantém a cópia
};
// Colunas da HR que o portal usa (v5.98). O resto da HR (documento, CNH, CNPJ, nascimento, contato de
// emergência, Payhawk…) NÃO é copiado. Os leitores acham a coluna pelo NOME, então a ordem não importa.
const PORTAL_HR_COLS_ = ['Driver Full Name', 'Country', 'Situation', 'Corporate E-mail', 'City', 'Zip Code', 'Full Adress',
  'Phone Number', 'Per Hour Salary (USD)', 'Joining Date/Renovation Date', 'First Joining Date',
  'Ramp Card Last 4', 'Virtual Ramp Card Last 4', 'Home Lat', 'Home Lng', 'Hire Date'];
const PORTAL_HR_EXTRA_ = [PORTAL_HR.vidHeader, 'Region', 'Source', 'Mapping Location', 'Project', 'Role'];

const NA_COUNTRY_KEYS_ = { 'united states': 1, 'united states of america': 1, 'usa': 1, 'us': 1, 'u.s.': 1, 'u.s.a.': 1,
  'estados unidos': 1, 'eua': 1, 'eeuu': 1, 'canada': 1 };
/** País da América do Norte (EUA/Canadá, com apelidos)? normCountry_ já tira acento ("Canadá"). */
function isNaCountry_(c) { return !!NA_COUNTRY_KEYS_[normCountry_(c)]; }
/** VID como texto limpo (número da planilha vem "18158" ou 18158 ou "18158.0"). */
function portalVid_(v) { return String(v == null ? '' : v).replace(/^'/, '').replace(/\.0$/, '').trim(); }
/**
 * Fuso aproximado nos EUA/Canadá pela coordenada (área do check-in): { tz, abbr }. Sem coordenada → ET.
 * Regras simples que acertam as cidades do projeto (TX inteiro CT menos El Paso, Arizona sem horário de
 * verão, Boise MT, panhandle da Flórida CT, Nashville CT / Indianápolis ET…). Só serve pra MOSTRAR hora.
 */
function naTimeZone_(country, lat, lng) {
  const num = function (v) { const n = typeof v === 'number' ? v : parseFloat(v); return isFinite(n) ? n : null; };
  const x = num(lng), y = num(lat);
  if (/canad/.test(normCountry_(country))) {
    if (x == null || x > -90) return { tz: 'America/Toronto', abbr: 'ET' };
    if (x > -102) return { tz: 'America/Winnipeg', abbr: 'CT' };
    if (x > -120) return { tz: 'America/Edmonton', abbr: 'MT' };
    return { tz: 'America/Vancouver', abbr: 'PT' };
  }
  if (x == null) return { tz: 'America/New_York', abbr: 'ET' };
  if (x < -140) return (y != null && y > 50) ? { tz: 'America/Anchorage', abbr: 'AKT' } : { tz: 'Pacific/Honolulu', abbr: 'HT' };
  if (y != null && y > 31 && y < 37 && x <= -109.05 && x >= -114.8) return { tz: 'America/Phoenix', abbr: 'MST' };   // Arizona
  if (y != null && y >= 42 && y < 49 && x > -117.2 && x <= -111) return { tz: 'America/Denver', abbr: 'MT' };       // Idaho sul (Boise)
  const etCt = (y != null && y < 35) ? -85.0 : -86.5;                    // sul: AL/panhandle FL são CT
  const ctMt = (y != null && y < 36.5 && x > -105) ? -105 : -101.5;       // Texas: só El Paso é MT
  if (x > etCt) return { tz: 'America/New_York', abbr: 'ET' };
  if (x > ctMt) return { tz: 'America/Chicago', abbr: 'CT' };
  if (x > -114.05) return { tz: 'America/Denver', abbr: 'MT' };
  return { tz: 'America/Los_Angeles', abbr: 'PT' };
}
/** Valor/hora da coluna "Pay" da planilha dos EUA ("$20/h", "18", "20 USD/hr") → número; semanal/anual/estranho → ''. */
function naHourlyRate_(v) {
  if (typeof v === 'number') return v >= 5 && v <= 150 ? v : '';
  const s = String(v == null ? '' : v).trim();
  if (!s || /week|wk|month|year|annual|yr|salary|semana|mes|ano/i.test(s)) return '';
  const m = s.match(/(\d+(?:[.,]\d{1,2})?)/);
  if (!m) return '';
  const n = Number(m[1].replace(',', '.'));
  return n >= 5 && n <= 150 ? n : '';
}

// ---------- leitura (usada pelos 13 leitores do RH) ----------
let _hrValuesMemo = null;
/** [cabeçalho, ...linhas] do RH do portal. Memo por execução (um request lê o RH várias vezes). */
function getHrValues_() {
  if (_hrValuesMemo) return _hrValuesMemo;
  let vals = null;
  try { vals = portalHrValues_(); } catch (e) { Logger.log('[Portal RH] ⚠ ' + e + ' — usando a HR da Mastersheet'); vals = null; }
  if (!vals) vals = masterHrValues_();
  _hrValuesMemo = vals;
  return vals;
}
/** Aba HR da Mastersheet, como era antes da v5.98. */
function masterHrValues_() {
  const sh = SpreadsheetApp.openById(CONFIG.spreadsheetId).getSheetByName(CONFIG.hrSheet);
  if (!sh || sh.getLastRow() < 1 || sh.getLastColumn() < 1) return [[]];
  return sh.getDataRange().getValues();
}
/** RH da Mastersheet RH; null = não configurada. Lança erro se a aba estiver quebrada (aí cai pra Mastersheet). */
function portalHrValues_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty(PORTAL_HR.propKey);
  if (!id) return null;
  const sh = SpreadsheetApp.openById(id).getSheetByName(PORTAL_HR.hrTab);
  if (!sh || sh.getLastRow() < 2) throw new Error('aba ' + PORTAL_HR.hrTab + ' vazia');
  const vals = sh.getDataRange().getValues();
  const H = vals[0].map(function (h) { return String(h == null ? '' : h).trim(); });
  ['Driver Full Name', 'Corporate E-mail', 'Country', 'Situation', 'Region'].forEach(function (h) {
    if (H.indexOf(h) < 0) throw new Error('aba ' + PORTAL_HR.hrTab + ' sem a coluna "' + h + '"');
  });
  const age = Date.now() - Number(props.getProperty(PORTAL_HR.syncedKey) || 0);
  if (age <= PORTAL_HR.staleMs) return vals;
  // cópia LATAM velha (gatilho parado?) → LATAM ao vivo da Mastersheet + os NA da cópia
  Logger.log('[Portal RH] ⚠ cópia LATAM com ' + Math.round(age / 60000) + ' min — LATAM ao vivo da Mastersheet');
  const iReg = H.indexOf('Region');
  const na = vals.slice(1).filter(function (r) { return String(r[iReg]) === 'NA'; });
  return [vals[0]].concat(portalLatamRows_(masterHrValues_(), H), na);
}
/** Linhas da HR da Mastersheet projetadas nas colunas H (por nome, tolerante a renomeação). */
function portalLatamRows_(mv, H) {
  if (!mv || mv.length < 2) return [];
  const mh = mv[0].map(function (h) { return String(h == null ? '' : h).trim(); });
  const mk = mh.map(hrgKey_);
  const map = H.map(function (h) {
    if (h === 'Driver Full Name') return hrNameCol_(mh);
    if (PORTAL_HR_COLS_.indexOf(h) < 0) return -1;   // colunas extras (VID, Region…) não vêm da Mastersheet
    return mk.indexOf(hrgKey_(h));   // nome exato (sem caixa/espaço extra) — os leitores também usam nome exato
  });
  const iReg = H.indexOf('Region'), iSrc = H.indexOf('Source');
  const out = [];
  for (let i = 1; i < mv.length; i++) {
    const r = mv[i];
    if (!r.some(function (v) { return v !== '' && v != null; })) continue;
    const row = map.map(function (j) { return j >= 0 ? r[j] : ''; });
    if (iReg >= 0) row[iReg] = 'LATAM';
    if (iSrc >= 0) row[iSrc] = 'Mastersheet';
    out.push(row);
  }
  return out;
}
/** Status barato pro ?action=ping (só Script Properties). */
function portalHrStatus_() {
  try {
    const props = PropertiesService.getScriptProperties();
    const min = function (k) { const t = Number(props.getProperty(k) || 0); return t ? Math.round((Date.now() - t) / 60000) : null; };
    const st = { configured: !!props.getProperty(PORTAL_HR.propKey), syncedMinAgo: min(PORTAL_HR.syncedKey), naSyncedMinAgo: min(PORTAL_HR.naSyncedKey) };
    const nc = props.getProperty('NA_CORRECTIONS_COUNT');   // v5.99: correções automáticas da planilha dos EUA (listNaCorrections)
    if (nc != null && nc !== '') st.naCorrections = Number(nc);
    return st;
  } catch (e) { return { error: String(e) }; }
}

// ---------- planilha dos EUA → aba NA ----------
// [coluna na aba NA, regex do cabeçalho na planilha dos EUA] — lista FECHADA (o resto nem é lido).
const NA_SRC_COLS_ = [
  ['Status', /^(status|drivers\s*-\s*\d+)$/],
  ['Country', /^country$/],
  ['Driver Full Name', /^driver (full )?name$/],
  ['Official Email', /^official email( id)?$/],
  ['Personal Email', /^(personal email|email id)$/],
  ['Phone', /^phone number$/],
  ['Work Phone', /^work phone( number)?$/],
  ['Emergency Contact', /^emergency contact( details)?$/],
  ['Home Location', /^home location$/],
  ['Home Address', /^(home address|address)$/],
  ['Mapping Location', /^mapping location$/],
  ['VID', /^vid(\s*-\s*\d+)?$/],
  ['Project', /^project$/],
  ['Role', /^primary \/ secondary/],
  ['Joining Date', /^joining date$/],
  ['Training Date', /^training date$/],
  ['Date of Birth', /^date of birth/],
  ['License State', /^license state$/],
  ['License Zip', /^license zip ?code$/],
  ['Job Title', /^job title$/],
  ['Offboarded Date', /^date offboarded$/],
  ['Exit Reason', /^(offboarded reasons\/comments|remark|exit reason)$/],
  ['Pay', /^(pay|pay rate|hourly rate|hourly pay|rate|per hour salary.*)$/],   // v5.98: valor/hora (payroll) — só ativos
];
const NA_DATE_COLS_ = ['Joining Date', 'Training Date', 'Date of Birth', 'Offboarded Date'];
// inativos (Offboard/Resigned/Descoped/Backup): só o necessário pra decidir e contatar (chamar de volta)
const NA_INACTIVE_KEEP_ = ['Status', 'Country', 'Driver Full Name', 'Official Email', 'Personal Email', 'Phone',
  'Home Location', 'Mapping Location', 'Project', 'Role', 'Joining Date', 'License State', 'Offboarded Date', 'Exit Reason'];
// v5.99: colunas DERIVADAS, depois das da planilha dos EUA (as originais ficam como vieram): correções automáticas
const NA_CLEAN_COLS_ = ['Source Row', 'Clean City', 'Clean State', 'Clean Zip', 'Clean Home Address',
  'FedEx', 'Garage', 'Parking', 'Airport', 'Local', 'Other Address', 'Corrections'];
const NA_TAB_HEADERS_ = NA_SRC_COLS_.map(function (c) { return c[0]; }).concat(['Source Tab'], NA_CLEAN_COLS_);
// v5.99: 1º dia dos motoristas da América do Norte no portal — o payroll não preenche dia útil antes disso
const NA_PROGRAM_START_ = '2026-12-01';

// ---------- v5.99: correções automáticas da planilha dos EUA (na NOSSA cópia) ----------
// A planilha dos EUA não é nossa: o que vem errado lá (cidade/estado trocados, vários endereços na mesma célula,
// ZIP da FedEx no lugar do de casa) é corrigido AQUI, a cada leitura, sem mexer na fonte. As colunas originais
// ficam na aba NA como vieram; as corrigidas vão nas colunas "Clean …" (depois das da fonte). Cada correção entra
// no Log (só quando a lista muda) e listNaCorrections() mostra a lista atual pra mandar pro time dos EUA.
const NA_US_STATES_ = { AL: 'alabama', AK: 'alaska', AZ: 'arizona', AR: 'arkansas', CA: 'california', CO: 'colorado',
  CT: 'connecticut', DE: 'delaware', DC: 'district of columbia', FL: 'florida', GA: 'georgia', HI: 'hawaii', ID: 'idaho',
  IL: 'illinois', IN: 'indiana', IA: 'iowa', KS: 'kansas', KY: 'kentucky', LA: 'louisiana', ME: 'maine', MD: 'maryland',
  MA: 'massachusetts', MI: 'michigan', MN: 'minnesota', MS: 'mississippi', MO: 'missouri', MT: 'montana', NE: 'nebraska',
  NV: 'nevada', NH: 'new hampshire', NJ: 'new jersey', NM: 'new mexico', NY: 'new york', NC: 'north carolina',
  ND: 'north dakota', OH: 'ohio', OK: 'oklahoma', OR: 'oregon', PA: 'pennsylvania', RI: 'rhode island', SC: 'south carolina',
  SD: 'south dakota', TN: 'tennessee', TX: 'texas', UT: 'utah', VT: 'vermont', VA: 'virginia', WA: 'washington',
  WV: 'west virginia', WI: 'wisconsin', WY: 'wyoming', PR: 'puerto rico' };
const NA_CA_PROVINCES_ = { AB: 'alberta', BC: 'british columbia', MB: 'manitoba', NB: 'new brunswick',
  NL: 'newfoundland and labrador', NS: 'nova scotia', NT: 'northwest territories', NU: 'nunavut', ON: 'ontario',
  PE: 'prince edward island', QC: 'quebec', SK: 'saskatchewan', YT: 'yukon' };
const NA_FIX_ = {
  keysProp: 'NA_CORRECTIONS_KEYS', countProp: 'NA_CORRECTIONS_COUNT',
  baseNoteOld: /^v5\.98: casa da planilha dos EUA/,
  baseNote: 'v5.99: casa da planilha dos EUA — endereço limpo (o motorista pode trocar no app)',
};

/** "Ca" | "ca." | "California" → "CA" (Canadá: províncias). Inválido → ''. */
function naStateCode_(s, isCa) {
  let t = String(s == null ? '' : s).replace(/[.\s]+$/, '').trim();
  if (!t) return '';
  if (/^[A-Za-z]\.\s?[A-Za-z]$/.test(t)) t = t.charAt(0) + t.charAt(t.length - 1);   // v5.99: "D.C." → "DC"
  const tbl = isCa ? NA_CA_PROVINCES_ : NA_US_STATES_;
  if (t.length === 2) return tbl[t.toUpperCase()] ? t.toUpperCase() : '';
  const n = normCountry_(t).replace(/\s+/g, ' ');
  for (const k in tbl) if (tbl[k] === n) return k;
  return '';
}
/** "new york" → "New York", "LOS ANGELES" → "Los Angeles"; "McAllen", "NRH", "St. Louis" ficam como estão. */
function naTitle_(s) {
  s = String(s == null ? '' : s).replace(/\s+/g, ' ').trim();
  if (!/[a-z]/.test(s) && (s.match(/[A-Z]/g) || []).length >= 5) s = s.toLowerCase();
  return s.split(' ').map(function (w) {
    return /^[a-z][a-z'.\-]*$/.test(w) ? w.replace(/(^|-)([a-z])/g, function (m, a, b) { return a + b.toUpperCase(); }) : w;
  }).join(' ');
}
/** Chave pra comparar cidade: sem acento/pontuação/caixa; St/Mt/Ft = Saint/Mount/Fort. */
function naCityKey_(s) {
  return normCountry_(s).replace(/[^a-z0-9 ]+/g, ' ').replace(/\bst\b/g, 'saint').replace(/\bmt\b/g, 'mount')
    .replace(/\bft\b/g, 'fort').replace(/\s+/g, ' ').trim();
}
/** Distância de edição (Levenshtein) — corta em 3 (só interessa ≤ 2). */
function naLev_(a, b) {
  if (a === b) return 0;
  if (Math.abs(a.length - b.length) > 2) return 3;
  let prev = [];
  for (let j = 0; j <= b.length; j++) prev[j] = j;
  for (let i = 1; i <= a.length; i++) {
    const cur = [i];
    for (let j = 1; j <= b.length; j++) cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
    prev = cur;
  }
  return prev[b.length];
}
const NA_STREET_TYPE_ = /^(st|street|ave|av|avenue|rd|road|dr|drive|blvd|boulevard|ln|lane|way|ct|court|pl|place|ter|terrace|cir|circle|hwy|highway|pkwy|parkway|pike|trl|trail|loop|sq|square|row|plz|plaza)\.?,?$/i;
const NA_UNIT_ = /^(apt|apartment|ste|suite|unit|bldg|building|fl|floor|rm|room|lot|spc|space|no)\.?$/i;
/** Segmento sem rótulo que parece rua ("12 N Main St …"). */
function naStreetLike_(s) { return /^\d+[A-Za-z]?(?:-\d+)?\s+[A-Za-z0-9]/.test(String(s || '')); }
/** Termina em "ST 12345" / "ST A1A 1A1"? */
function naHasStateZip_(s) { return /\b[A-Za-z]{2}\.?,?\s+(?:\d{5}(?:-\d{4})?|[A-Za-z]\d[A-Za-z]\s?\d[A-Za-z]\d)\b/.test(String(s || '')); }
/** Tipo do pedaço do endereço: home (rótulo "Home add:"), fedex, garage, parking, local, airport ou other. */
function naSegKind_(seg) {
  const l = String(seg || '').toLowerCase();
  if (/^home\s*(?:add(?:ress)?)?\s*[:\-]/.test(l)) return 'home';
  if (/fed\s*ex/.test(l)) return 'fedex';
  if (/garage/.test(l)) return 'garage';
  if (/parking/.test(l)) return 'parking';
  if (/\(\s*local\s*\)|^local\b/.test(l)) return 'local';
  if (/air\s*port|aiport|airpt/.test(l)) return 'airport';
  return 'other';
}
/** Célula de endereço → pedaços. Separa por " / " (e quebra de linha, que a leitura já virou " / "), por ". " logo
 *  depois de um ZIP e antes de rótulos ("fedex:", "Garage address :", "vid parking:", "Home add :"). Junta de volta
 *  rua + "Cidade ST 12345" que estavam em linhas separadas, e rótulo sozinho com o endereço da linha de baixo. */
function naSplitAddress_(raw) {
  let s = String(raw == null ? '' : raw).replace(/\s+/g, ' ').trim();
  if (!s) return [];
  s = s.replace(/\b(?:nearest|closest)\s+(?=fed\s*ex)/gi, '');
  s = s.replace(/\b(vid|van|car)\s+parking\b/gi, '$1_parking');   // "vid parking:" é UM rótulo
  s = s.replace(/(\b\d{5}(?:-\d{4})?)\s*\.\s+(?=\S)/g, '$1 / ');
  s = s.replace(/\s+(?=(?:fed\s*ex|garage(?:\s+address)?|\w+_parking|parking|home\s+add(?:ress)?)\s*[:\-]\s*\S)/gi, ' / ');
  // v5.99: barra colada entre dígitos ("1234 1/2 W 30th St", "Unit 3/4") ou letras soltas ("N/A", "c/o") é do endereço, não separa
  s = s.replace(/(\d)\/(?=\d)/g, '$1\uE000').replace(/\b([A-Za-z])\/(?=[A-Za-z]\b)/g, '$1\uE000');
  const parts = s.split(/\s*\/\s*/).map(function (x) { return x.replace(/\uE000/g, '/').replace(/_parking/g, ' parking').replace(/^[\s,;.]+|[\s,;]+$/g, '').trim(); }).filter(String);
  const out = [];
  for (let i = 0; i < parts.length; i++) {
    let p = parts[i];
    const next = parts[i + 1];
    if (next != null && /^[^:]{1,30}:$/.test(p)) { p = p + ' ' + next; i++; }                    // "FedEx :" + linha de baixo
    else if (next != null && naSegKind_(p) !== 'airport' && naStreetLike_(p) && !naHasStateZip_(p) &&
             naSegKind_(next) === 'other' && !naStreetLike_(next) && naHasStateZip_(next)) { p = p + ', ' + next; i++; }   // rua + "Cidade ST 12345"
    out.push(p);
  }
  return out;
}
/** Cidade no fim da parte "rua …cidade" (sem o "ST 12345"). { city, street, sure } — sure=false = chute (última palavra). */
function naCityFromStreet_(pre) {
  pre = String(pre || '').replace(/[\s,]+$/, '').trim();
  const dropUnit = function (toks) {
    let k = 0;
    while (k < toks.length) {
      if (/^#\S+$/.test(toks[k])) { k++; continue; }
      if (NA_UNIT_.test(toks[k]) && k + 1 < toks.length) { k += 2; continue; }
      break;
    }
    return k;
  };
  const c = pre.lastIndexOf(',');
  if (c > 0) {
    const toks = pre.slice(c + 1).trim().split(' ').filter(String);
    const k = dropUnit(toks);
    if (k < toks.length) return { city: toks.slice(k).join(' '), street: (pre.slice(0, c) + (k ? ' ' + toks.slice(0, k).join(' ') : '')).trim(), sure: true };
  }
  // rua grudada na cidade: "Oak DrSpringfield", "Main StNew Town Twp", "Rte 9East Lake"
  const g = pre.match(/^(.*?\b(?:Dr|St|Rd|Ave|Ln|Blvd|Way|Ct|Pl|Ter|Hwy|Pkwy|Cir|Drive|Street|Road|Avenue|Lane|Court|Place)|.*?\d)([A-Z][a-z][A-Za-z.'\-]*(?: [A-Za-z.'\-]+)*)$/);
  if (g && /\s/.test(g[1])) return { city: g[2], street: g[1], sure: true, glued: true };
  const toks = pre.split(' ').filter(String);
  for (let i = 2; i < toks.length - 1; i++) {
    if (!NA_STREET_TYPE_.test(toks[i])) continue;
    let k = i + 1;
    if (/^(n|s|e|w|ne|nw|se|sw)\.?$/i.test(toks[k]) && k + 1 < toks.length) k++;
    k += dropUnit(toks.slice(k));
    if (k < toks.length) return { city: toks.slice(k).join(' '), street: toks.slice(0, k).join(' '), sure: true };
  }
  if (toks.length >= 3) return { city: toks[toks.length - 1], street: toks.slice(0, -1).join(' '), sure: false };
  return { city: '', street: pre, sure: false };
}
/** Endereço de casa → { street, city, state, zip, sure }. */
function naParseHome_(seg, isCa) {
  const s = String(seg || '').replace(/\s+/g, ' ').replace(/[\s,;.]+$/, '').trim();
  const tail = '(?:\\s*,?\\s*(?:US|USA|U\\.S\\.A?\\.?|United States(?: of America)?|Canada))?$';
  const m = isCa ? s.match(new RegExp('^(.*?)[\\s,]+([A-Za-z]{2})\\.?,?\\s+([A-Za-z]\\d[A-Za-z])\\s?(\\d[A-Za-z]\\d)' + tail, 'i'))
                 : s.match(new RegExp('^(.*?)[\\s,]+([A-Za-z]{2})\\.?,?\\s+(\\d{5})(?:-\\d{4})?' + tail, 'i'));
  if (!m) {
    const z = s.match(/\b(\d{5})(?:-\d{4})?\b(?!.*\b\d{5}\b)/);
    return { street: s, city: '', state: '', zip: !isCa && z ? z[1] : '', sure: false };
  }
  const st = naStateCode_(m[2], isCa);
  const cs = naCityFromStreet_(m[1]);
  return { street: cs.street, city: cs.city, state: st, zip: isCa ? (m[3] + ' ' + m[4]).toUpperCase() : m[3], sure: cs.sure && !!st, glued: !!cs.glued };
}
/** ZIP que a v5.98 usava: o ÚLTIMO de 5 dígitos do endereço (às vezes o da FedEx) ou o "License Zip". */
function naLegacyZip_(v) {
  const addr = String(v['Home Address'] || '');
  const zipM = addr.match(/\b(\d{5})(?:-\d{4})?\b(?!.*\b\d{5}\b)/);
  let zip = zipM ? zipM[1] : String(v['License Zip'] || '').replace(/^(\d{5})-\d{4}$/, '$1');
  if (/^\d{3,4}$/.test(zip)) zip = ('00000' + zip).slice(-5);
  return zip;
}
/**
 * v5.99: linha da aba NA → endereço corrigido. Conservador: só troca o que tem prova no próprio endereço de casa.
 * { home, city, state, cityState, zip, fedex, garage, parking, airport, local, other, fixes:[{ field, from, to, why, unresolved }] }
 */
function naCleanAddress_(v) {
  const isCa = /canad/i.test(String(v['Country'] || ''));
  const rawLoc = String(v['Home Location'] || '').replace(/\s+/g, ' ').trim();
  const rawAddr = String(v['Home Address'] || '').replace(/\s+/g, ' ').trim();
  const out = { home: '', city: '', state: '', cityState: '', zip: '', fedex: [], garage: [], parking: [], airport: [], local: [], other: [], fixes: [] };
  // 1) pedaços do endereço → casa + FedEx/garagem/estacionamento/aeroporto/local
  const segs = naSplitAddress_(rawAddr);
  const kinds = segs.map(naSegKind_);
  let hi = kinds.indexOf('home');
  if (hi < 0) hi = kinds.findIndex(function (k, i) { return k === 'other' && naStreetLike_(segs[i]); });
  if (hi < 0) hi = kinds.indexOf('other');
  const unlabel = function (s) { return s.replace(/^[^:]{0,30}:\s*/, '').trim(); };
  segs.forEach(function (s, i) {
    if (i === hi) return;
    const k = kinds[i];
    if (k === 'local') out.local.push(s.replace(/\s*\(\s*local\s*\)\s*/i, ' ').replace(/^local\s*[:\-]?\s*/i, '').trim());
    else if (k === 'fedex' || k === 'garage' || k === 'parking') out[k].push(/^[^:]{0,30}:/.test(s) ? unlabel(s) : s);
    else if (k === 'airport') out.airport.push(s.replace(/^neare?s?t?\s+airport\s*[:\-]\s*/i, ''));
    else out.other.push(s);
  });
  const homeSeg = hi >= 0 ? (kinds[hi] === 'home' ? unlabel(segs[hi]) : segs[hi]) : '';
  const hp = homeSeg ? naParseHome_(homeSeg, isCa) : null;
  // 2) "Cidade, ST" da coluna Home Location (v5.99: sem ", USA"/", Canada" nem ZIP no fim — "Dallas, TX 75201")
  const locP = rawLoc.replace(/[\s,]+(?:US|USA|U\.S\.A?\.?|United States(?: of America)?|Canada)\.?$/i, '')
    .replace(/[\s,]+(?:\d{5}(?:-\d{4})?|[A-Za-z]\d[A-Za-z]\s?\d[A-Za-z]\d)$/, '').trim();
  let colCity = locP, colStRaw = '';
  let lm = locP.match(/^(.*?),\s*([A-Za-z][A-Za-z .]*?)\.?$/);
  if (lm && (lm[2].length === 2 || naStateCode_(lm[2], isCa))) { colCity = lm[1].trim(); colStRaw = lm[2].trim(); }
  else if ((lm = locP.match(/^(.*\S)\s+([A-Za-z]{2})$/)) && naStateCode_(lm[2], isCa)) { colCity = lm[1].trim(); colStRaw = lm[2]; }
  const colSt = naStateCode_(colStRaw, isCa);
  // a cidade da coluna é a do endereço de casa? (igual, erro de digitação ≤ 2 letras, ou "Vernon" × "Mt. Vernon")
  const a = hp && hp.city ? naCityKey_(hp.city) : '', b = naCityKey_(colCity);
  const cityMatch = !!a && !!b && (a === b || (Math.min(a.length, b.length) >= 5 && naLev_(a, b) <= 2) || a.slice(-(b.length + 1)) === ' ' + b);
  // 3) estado: o do endereço de casa manda quando o da coluna é inválido, ou é a mesma cidade com outro estado
  //    (cidade diferente com estado válido = a coluna fala de outro lugar → fica como está)
  let state = colSt || colStRaw.toUpperCase();
  if (hp && hp.state && hp.state !== colSt && (!colSt || !b || cityMatch)) state = hp.state;
  if (state && !naStateCode_(state, isCa)) out.fixes.push({ field: 'State', from: colStRaw, to: '', unresolved: true, why: 'invalid state code and no home address to confirm it' });
  // 4) cidade: erro de digitação / caixa / nome de ESTADO no lugar da cidade ("Ohio, OX")
  let city = naTitle_(colCity);
  if (cityMatch && a !== b) city = naTitle_(hp.city);
  else if (hp && hp.city && hp.sure && (!b || (!colSt && colCity.length >= 2 && !!naStateCode_(colCity, isCa)))) city = naTitle_(hp.city);
  out.city = city;
  out.state = state;
  out.cityState = city ? city + (state ? ', ' + state : '') : '';
  const locFixed = out.cityState && out.cityState !== rawLoc;
  if (locFixed) out.fixes.push({ field: 'City/State', from: rawLoc, to: out.cityState, why: rawLoc ? 'checked against the home address' : 'taken from the home address' });
  // 5) ZIP = o do endereço de casa; sem ele, o "License Zip" (como era)
  let zip = hp && hp.zip ? hp.zip : String(v['License Zip'] || '').replace(/^(\d{5})-\d{4}$/, '$1');
  if (/^\d{3,4}$/.test(zip)) zip = ('00000' + zip).slice(-5);
  out.zip = zip;
  const legacyZip = naLegacyZip_(v);
  if (zip && legacyZip && zip !== legacyZip) out.fixes.push({ field: 'Zip', from: legacyZip, to: zip, why: 'zip of the home address (the sheet had the FedEx/other zip)' });
  // 6) endereço de casa (só ele, como foi digitado); rua grudada na cidade ("Oak DrSpringfield") vira "rua, Cidade, ST zip"
  let home = homeSeg;
  if (hp && hp.glued && hp.sure && hp.street && hp.city && hp.zip) home = hp.street.replace(/[\s,]+$/, '') + ', ' + naTitle_(hp.city) + ', ' + hp.state + ' ' + hp.zip;
  out.home = home;
  const trimEnd = function (s) { return String(s).replace(/[\s,;.\/]+$/, ''); };
  if (rawAddr && trimEnd(home) !== trimEnd(rawAddr)) {
    out.fixes.push({ field: 'Home Address', from: rawAddr, to: home || '',
      why: !home ? 'no home address in the cell (only FedEx/airport/local)' : segs.length > 1 ? 'several addresses in one cell: kept the home; FedEx/airport/local/other went to their own columns' : 'label / line break / street glued to the city' });
  }
  return out;
}
/** Grava as colunas derivadas (Clean …) na linha v da aba NA. */
function naApplyClean_(v) {
  const c = naCleanAddress_(v);
  v['Clean City'] = c.city;
  v['Clean State'] = c.state;
  v['Clean Zip'] = c.zip;
  v['Clean Home Address'] = c.home;
  v['FedEx'] = c.fedex.join(' / ');
  v['Garage'] = c.garage.join(' / ');
  v['Parking'] = c.parking.join(' / ');
  v['Airport'] = c.airport.join(' / ');
  v['Local'] = c.local.join(' / ');
  v['Other Address'] = c.other.join(' / ');
  v['Corrections'] = c.fixes.map(function (f) { return f.field + ': ' + (f.from || '∅') + ' → ' + (f.unresolved ? '?' : (f.to || '∅')); }).join(' · ').slice(0, 1000);
  return v;
}
/** v5.99: correções atuais das linhas da aba NA → [{ id, who, field, from, to, why, unresolved }]. id = aba · linha · VID (sem nome). */
function naCorrections_(rows) {
  const out = [];
  (rows || []).forEach(function (x) {
    const v = x.v || {};
    const id = [v['Source Tab'] || 'NA', v['Source Row'] ? 'row ' + v['Source Row'] : '', v['VID'] ? 'VID ' + v['VID'] : ''].filter(String).join(' · ');
    // v5.99: ref = quem é (e-mail, só vira hash no naLogCorrections_) — linha que muda de lugar na planilha dos EUA não é correção "nova"
    const ref = String(v['Official Email'] || v['Personal Email'] || id).trim().toLowerCase();
    naCleanAddress_(v).fixes.forEach(function (f) {
      out.push({ id: id, ref: ref, who: String(v['Driver Full Name'] || ''), field: f.field, from: String(f.from || ''), to: String(f.to || ''), why: f.why || '', unresolved: !!f.unresolved });
    });
  });
  return out;
}
/** Aba Log da Mastersheet RH (cria com o cabeçalho na 1ª vez). */
function portalLogSheet_(ss) {
  let lg = ss.getSheetByName(PORTAL_HR.logTab);
  if (!lg) {
    lg = ss.insertSheet(PORTAL_HR.logTab);
    lg.appendRow(['Quando', 'LATAM', 'NA ativos', 'Linhas NA (cópia)', 'Gravou RH', 'Casas geocodificadas', 'Bases criadas', 'ms', 'Notas']);
    lg.setFrozenRows(1);
  }
  return lg;
}
/**
 * v5.99: põe no Log cada correção NOVA da planilha dos EUA (e quantas sumiram = corrigidas lá). Lista igual à da
 * sincronização anterior → não escreve nada (sem spam a cada 15 min). Guarda a contagem pro ?action=ping.
 */
function naLogCorrections_(ss, rows, props, log) {
  const list = naCorrections_(rows);
  const keyOf = function (c) {
    return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, [c.ref || c.id, c.field, c.from, c.to].join('|'), Utilities.Charset.UTF_8)).slice(0, 10);
  };
  const keys = list.map(keyOf);
  const prev = naFixKeysRead_(props);
  const had = {}, now = {};
  prev.forEach(function (k) { had[k] = true; });
  keys.forEach(function (k) { now[k] = true; });
  const fresh = list.filter(function (c, i) { return !had[keys[i]]; });
  const gone = prev.filter(function (k) { return !now[k]; }).length;
  log.naCorrections = list.length;
  if (fresh.length || gone) {
    const lg = portalLogSheet_(ss);
    const line = function (txt) { return [new Date(), '', '', '', '', '', '', '', hrgCell_(String(txt).slice(0, 2000))]; };
    const out = fresh.map(function (c) {
      return line('Correção NA · ' + c.id + ' · ' + c.field + ': ' + (c.from || '∅') + ' → ' + (c.unresolved ? '? (não deu pra corrigir sozinho)' : (c.to || '∅')) + (c.why ? ' (' + c.why + ')' : ''));
    });
    if (gone) out.push(line('Correções NA: ' + gone + ' não aparece(m) mais (corrigida(s) na planilha dos EUA ou linha removida)'));
    const start = lg.getLastRow() + 1;
    hrgEnsureRows_(lg, start + out.length);
    lg.getRange(start, 1, out.length, 9).setValues(out);
    log.notes.push('correções da planilha dos EUA: ' + list.length + (fresh.length ? ' (' + fresh.length + ' nova(s) no Log)' : ''));
  }
  naFixKeysWrite_(props, Object.keys(now));
  props.setProperty(NA_FIX_.countProp, String(list.length));
  return list;
}
// v5.99: chaves das correções já logadas em pedaços de ≤ 700 (Script Property aceita ~9 KB por valor; estourar o limite
// faria o Log repetir TODAS as correções a cada 15 min). NA_CORRECTIONS_KEYS, NA_CORRECTIONS_KEYS_1, _2…
function naFixKeysRead_(props) {
  const out = [];
  for (let i = 0; i < 50; i++) {
    const s = props.getProperty(NA_FIX_.keysProp + (i ? '_' + i : ''));
    if (s == null) break;
    String(s).split(',').forEach(function (k) { if (k) out.push(k); });
  }
  return out;
}
function naFixKeysWrite_(props, keys) {
  const n = Math.min(50, Math.ceil(keys.length / 700));
  for (let i = 0; i < n; i++) props.setProperty(NA_FIX_.keysProp + (i ? '_' + i : ''), keys.slice(i * 700, (i + 1) * 700).join(','));
  for (let i = n; i < 50; i++) {
    const k = NA_FIX_.keysProp + (i ? '_' + i : '');
    if (props.getProperty(k) == null) break;
    props.deleteProperty(k);
  }
}
/** v5.99: e-mail (minúsculo) → endereço CRU da planilha dos EUA, dos ativos (pra reconhecer a base "Home" antiga). */
function naRawAddrByEmail_(rows) {
  const out = {};
  (rows || []).forEach(function (x) {
    const e = String(x.v['Official Email'] || '').trim().toLowerCase();
    if (x.active && e) out[e] = String(x.v['Home Address'] || '').trim();
  });
  return out;
}
/** v5.99: 1º dia que o payroll pode preencher sozinho pra um motorista NA = o mais tarde entre o início do programa e a entrada dele. */
function naFillFrom_(join) {
  let j = '';
  if (join instanceof Date) j = isNaN(join.getTime()) ? '' : Utilities.formatDate(join, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  else j = hrgDate_(String(join == null ? '' : join).replace(/^'/, '').trim());
  return /^\d{4}-\d{2}-\d{2}$/.test(j) && j > NA_PROGRAM_START_ ? j : NA_PROGRAM_START_;
}
/**
 * ▶ Rodar no editor (v5.99): lista o que a sincronização corrige sozinha na cópia da planilha dos EUA
 * (cidade/estado, ZIP, vários endereços na mesma célula…) — em inglês, pronto pra mandar pro time dos EUA
 * corrigir na planilha deles. A planilha deles nunca é alterada.
 */
function listNaCorrections() {
  const list = naCorrections_(naReadTab_(portalHrSs_(false)));
  const lines = list.map(function (c) {
    return '• ' + c.id + (c.who ? ' · ' + c.who : '') + ' · ' + c.field + ': "' + c.from + '" → ' +
           (c.unresolved ? 'PLEASE CHECK' : '"' + c.to + '"') + (c.why ? ' (' + c.why + ')' : '');
  });
  const msg = '[Portal RH] ' + list.length + ' correção(ões) automática(s) da planilha dos EUA' +
              (list.length ? ' — pra mandar pro time dos EUA:\nUS drivers sheet — fixes applied automatically on our side:\n' + lines.join('\n') : '');
  Logger.log(msg);
  return msg;
}

/**
 * Lê a planilha dos EUA: toda aba que tenha Status + Driver (full) name + Official Email (USA, CANADA…).
 * Lê COLUNA POR COLUNA só as permitidas — SSN/banco/carteira nunca são tocados.
 * Retorna { rows: [{ active, v: {coluna NA: texto} }], tabs: [] }.
 */
function naReadSource_(id) {
  const srcSs = SpreadsheetApp.openById(id);
  const tz = srcSs.getSpreadsheetTimeZone();
  const nk = function (h) { return String(h == null ? '' : h).replace(/\s+/g, ' ').trim().toLowerCase(); };
  const rows = [], tabs = [];
  srcSs.getSheets().forEach(function (t) {
    const nR = t.getLastRow(), nC = t.getLastColumn();
    if (nR < 2 || nC < 3) return;
    const H = t.getRange(1, 1, 1, nC).getValues()[0].map(nk);
    const idx = {};
    NA_SRC_COLS_.forEach(function (c) { for (let j = 0; j < H.length; j++) if (c[1].test(H[j])) { idx[c[0]] = j; return; } });
    if (idx['Status'] == null || idx['Driver Full Name'] == null || idx['Official Email'] == null) return;
    tabs.push(t.getName());
    const colVals = {};
    Object.keys(idx).forEach(function (k) { colVals[k] = t.getRange(2, idx[k] + 1, nR - 1, 1).getValues(); });
    const tabCountry = /canad/i.test(t.getName()) ? 'Canada' : 'United States';
    for (let i = 0; i < nR - 1; i++) {
      const raw = function (k) { return colVals[k] ? colVals[k][i][0] : ''; };
      const txt = function (k) { return String(raw(k) == null ? '' : raw(k)).replace(/\r\n?/g, '\n').replace(/[ \t]+/g, ' ').replace(/\s*\n\s*/g, ' / ').trim(); };
      const st = txt('Status');
      const active = /^active$/i.test(st);
      if (!active && !/^(offboard|resign|descop|backup)/i.test(st)) continue;   // OPS / Project Head / vazio ficam fora
      const v = {};
      NA_SRC_COLS_.forEach(function (c) {
        const k = c[0];
        if (!active && NA_INACTIVE_KEEP_.indexOf(k) < 0) { v[k] = ''; return; }
        v[k] = NA_DATE_COLS_.indexOf(k) >= 0 ? (raw(k) === '' ? '' : (hrgUsDate_(raw(k), tz) || txt(k))) : txt(k);
      });
      if (!v['Driver Full Name'] && !v['Official Email'] && !v['Personal Email']) continue;
      v['Status'] = active ? 'Active' : st.charAt(0).toUpperCase() + st.slice(1);
      v['Country'] = isNaCountry_(v['Country']) ? (/canad/i.test(normCountry_(v['Country'])) ? 'Canada' : 'United States') : tabCountry;
      v['Driver Full Name'] = v['Driver Full Name'].replace(/\s+/g, ' ').trim();
      v['Official Email'] = v['Official Email'].toLowerCase();
      v['Personal Email'] = v['Personal Email'].toLowerCase();
      v['Home Address'] = v['Home Address'].replace(/^home\s*:\s*/i, '');
      v['VID'] = portalVid_(v['VID']);
      v['License Zip'] = portalVid_(v['License Zip']);
      v['Exit Reason'] = v['Exit Reason'].slice(0, 300);
      v['Source Tab'] = t.getName();
      v['Source Row'] = i + 2;   // v5.99: linha na planilha dos EUA (identifica a correção sem usar o nome)
      naApplyClean_(v);          // v5.99: colunas "Clean …" / FedEx / Airport / Local / Corrections
      rows.push({ active: active, v: v });
    }
  });
  if (!tabs.length) throw new Error('nenhuma aba com Status + Driver name + Official Email na planilha dos EUA');
  return { rows: rows, tabs: tabs };
}

/** Grava a aba NA (cópia da planilha dos EUA) — sobrescreve tudo. */
function naWriteTab_(ss, src) {
  let sh = ss.getSheetByName(PORTAL_HR.naTab);
  if (!sh) sh = ss.insertSheet(PORTAL_HR.naTab);
  const vals = [NA_TAB_HEADERS_].concat(src.rows.map(function (r) {
    return NA_TAB_HEADERS_.map(function (h) { return hrgCell_(r.v[h] == null ? '' : r.v[h]); });
  }));
  portalWriteBlock_(sh, vals);
  sh.setFrozenRows(1);
}
/** Lê a aba NA → [{ active, v }]. */
function naReadTab_(ss) {
  const sh = ss.getSheetByName(PORTAL_HR.naTab);
  if (!sh || sh.getLastRow() < 2) return [];
  const vals = sh.getDataRange().getValues();
  const H = vals[0].map(function (h) { return String(h == null ? '' : h).trim(); });
  return vals.slice(1).map(function (r) {
    const v = {};
    H.forEach(function (h, j) { if (h) v[h] = r[j] instanceof Date ? hrgDate_(r[j], ss.getSpreadsheetTimeZone()) : String(r[j] == null ? '' : r[j]).trim(); });
    return { active: v['Status'] === 'Active', v: v };
  }).filter(function (x) { return x.v['Driver Full Name'] || x.v['Official Email']; });
}

/** Escreve um bloco a partir de A1 e limpa o que sobrar embaixo (sem clear antes: leitor concorrente nunca vê aba vazia). */
function portalWriteBlock_(sh, vals) {
  const nR = vals.length, nC = vals[0].length;
  if (sh.getMaxRows() < nR) sh.insertRowsAfter(sh.getMaxRows(), nR - sh.getMaxRows());
  if (sh.getMaxColumns() < nC) sh.insertColumnsAfter(sh.getMaxColumns(), nC - sh.getMaxColumns());
  sh.getRange(1, 1, nR, nC).setValues(vals);
  const last = sh.getLastRow(), lastC = sh.getLastColumn();
  if (last > nR) sh.getRange(nR + 1, 1, last - nR, Math.max(nC, lastC)).clearContent();
  if (lastC > nC) sh.getRange(1, nC + 1, nR, lastC - nC).clearContent();
}

// ---------- montagem do RH ----------
/** "JOHN SMITH" → "John Smith" (só quando está TODO em maiúscula). */
function portalName_(s) {
  s = String(s || '').replace(/\s+/g, ' ').trim();
  if (!s || /[a-z]/.test(s)) return s;
  return s.toLowerCase().replace(/(^|[\s\-'])([a-zà-ÿ])/g, function (m, a, b) { return a + b.toUpperCase(); });
}
/** Célula do RH: Date/número/booleano como vieram; texto SEMPRE como texto (o ' some na leitura) — o Sheets não
 *  converte "TRUE", "$20", "1e5", "0123"… e os leitores recebem exatamente o que a Mastersheet tem. */
function portalCell_(v) {
  if (v == null) return '';
  if (v instanceof Date || typeof v === 'number' || typeof v === 'boolean') return v;
  const s = String(v);
  return s === '' ? '' : "'" + s;
}
/** 'yyyy-MM-dd' → Date ao meio-dia (não escorrega de dia em fuso nenhum). */
function portalDate_(s) {
  const m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 12, 0, 0) : '';
}
/** Coordenadas que já estão no RH (pra não geocodificar de novo a cada sincronização). email → {key, lat, lng} */
function portalPrevGeo_(ss) {
  const out = {};
  const sh = ss.getSheetByName(PORTAL_HR.hrTab);
  if (!sh || sh.getLastRow() < 2) return out;
  const vals = sh.getDataRange().getValues();
  const H = vals[0].map(String);
  const iE = H.indexOf('Corporate E-mail'), iA = H.indexOf('Full Adress'), iC = H.indexOf('City'), iLa = H.indexOf('Home Lat'), iLn = H.indexOf('Home Lng'), iR = H.indexOf('Region');
  if ([iE, iA, iC, iLa, iLn, iR].some(function (x) { return x < 0; })) return out;
  vals.slice(1).forEach(function (r) {
    if (String(r[iR]) !== 'NA') return;
    const e = String(r[iE] || '').trim().toLowerCase();
    if (!e) return;
    const has = typeof r[iLa] === 'number' && typeof r[iLn] === 'number';
    // sem coordenada também entra (= "não achou"): só tenta de novo se o endereço mudar ou no sync forçado
    out[e] = { key: String(r[iA]) + '|' + String(r[iC]), lat: has ? r[iLa] : '', lng: has ? r[iLn] : '' };
  });
  return out;
}
/** Linhas NA ativas → linhas do RH (colunas H), com casa geocodificada (reaproveita a anterior se o endereço não mudou). */
function naToRhRows_(naActive, H, prevGeo, log, latamEmails) {
  const ix = function (h) { return H.indexOf(h); };
  const out = [], seen = {};
  naActive.forEach(function (x) {
    const v = x.v;
    const email = String(v['Official Email'] || '').trim().toLowerCase();
    if (!email) { log.notes.push('NA ativo sem e-mail Xpense: ' + (v['Driver Full Name'] || '?')); return; }
    if (seen[email]) return;
    if (latamEmails[email]) { log.notes.push('e-mail NA já existe em LATAM (mantive LATAM): ' + email); return; }
    seen[email] = true;
    // v5.99: cidade/estado, ZIP e endereço de casa CORRIGIDOS (a célula dos EUA mistura casa + FedEx + aeroporto…)
    const cl = naCleanAddress_(v);
    const city = cl.cityState || String(v['Home Location'] || '').trim();
    const addr = cl.home;
    const zip = cl.zip;
    const isCa = v['Country'] === 'Canada';
    const key = addr + '|' + city;
    let lat = '', lng = '';
    const pg = prevGeo[email];
    if (pg && pg.key === key && (pg.lat !== '' || !log.retryGeo)) { lat = pg.lat; lng = pg.lng; }
    else {
      const cc = isCa ? 'CA' : 'US', cname = isCa ? 'Canada' : 'United States';
      const qs = [addr ? addr + (/\b(usa|united states|canada)\b/i.test(addr) ? '' : ', ' + cname) : '', city ? city + (zip ? ' ' + zip : '') + ', ' + cname : ''].filter(String);
      for (let q = 0; q < qs.length && lat === ''; q++) {
        try { const p = hrgGeocode_(qs[q], cc); if (p) { lat = p.lat; lng = p.lng; log.geocoded++; } }
        catch (e) { log.notes.push('geocode falhou (' + email + '): ' + e); }
      }
      if (lat === '') log.notes.push('casa não encontrada no mapa: ' + email);
    }
    const join = portalDate_(v['Joining Date']);
    const row = H.map(function () { return ''; });
    const set = function (h, val) { const k = ix(h); if (k >= 0) row[k] = val; };
    set('Driver Full Name', portalName_(v['Driver Full Name']));
    set('Country', isCa ? 'Canada' : 'United States');
    set('Situation', 'Active');
    set('Corporate E-mail', email);
    set('City', city);
    set('Zip Code', zip);
    set('Full Adress', addr);
    set('Phone Number', v['Phone'] || '');
    set('Per Hour Salary (USD)', naHourlyRate_(v['Pay']));   // payroll do check-in (vazio = sem coluna Pay na fonte)
    set('Joining Date/Renovation Date', join);
    set('First Joining Date', join);
    set('Hire Date', join);
    set('Home Lat', lat);
    set('Home Lng', lng);
    set(PORTAL_HR.vidHeader, portalVid_(v['VID']));
    set('Region', 'NA');
    set('Source', 'Planilha dos EUA (' + (v['Source Tab'] || '') + ')');
    set('Mapping Location', v['Mapping Location'] || '');
    set('Project', v['Project'] || '');
    set('Role', v['Role'] || '');
    out.push(row);
  });
  return out;
}

/** Abre (ou cria, se createIfMissing) a Mastersheet RH. */
function portalHrSs_(createIfMissing) {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty(PORTAL_HR.propKey);
  if (id) {
    try { return SpreadsheetApp.openById(id); } catch (e) {
      if (!createIfMissing) throw new Error('Mastersheet RH: não abriu ' + id + ' (' + e + ')');
      Logger.log('[Portal RH] ⚠ o id salvo não abre (' + e + ') — criando outra planilha');
    }
  }
  if (!createIfMissing) throw new Error('Mastersheet RH não configurada — rode setupPortalHr() no editor');
  const master = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const ss = SpreadsheetApp.create(PORTAL_HR.title);
  ss.setSpreadsheetTimeZone(master.getSpreadsheetTimeZone());
  ss.setSpreadsheetLocale(master.getSpreadsheetLocale());
  const first = ss.getSheets()[0];
  first.setName(PORTAL_HR.hrTab);
  props.setProperty(PORTAL_HR.propKey, ss.getId());
  Logger.log('[Portal RH] planilha criada: ' + ss.getUrl());
  return ss;
}

/**
 * Sincroniza a Mastersheet RH. opts: { forceNa, force }.
 * Retorna { latam, naActive, naRows, wrote, geocoded, bases, notes[] }.
 */
function syncPortalHr_(opts) {
  opts = opts || {};
  const cache = CacheService.getScriptCache();
  if (!opts.force && cache.get('portal_hr_syncing')) return { skipped: 'outra sincronização em andamento' };
  try { cache.put('portal_hr_syncing', '1', 300); } catch (e) {}
  const t0 = Date.now();
  const props = PropertiesService.getScriptProperties();
  const log = { latam: 0, naActive: 0, naRows: 0, wrote: false, geocoded: 0, bases: 0, notes: [], retryGeo: !!opts.force };
  let ss = null;
  try {
    ss = portalHrSs_(false);

    // 1) planilha dos EUA → aba NA (a cada ~50 min, ou forçado)
    const naAge = Date.now() - Number(props.getProperty(PORTAL_HR.naSyncedKey) || 0);
    let naReread = false;
    if (opts.forceNa || naAge > PORTAL_HR.naEveryMs) {
      const srcId = props.getProperty(PORTAL_HR.naSourceKey) || PORTAL_HR.naSourceDefault;
      const readNa = function (id) {
        const src = naReadSource_(id);
        const act = src.rows.filter(function (r) { return r.active; }).length;
        if (act < PORTAL_HR.minNaActive) throw new Error('planilha dos EUA com só ' + act + ' ativo(s) — mantive a cópia anterior');
        return src;
      };
      let src = null;
      try { src = readNa(srcId); }
      catch (e) {
        log.notes.push('⚠ planilha dos EUA (' + srcId + '): ' + e.message);
        // aba NA ainda vazia (1º setup) e a fonte configurada não abriu → usa a cópia limpa de 30/11
        if (srcId !== PORTAL_HR.naSourceDefault && !naReadTab_(ss).length) {
          try { src = readNa(PORTAL_HR.naSourceDefault); log.notes.push('usei a cópia limpa de 30/11 (' + PORTAL_HR.naSourceDefault + ')'); }
          catch (e2) { log.notes.push('⚠ cópia limpa também falhou: ' + e2.message); }
        }
      }
      props.setProperty(PORTAL_HR.naSyncedKey, String(Date.now()));   // falhou → tenta de novo em ~50 min (não a cada 15)
      if (src) {
        naWriteTab_(ss, src);
        naReread = true;
        log.notes.push('planilha dos EUA relida (abas ' + src.tabs.join(', ') + ')');
      }
    }
    const naAll = naReadTab_(ss);
    log.naRows = naAll.length;
    // v5.99: correções da planilha dos EUA (aplicadas na nossa cópia) → Log só quando a lista muda
    try { naLogCorrections_(ss, naAll, props, log); } catch (e) { log.notes.push('⚠ correções NA: ' + (e && e.message || e)); }

    // 2) LATAM (aba HR da Mastersheet, só as colunas do portal)
    const H = PORTAL_HR_COLS_.concat(PORTAL_HR_EXTRA_);
    const latam = portalLatamRows_(masterHrValues_(), H);
    if (latam.length < PORTAL_HR.minLatamRows) throw new Error('HR da Mastersheet com só ' + latam.length + ' linha(s) — não sobrescrevi o RH');
    log.latam = latam.length;
    const iE = H.indexOf('Corporate E-mail');
    const latamEmails = {};
    latam.forEach(function (r) { const e = String(r[iE] || '').trim().toLowerCase(); if (e) latamEmails[e] = true; });

    // 3) NA ativos
    const na = naToRhRows_(naAll.filter(function (x) { return x.active; }), H, portalPrevGeo_(ss), log, latamEmails);
    log.naActive = na.length;

    // 4) grava só se mudou
    const vals = [H].concat(latam, na).map(function (r) { return r.map(portalCell_); });
    const hash = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(vals), Utilities.Charset.UTF_8));
    const sh = ss.getSheetByName(PORTAL_HR.hrTab) || ss.insertSheet(PORTAL_HR.hrTab);
    if (opts.force || hash !== props.getProperty(PORTAL_HR.hashKey) || sh.getLastRow() !== vals.length) {
      portalWriteBlock_(sh, vals);
      sh.setFrozenRows(1);
      props.setProperty(PORTAL_HR.hashKey, hash);
      log.wrote = true;
      try { CacheService.getScriptCache().remove('checkin_drivers_v3'); } catch (e) {}   // login do app vê a mudança já
    }
    props.setProperty(PORTAL_HR.syncedKey, String(Date.now()));

    // 5) base "Home" (Driver Base Location da Mastersheet) pra motorista NA ativo que ainda não tem base
    //    v5.99: + base "Home" que a própria sincronização criou com o endereço bagunçado → endereço limpo (1 vez)
    if (naReread || opts.forceNa) log.bases = portalSeedNaBases_(na, H, naRawAddrByEmail_(naAll), log);
  } catch (e) {
    log.notes.push('⚠ ' + e.message);
    Logger.log('[Portal RH] ⚠ sincronização falhou: ' + e);
  } finally {
    try { cache.remove('portal_hr_syncing'); } catch (e) {}
    log.ms = Date.now() - t0;
    if (ss) {
      try {
        const lg = portalLogSheet_(ss);
        // linha no Log só quando mudou algo ou deu aviso (⚠) — senão seria 1 linha por hora à toa
        if (log.wrote || log.bases || log.basesFixed || log.notes.some(function (n) { return n.indexOf('⚠') >= 0; })) {
          lg.appendRow([new Date(), log.latam, log.naActive, log.naRows, log.wrote ? 'sim' : 'não', log.geocoded, log.bases, log.ms, hrgCell_(log.notes.join(' · ').slice(0, 2000))]);
        }
      } catch (e) {}
    }
  }
  Logger.log('[Portal RH] ' + JSON.stringify(log));
  return log;
}

/**
 * Cria a base "Home" (casa da planilha dos EUA) de quem é NA ativo e ainda não tem nenhuma base. Retorna quantas.
 * v5.99: rawByEmail (e-mail → endereço CRU da planilha dos EUA): a base "Home" que a v5.98 criou com a célula
 * bagunçada (casa + FedEx + aeroporto…) ganha o endereço limpo e a coordenada nova, UMA vez — só se ainda for a
 * última linha daquele e-mail (trocar a base no app/admin cria linha nova → essa nunca é mexida) e ainda tiver
 * exatamente o texto cru. Célula com endereço "(Local)" fica como está (a base de hoje já caiu no endereço local,
 * onde o motorista está trabalhando). Quantas foram corrigidas → log.basesFixed.
 */
function portalSeedNaBases_(naRows, H, rawByEmail, log) {
  if (!naRows.length) return 0;
  const ix = function (h) { return H.indexOf(h); };
  const sheet = SpreadsheetApp.openById(CONFIG.spreadsheetId).getSheetByName(CONFIG.baseSheet);
  if (!sheet) return 0;
  const has = {}, lastOf = {};
  let data = [];
  if (sheet.getLastRow() > 1) {
    data = sheet.getRange(2, 1, sheet.getLastRow() - 1, Math.max(2, Math.min(9, sheet.getLastColumn()))).getValues();
    data.forEach(function (r, i) {
      const e = String(r[1] || '').trim().toLowerCase();
      if (e) { has[e] = true; lastOf[e] = i; }
    });
  }
  if (rawByEmail) {
    let fixed = 0;
    naRows.forEach(function (r) {
      const email = String(r[ix('Corporate E-mail')] || '').trim().toLowerCase();
      const lat = r[ix('Home Lat')], lng = r[ix('Home Lng')];
      const i = lastOf[email];
      if (!email || i == null || typeof lat !== 'number' || typeof lng !== 'number') return;
      const b = data[i];
      const raw = String(rawByEmail[email] || '').trim(), clean = String(r[ix('Full Adress')] || '').trim();
      const stored = String(b[4] == null ? '' : b[4]).trim();
      if (!NA_FIX_.baseNoteOld.test(String(b[8] == null ? '' : b[8])) || !raw || !clean || stored !== raw || stored === clean) return;
      if (/\(\s*local\s*\)/i.test(raw)) return;
      sheet.getRange(i + 2, 5, 1, 3).setValues([[clean, lat, lng]]);
      sheet.getRange(i + 2, 9).setValue(NA_FIX_.baseNote);
      invalidateDriverBaseCache_(email);
      fixed++;
    });
    if (log) { log.basesFixed = fixed; if (fixed) log.notes.push('base "Home" com endereço limpo: ' + fixed); }
  }
  const add = [];
  naRows.forEach(function (r) {
    const email = String(r[ix('Corporate E-mail')] || '').trim().toLowerCase();
    const lat = r[ix('Home Lat')], lng = r[ix('Home Lng')];
    if (!email || has[email] || typeof lat !== 'number' || typeof lng !== 'number') return;
    has[email] = true;
    add.push([new Date(), email, r[ix('Driver Full Name')], 'Home',
      r[ix('Full Adress')] || r[ix('City')] || '', lat, lng, r[ix('Country')],
      'v5.99: casa da planilha dos EUA (o motorista pode trocar no app)']);   // v5.99: endereço/coordenada já limpos
  });
  add.forEach(function (row) { sheet.appendRow(row); invalidateDriverBaseCache_(row[1]); });
  return add.length;
}

/** ▶ Gatilho (a cada 15 min). */
function syncPortalHr() { return syncPortalHr_({}); }

/** ▶ Rodar no editor quando quiser forçar (relê também a planilha dos EUA e reescreve o RH). */
function syncPortalHrNow() { return syncPortalHr_({ forceNa: true, force: true }); }

/**
 * ▶ Rodar no editor, 1 vez: cria a "Mastersheet RH — LATAM + NA" (na conta dona do script), sincroniza
 * e instala o gatilho de 15 min. Idempotente (rodar de novo só ressincroniza e reinstala o gatilho).
 * A partir daqui o portal lê o RH dela (com a Mastersheet como reserva automática).
 */
function setupPortalHr() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty(PORTAL_HR.naSourceKey)) props.setProperty(PORTAL_HR.naSourceKey, PORTAL_HR.naSourceDefault);
  const ss = portalHrSs_(true);
  const r = syncPortalHr_({ forceNa: true, force: true });
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'syncPortalHr') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('syncPortalHr').timeBased().everyMinutes(15).create();
  const msg = '[Portal RH] pronto: ' + ss.getUrl() + ' · LATAM ' + r.latam + ' · NA ativos ' + r.naActive +
              ' (cópia dos EUA: ' + r.naRows + ' linhas) · casas geocodificadas ' + r.geocoded + ' · bases criadas ' + r.bases +
              (r.notes && r.notes.length ? ' · ' + r.notes.join(' · ') : '') + ' · gatilho de 15 min instalado';
  Logger.log(msg);
  return msg;
}

/**
 * ▶ Rodar no editor (depois do setupPortalHr): leva a aba NA (cópia da planilha dos EUA) pra HR Global.
 * Ativos: ficha completa, Situation=Active, VID e local de mapeamento atualizados (a planilha dos EUA manda).
 * Inativos (Offboard/Resigned/Descoped/Backup): Situation=Inactive + motivo da saída em Feedback — é o que o
 * Plano 2027 mostra em "Inativos" / "Chamar de volta". Quem voltou (aparece ativo e também numa linha antiga
 * de saída) fica ATIVO. Depois geocodifica a casa (cidade) de quem ainda não tem. Pode rodar de novo.
 */
function importNaToHrGlobal() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const rows = naReadTab_(portalHrSs_(false));
    if (!rows.length) throw new Error('aba NA vazia — rode setupPortalHr() primeiro');
    const hg = hrGlobalSs_(false);
    hrgEnsureAll_(hg, [PORTAL_HR.vidHeader, 'Mapping Location']);
    const nm = function (s) { return normCountry_(String(s || '').replace(/\s+/g, ' ')); };
    const activeIds = {};
    rows.forEach(function (x) {
      if (!x.active) return;
      [x.v['Official Email'], x.v['Personal Email']].forEach(function (e) { if (e) activeIds['e:' + String(e).toLowerCase()] = true; });
      if (x.v['Driver Full Name']) activeIds['n:' + nm(x.v['Driver Full Name'])] = true;
    });
    const isActiveId = function (v) {
      return (v['Official Email'] && activeIds['e:' + v['Official Email'].toLowerCase()]) ||
             (v['Personal Email'] && activeIds['e:' + v['Personal Email'].toLowerCase()]) ||
             (v['Driver Full Name'] && activeIds['n:' + nm(v['Driver Full Name'])]);
    };
    const item = function (v, active) {
      const c = hrgCountry_(v['Country']) || hrgCountry_('US');
      // v5.99: cidade/estado/ZIP/endereço CORRIGIDOS; "fix" = o que as importações anteriores gravaram a partir da
      // célula crua — célula da HR Global que ainda tem exatamente esse valor é trocada pelo corrigido
      const cl = naCleanAddress_(v);
      let lcity = String(v['Home Location'] || '').trim(), lstate = '';
      const m = lcity.match(/^(.*?),\s*([A-Za-z][A-Za-z .]*)$/);
      if (m) { lcity = m[1].trim(); lstate = m[2].trim(); }
      const city = cl.city || lcity, state = cl.state || lstate, zip = cl.zip, addr = cl.home;
      const rawAddr = String(v['Home Address'] || '');
      let lzip = portalVid_(v['License Zip']).replace(/^(\d{5})-\d{4}$/, '$1');
      if (/^\d{3,4}$/.test(lzip)) lzip = ('00000' + lzip).slice(-5);
      const fix = { 'City': lcity, 'State / Province': lstate, 'Zip Code': [naLegacyZip_(v), lzip], 'Full Adress': rawAddr };
      const notes = ['Planilha dos EUA', active ? '' : v['Status'], v['Project'], v['Role'],
                     v['Mapping Location'] ? 'mapping ' + v['Mapping Location'] : '', v['License State'] ? 'DL ' + v['License State'] : '']
                    .filter(String).join(' · ');
      const o = {
        'Driver Full Name': portalName_(v['Driver Full Name']), 'Region': c.region, 'Country': c.name, 'Country Code': c.code,
        'Situation': active ? 'Active' : 'Inactive', 'Type': 'Driver', 'Program': HR_GLOBAL.program,
        'Corporate E-mail': String(v['Official Email'] || '').toLowerCase(), 'Personal E-mail': String(v['Personal Email'] || '').toLowerCase(),
        'Phone Number': v['Phone'] || '', 'State / Province': state, 'City': city, 'Zip Code': zip, 'Full Adress': addr,
        'Date of Birth': v['Date of Birth'] || '', 'Emergency Contact': v['Emergency Contact'] || '',
        'Preferred Language': 'en', 'Driver Notes': notes,
        'First Joining Date': v['Joining Date'] || '', 'Joining Date/Renovation Date': v['Joining Date'] || '',
        'End Date': active ? '' : (v['Offboarded Date'] || ''), 'Feedback': active ? '' : (v['Exit Reason'] || ''),
      };
      if (active) { o[PORTAL_HR.vidHeader] = portalVid_(v['VID']); o['Mapping Location'] = v['Mapping Location'] || ''; }
      return { url: '', v: o, fix: fix };
    };
    const act = rows.filter(function (x) { return x.active; }).map(function (x) { return item(x.v, true); });
    const ina = rows.filter(function (x) { return !x.active && !isActiveId(x.v); }).map(function (x) { return item(x.v, false); });
    const r1 = hrgMergeUsRows_(hg, act, 'NA Drivers sheet', { overwriteCols: ['Situation', PORTAL_HR.vidHeader, 'Mapping Location'], clearCols: ['End Date'] });
    // inativo só rebaixa ficha que veio das importações dos EUA; quem se cadastrou pelo formulário (2027) fica como está
    const r2 = hrgMergeUsRows_(hg, ina, 'NA Drivers sheet', { overwriteCols: ['Situation', 'End Date', 'Feedback'],
      overwriteIf: function (src) { return !/form/i.test(src) && /NA (Master Sheet|roster 2023|Drivers sheet)/i.test(src); } });
    // v5.99: endereço corrigido (cidade/estado/ZIP) → casa geocodificada de novo nessas linhas
    let regeo = 0;
    const fixedRows = (r1.fixed || []).concat(r2.fixed || []);
    if (fixedRows.length) {
      const allG = hrgEnsureAll_(hg), colG = hrgColMap_(allG.headers);
      fixedRows.forEach(function (n) {
        try { if (hrgGeocodeRowIfMissing_(allG.sheet, colG, n, true)) regeo++; } catch (e) { Logger.log('[HR Global] geocode linha ' + n + ' falhou: ' + e); }
      });
    }
    if (r1.added || r2.added) hrgRebuildViews_(hg);
    const g = hrgGeocodeHomes_(hg, { regions: ['NA'], includeInactive: true, max: 3000 });
    // v5.99: duplicata certa (mesmo nome sem acento/caixa/espaço + mesmo país) → junta numa ficha só
    let dd = null;
    try { dd = hrgDedupe_(hg, { byEmail: false }); } catch (e) { Logger.log('[HR Global] ⚠ dedupe falhou: ' + e); }
    const msg = '[HR Global] NA: ativos ' + r1.added + ' novo(s)/' + r1.filled + ' atualizado(s)/' + r1.same + ' iguais · inativos ' +
                r2.added + ' novo(s)/' + r2.filled + ' atualizado(s)/' + r2.same + ' iguais (' + (rows.length - act.length - ina.length) +
                ' linha(s) antiga(s) de quem voltou, ignoradas) · casas: ' + g.done + (g.notFound ? ', ' + g.notFound + ' não achada(s)' : '') +
                (g.remaining ? ', faltam ' + g.remaining + ' (rode de novo)' : '') +
                (fixedRows.length ? ' · endereço corrigido em ' + fixedRows.length + ' ficha(s) (' + regeo + ' casa(s) no mapa de novo)' : '') +
                (dd ? ' · duplicatas: ' + dd.removed + ' ficha(s) juntada(s)' + (dd.conflicts.length ? ', ' + dd.conflicts.length + ' pra conferir (rode previewDedupeHrGlobal)' : '') : '');
    Logger.log(msg);
    return msg;
  } finally { lock.releaseLock(); }
}
