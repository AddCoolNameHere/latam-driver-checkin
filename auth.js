/**
 * ============================================================
 * Aceolution LATAM — Auth Configuration
 * ============================================================
 *
 * ARQUIVO GERADO AUTOMATICAMENTE pelo painel admin-users.html.
 * NÃO EDITE MANUALMENTE — suas mudanças serão sobrescritas no
 * próximo commit feito pelo painel. Pra alterar, abra:
 *   admin-users.html (acesso restrito ao usuário "fuss")
 *
 * Última geração: 2026-12-04T19:14:03.786Z
 *
 * ⚠ NOTA DE SEGURANÇA:
 * Este é client-side ("teatro de segurança"): qualquer pessoa
 * com acesso ao GitHub Pages pode ver os hashes e tentar quebrá-los
 * por força bruta offline. Não use senhas reutilizadas em outros
 * serviços. Senhas longas e únicas mitigam o risco.
 *
 * ============================================================
 */

// ----------------------------------------------------------------
// LISTA DE USUÁRIOS
// ----------------------------------------------------------------
const USERS = [
  {
    username: "fuss",
    passwordHash: "20fc17a5b2949b22e408a7f0748a07c46833654638dd6f4ae744ba74c3af476a",
    fullName: "Fuss",
  },
  {
    username: "pankaj",
    passwordHash: "473dcd19b98e413a24dfda72e73960d02ba47f6319122285a8a00a6741f196ec",
    fullName: "Pankaj",
    pages: ["dashboard.html", "driver-profile.html", "disks.html", "recruitment.html", "country_scopes.html", "ops-map.html", "pmo.html", "ramp.html", "timesheet.html", "ar-divergencias-admin.html", "argentina_scenarios_presentation.html", "argentina_optimization_report.html", "roadmap.html"],
  },
  {
    username: "bia",
    passwordHash: "473dcd19b98e413a24dfda72e73960d02ba47f6319122285a8a00a6741f196ec",
    fullName: "Bia",
    pages: ["hr-global.html", "/2027/", "swap-review.html", "roadmap.html"],
  },
  {
    username: "lucas",
    passwordHash: "473dcd19b98e413a24dfda72e73960d02ba47f6319122285a8a00a6741f196ec",
    fullName: "Outro Lucas",
    pages: ["dashboard.html", "driver-profile.html", "recruitment.html", "hr-global.html", "/2027/", "country_scopes.html", "ops-map.html", "disks.html", "pmo.html", "ramp.html", "timesheet.html", "/cts-data/"],
    regions: ["Brazil", "Argentina", "Chile", "Colombia", "Mexico", "Peru"],
  },
  {
    username: "payroll",
    passwordHash: "946ef4dd0fb666f73883b6a3de531857d91e97769d540be3d5b2d2fec900606b",
    fullName: "Payroll",
    pages: ["ramp.html", "timesheet.html", "disks.html"],
  },
  {
    username: "reshma",
    passwordHash: "473dcd19b98e413a24dfda72e73960d02ba47f6319122285a8a00a6741f196ec",
    fullName: "Reshma",
    pages: ["dashboard.html", "driver-profile.html", "disks.html", "recruitment.html", "country_scopes.html", "ops-map.html", "pmo.html", "ramp.html", "timesheet.html", "ar-divergencias-admin.html"],
  },
  {
    username: "vicky",
    passwordHash: "473dcd19b98e413a24dfda72e73960d02ba47f6319122285a8a00a6741f196ec",
    fullName: "Vicky",
    pages: ["dashboard.html", "driver-profile.html", "disks.html", "recruitment.html", "country_scopes.html", "ops-map.html", "pmo.html", "ramp.html", "timesheet.html", "ar-divergencias-admin.html", "argentina_scenarios_presentation.html", "argentina_optimization_report.html"],
  },
  {
    username: "david",
    passwordHash: "f721392da397e18c7d905cb0bb6ae35193020633c414d32d87ed6b759dedadee",
    fullName: "David",
    pages: ["dashboard.html", "driver-profile.html", "recruitment.html", "hr-global.html", "/2027/", "country_scopes.html", "ops-map.html", "disks.html", "pmo.html", "ramp.html", "timesheet.html"],
    regions: ["Brazil", "Argentina", "Chile", "Colombia", "Mexico", "Peru"],
  },
  {
    username: "eduardo",
    passwordHash: "473dcd19b98e413a24dfda72e73960d02ba47f6319122285a8a00a6741f196ec",
    fullName: "Eduardo",
    pages: ["dashboard.html", "driver-profile.html", "recruitment.html", "hr-global.html", "/2027/", "country_scopes.html", "ops-map.html", "disks.html", "pmo.html", "ramp.html", "timesheet.html"],
  },
  {
    username: "cts",
    passwordHash: "a73fb77396683238680d5b39601a6bbff657eebde8a5cf7805403300fcf8c49a",
    fullName: "CTS",
    pages: ["ops-map.html"],
  },
  {
    username: "prabjeet",
    passwordHash: "0aa74c71fb0eb08bd4bf0e725dced07e22e2e57e715333b212252e3f00827d8d",
    fullName: "Prabjeet Trehan",
    pages: ["dashboard.html", "driver-profile.html", "recruitment.html", "hr-global.html", "/2027/", "ops-map.html", "disks.html", "financial-report.html", "timesheet.html", "/cts-data/"],
    regions: ["United States", "Canada"],
  },
  {
    username: "pavitra.ram",
    passwordHash: "c81220f7407f32253f9c2e42048d1dd62e757468dca467f407426e4529553deb",
    fullName: "Pavitra Ramaswamy",
    pages: ["dashboard.html", "driver-profile.html", "recruitment.html", "hr-global.html", "/2027/", "country_scopes.html", "ops-map.html", "disks.html", "timesheet.html", "/cts-data/"],
    regions: ["United States", "Canada"],
  },
  {
    username: "vick.singh",
    passwordHash: "f70882b0f859b3c3f2ba391845503e38e38a921e6e67ecfed8e311c7ee33b48a",
    fullName: "SUKHPREET SINGH",
    pages: ["hr-global.html", "/2027/"],
  },
];

// ----------------------------------------------------------------
// USUÁRIOS COM PRIVILÉGIO ADMIN
// (veem o botão ⚙ Admin no dashboard e seções restritas)
// ----------------------------------------------------------------
const ADMIN_USERNAMES = ["fuss", "vick.singh", "bia"];

// ----------------------------------------------------------------
// HELPER: SHA-256 hash (compatível com browser moderno)
// ----------------------------------------------------------------
async function sha256(text) {
  const buffer = new TextEncoder().encode(text);
  const hashBuf = await crypto.subtle.digest('SHA-256', buffer);
  return Array.from(new Uint8Array(hashBuf))
    .map(b => b.toString(16).padStart(2, '0'))
    .join('');
}

// ----------------------------------------------------------------
// HELPER: validar credenciais
// Retorna o objeto user em caso de sucesso, null em falha.
// ----------------------------------------------------------------
async function validateLogin(username, password) {
  if (!username || !password) return null;
  const passwordHash = await sha256(password);
  const u = (username || '').trim().toLowerCase();
  return USERS.find(x =>
    x.username.toLowerCase() === u && x.passwordHash === passwordHash
  ) || null;
}

// ----------------------------------------------------------------
// HELPER: checa se um username tem privilégio admin
// ----------------------------------------------------------------
function isAdmin(username) {
  if (!username) return false;
  return ADMIN_USERNAMES.indexOf(String(username).toLowerCase()) >= 0;
}

// ----------------------------------------------------------------
// HELPER: páginas permitidas pra um usuário restrito (cargo de página única)
// Retorna array de filenames (lowercase) ou null se o user tem acesso normal.
// Pra ADMIN, pages = páginas EXTRAS de super admin (ex.: "/2027/"), não restrição (common.js/sv-shell).
// ----------------------------------------------------------------
function userPages(username) {
  if (!username) return null;
  const u = USERS.find(x => x.username.toLowerCase() === String(username).toLowerCase());
  return (u && Array.isArray(u.pages) && u.pages.length)
    ? u.pages.map(p => String(p).toLowerCase())
    : null;
}

// ----------------------------------------------------------------
// HELPER: países que o usuário vê (região). Array de nomes de país ou null = vê todos.
// Não é segurança: só tira do mapa/listas os países que a pessoa não usa (common.js).
// ----------------------------------------------------------------
function userRegions(username) {
  if (!username) return null;
  const u = USERS.find(x => x.username.toLowerCase() === String(username).toLowerCase());
  return (u && Array.isArray(u.regions) && u.regions.length) ? u.regions.slice() : null;
}

// ----------------------------------------------------------------
// SESSION: SSO cross-page via localStorage (8h TTL)
// ----------------------------------------------------------------
const SESSION_KEY = 'aceolution_latam_session';
const SESSION_TTL_HOURS = 8;

function saveSession(user) {
  if (!user || !user.username) return;
  try {
    localStorage.setItem(SESSION_KEY, JSON.stringify({
      username: user.username,
      fullName: user.fullName || user.username,
      expiresAt: Date.now() + SESSION_TTL_HOURS * 3600 * 1000,
    }));
  } catch (e) { /* localStorage indisponível */ }
}

// Retorna {username, fullName} se sessão válida, null caso contrário.
// Re-valida que o user ainda existe em USERS (caso auth.js tenha mudado).
function loadSession() {
  try {
    const raw = localStorage.getItem(SESSION_KEY);
    if (!raw) return null;
    const s = JSON.parse(raw);
    if (!s || !s.username || !s.expiresAt || Date.now() > s.expiresAt) {
      localStorage.removeItem(SESSION_KEY);
      return null;
    }
    const u = USERS.find(x => x.username.toLowerCase() === String(s.username).toLowerCase());
    return u ? { username: u.username, fullName: u.fullName } : null;
  } catch (e) { return null; }
}

function clearSession() {
  try { localStorage.removeItem(SESSION_KEY); } catch (e) {}
}
