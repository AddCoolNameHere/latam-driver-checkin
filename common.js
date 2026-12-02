/**
 * ============================================================
 * Aceolution LATAM — Common helpers
 * ============================================================
 *
 * Funções compartilhadas entre todas as páginas. Reduz duplicação
 * de login screen, topbar e fetch caching.
 *
 * Exporta no escopo global:
 *   - cachedFetch(url, ttlSec, opts)  →  GET com cache em localStorage
 *   - clearDataCache(prefix?)         →  invalida cache (tudo ou por prefix)
 *   - injectLogin(opts)               →  renderiza tela de login + auto-login
 *   - injectTopbar(opts)              →  renderiza topbar com user pill + ações
 *
 * Depende: auth.js (validateLogin, saveSession, loadSession, clearSession,
 *          isAdmin) + theme.css (estilos .login-screen, .topbar etc).
 * ============================================================
 */

// =============================================================
// 1) FETCH COM CACHE LOCAL
// =============================================================
const AC_CACHE_PREFIX = 'AC_CACHE_';

/**
 * GET com cache em localStorage.
 *
 * @param {string} url - URL completa (já com query params)
 * @param {number} ttlSec - TTL em segundos (300 = 5min)
 * @param {object} [opts]
 * @param {boolean} [opts.forceRefresh] - ignora cache e refaz fetch
 * @param {number} [opts.timeoutMs] - aborta o fetch após N ms (default sem timeout)
 * @returns {Promise<object>} - resposta JSON; tem flag `_fromCache: true` se veio do cache
 */
async function cachedFetch(url, ttlSec, opts) {
  opts = opts || {};
  const key = AC_CACHE_PREFIX + url;

  if (!opts.forceRefresh) {
    try {
      const raw = localStorage.getItem(key);
      if (raw) {
        const c = JSON.parse(raw);
        if (c && c.expiresAt > Date.now() && c.data) {
          c.data._fromCache = true;
          return c.data;
        }
      }
    } catch (e) { /* ignore */ }
  } else {
    try { localStorage.removeItem(key); } catch (e) {}
  }

  // Fetch (com timeout opcional via AbortController)
  let res;
  try {
    if (opts.timeoutMs && typeof AbortController !== 'undefined') {
      const ctrl = new AbortController();
      const timer = setTimeout(() => ctrl.abort(), opts.timeoutMs);
      try {
        res = await fetch(url, { signal: ctrl.signal }).then(r => r.json());
      } finally {
        clearTimeout(timer);
      }
    } else {
      res = await fetch(url).then(r => r.json());
    }
  } catch (err) {
    // staleOnError: se a busca falhou (timeout/rede), devolve o ÚLTIMO cache salvo
    // (mesmo VENCIDO) marcado com _stale:true, em vez de quebrar. Evita tela vazia.
    if (opts.staleOnError) {
      try {
        const rawOld = localStorage.getItem(key);
        if (rawOld) {
          const old = JSON.parse(rawOld);
          if (old && old.data) {
            old.data._fromCache = true;
            old.data._stale = true;
            return old.data;
          }
        }
      } catch (e) { /* sem cache pra cair — segue pro throw */ }
    }
    throw err;
  }

  // Só faz cache de respostas success — não cacheia erros
  if (res && res.success !== false) {
    try {
      localStorage.setItem(key, JSON.stringify({
        data: res,
        expiresAt: Date.now() + ttlSec * 1000,
      }));
    } catch (e) {
      clearDataCache();
      try {
        localStorage.setItem(key, JSON.stringify({
          data: res,
          expiresAt: Date.now() + ttlSec * 1000,
        }));
      } catch (e2) { /* desisto */ }
    }
  }
  return res;
}

/** Limpa todas as entradas de cache (ou por prefix opcional adicional) */
function clearDataCache(extraPrefix) {
  try {
    const keys = [];
    for (let i = 0; i < localStorage.length; i++) {
      const k = localStorage.key(i);
      if (!k || !k.startsWith(AC_CACHE_PREFIX)) continue;
      if (extraPrefix && !k.includes(extraPrefix)) continue;
      keys.push(k);
    }
    keys.forEach(k => localStorage.removeItem(k));
  } catch (e) { /* ignore */ }
}


// =============================================================
// 2) LOGIN SCREEN
// =============================================================
const ACE_LOGIN_I18N = {
  pt: { user: 'Usuário', pass: 'Senha', submit: 'Entrar', checking: 'Verificando…',
        empty: 'Preencha usuário e senha', invalid: 'Usuário ou senha inválidos',
        generic: 'Erro ao fazer login',
        kicker: 'Street View · LATAM', headline: 'A operação inteira, <span>num lugar só.</span>',
        tagline: 'Frota, mapeamento, folha e finanças dos seis países — com os dados da Mastersheet e da CTS.',
        legal: 'Acesso restrito ao time Aceolution. Sessão válida por 8 horas.',
        request: 'Não tem usuário?', requestLink: 'Solicitar acesso' },
  es: { user: 'Usuario', pass: 'Contraseña', submit: 'Entrar', checking: 'Verificando…',
        empty: 'Complete usuario y contraseña', invalid: 'Usuario o contraseña inválidos',
        generic: 'Error al iniciar sesión',
        kicker: 'Street View · LATAM', headline: 'Toda la operación, <span>en un solo lugar.</span>',
        tagline: 'Flota, mapeo, nómina y finanzas de los seis países — con los datos de la Mastersheet y de CTS.',
        legal: 'Acceso restringido al equipo Aceolution. Sesión válida por 8 horas.',
        request: '¿No tienes usuario?', requestLink: 'Solicitar acceso' },
  en: { user: 'Username', pass: 'Password', submit: 'Sign in', checking: 'Verifying…',
        empty: 'Enter username and password', invalid: 'Invalid username or password',
        generic: 'Login error',
        kicker: 'Street View · LATAM', headline: 'Your whole operation, <span>in one place.</span>',
        tagline: 'Fleet, mapping, payroll and finance across six countries — powered by the Mastersheet and CTS data.',
        legal: 'Restricted to the Aceolution team. Sessions last 8 hours.',
        request: 'No account yet?', requestLink: 'Request access' },
};

/**
 * v6.04: o auth.js fica até 4h no cache do navegador (Cloudflare manda max-age=14400) e o ?v= das
 * páginas não muda quando o painel de usuários publica. Resultado: quem acabou de ganhar acesso
 * (ou conta nova aprovada, ou senha trocada) era barrado por horas com o auth.js velho.
 * Quando alguém é barrado ou o login falha, busca o auth.js fresco UMA vez por página e atualiza
 * USERS/ADMIN_USERNAMES no lugar (os helpers do auth.js leem esses arrays pelo nome).
 * Resolve true se mudou alguma coisa. Avisa a sidebar com o evento 'ace:auth-updated' e regrava a
 * cópia do cache (mesma URL do <script>), pra próxima página já carregar o auth.js publicado.
 * As regiões (_svRegionMemo) NÃO são zeradas aqui: quem chama antes do onSuccess usa aceForgetRegions();
 * página que já começou fica com as regiões com que começou (senão chips/filtros se misturam).
 */
function aceForgetRegions() {
  try { _svRegionMemo = { user: undefined, keys: null }; } catch (e) { /* ainda não declarado */ }
}
let _aceAuthRefreshP = null;
function aceRefreshAuth() {
  if (_aceAuthRefreshP) return _aceAuthRefreshP;
  _aceAuthRefreshP = (async () => {
    try {
      if (typeof USERS === 'undefined' || !Array.isArray(USERS)) return false;
      const tag = Array.from(document.scripts).find(el => /(^|\/)auth\.js(\?|$)/.test(el.getAttribute('src') || ''));
      const base = tag ? tag.src.split('?')[0] : (location.origin + '/auth.js');
      const ctl = (typeof AbortController === 'function') ? new AbortController() : null;
      const timer = ctl ? setTimeout(() => ctl.abort(), 6000) : null;   // rede travada não segura a página
      let r;
      try { r = await fetch(base + '?fresh=' + Date.now(), { cache: 'no-store', signal: ctl ? ctl.signal : undefined }); }
      finally { if (timer) clearTimeout(timer); }
      if (!r.ok) return false;
      const txt = await r.text();
      // Roda o auth.js num escopo isolado (mesmo arquivo que a página já carregou) e pega só os dados.
      const fresh = new Function(txt + '\n;return { users: USERS, admins: (typeof ADMIN_USERNAMES !== "undefined") ? ADMIN_USERNAMES : null };')();
      if (!fresh || !Array.isArray(fresh.users) || !fresh.users.length) return false;
      const hasAdmins = typeof ADMIN_USERNAMES !== 'undefined' && Array.isArray(ADMIN_USERNAMES) && Array.isArray(fresh.admins);
      const before = JSON.stringify([USERS, hasAdmins ? ADMIN_USERNAMES : null]);
      const after = JSON.stringify([fresh.users, hasAdmins ? fresh.admins : null]);
      if (before === after) return false;
      USERS.splice(0, USERS.length, ...fresh.users);
      if (hasAdmins) ADMIN_USERNAMES.splice(0, ADMIN_USERNAMES.length, ...fresh.admins);
      // Regrava o cache da URL do <script> (?v=...) — as próximas páginas já vêm com o publicado.
      if (tag) { try { fetch(tag.src, { cache: 'reload' }).catch(() => {}); } catch (e) { /* best effort */ } }
      console.log('[Auth] auth.js do cache estava velho — atualizado com o publicado');
      try { window.dispatchEvent(new Event('ace:auth-updated')); } catch (e) { /* sem sidebar */ }
      return true;
    } catch (e) {
      console.warn('[Auth] não deu pra buscar o auth.js atualizado:', e && e.message);
      return false;
    }
  })();
  return _aceAuthRefreshP;
}

/**
 * Renderiza tela de login fullscreen e wireia o handler de submit.
 * Auto-loga se já tiver sessão válida.
 *
 * @param {object} opts
 * @param {string} opts.title - Título da tela (ex: 'Admin Hub')
 * @param {string} [opts.sub] - Subtítulo opcional
 * @param {function} opts.onSuccess - callback(user) — chamado quando logado com sucesso
 * @param {string} [opts.lang] - 'pt' | 'es' | 'en' (default 'pt')
 * @param {string} [opts.superAdminGate] - se setado, só esse username (lowercase) passa
 * @param {boolean} [opts.adminGate] - se true, só usuários em ADMIN_USERNAMES (isAdmin) passam
 */
function injectLogin(opts) {
  const lang = opts.lang || 'pt';
  const i18n = ACE_LOGIN_I18N[lang] || ACE_LOGIN_I18N.pt;

  // Arquivo da página atual (ex: 'ops-map.html') — base do gate por página.
  // opts.pageId: id da página na allowlist quando não é um arquivo da raiz (ex.: '2027/' →
  // latamace.com/2027/, que senão viraria 'index.html' e colidiria com o index da raiz)
  function currentPageFile() {
    if (opts.pageId) return String(opts.pageId).toLowerCase();
    const f = (location.pathname.split('/').pop() || '').toLowerCase();
    return f || 'index.html';
  }
  // Página "casa" de um usuário restrito (cargo de página única): a 1ª da allowlist.
  // v6.03: pra ADMIN, pages[] são páginas EXTRAS (ex.: '/2027/'), não restrição.
  function adminUser(username) { return (typeof isAdmin === 'function') && isAdmin(String(username || '').toLowerCase()); }
  function restrictedHome(username) {
    if (adminUser(username)) return null;
    const allow = (typeof userPages === 'function') ? userPages(username) : null;
    return (allow && allow.length) ? allow[0] : null;
  }

  // Gate de acesso. Ordem: usuário restrito a páginas (cargo "ops-only" etc.) > superAdminGate
  // > adminGate > livre. O cargo restrito SOBREPÕE os tiers: só passa nas páginas da allowlist.
  // Admin com pages[] (v6.03) = páginas extras de super admin: passa nelas E em tudo do nível admin.
  function gatePasses(username) {
    const u = String(username || '').toLowerCase();
    const allow = (typeof userPages === 'function') ? userPages(u) : null;
    if (allow && !adminUser(u)) return allow.indexOf(currentPageFile()) >= 0;
    if (allow && allow.indexOf(currentPageFile()) >= 0) return true;
    if (opts.superAdminGate) return u === String(opts.superAdminGate).toLowerCase();
    if (opts.adminGate) return (typeof isAdmin === 'function') && isAdmin(u);
    return true;
  }
  const GATE_DENIED = {
    pt: 'Acesso restrito a administradores',
    es: 'Acceso restringido a administradores',
    en: 'Restricted to administrators',
  };
  // v6.04: páginas de super admin (Plano 2027, HR Global, Roadmap) também abrem pra quem foi
  // liberado no painel de usuários — a mensagem diz isso em vez de "só super admin".
  const SUPER_DENIED = {
    pt: 'Você não tem acesso a esta página — peça pro admin liberar pra você',
    es: 'No tenés acceso a esta página — pedile al admin que te la habilite',
    en: 'You don\'t have access to this page — ask the admin to grant it to you',
  };
  const deniedMsg = opts.superAdminGate ? (SUPER_DENIED[lang] || SUPER_DENIED.pt) : (GATE_DENIED[lang] || GATE_DENIED.pt);

  function homeUrl(home) { return (home.charAt(0) === '/' || /^https?:/.test(home)) ? home : '/' + home; }
  let appStarted = false;   // onSuccess já rodou nesta página

  // v6.04: entrou com o auth.js do cache → confere em segundo plano se ele está em dia. Mudou: a
  // sidebar se refaz (evento 'ace:auth-updated'); se o acesso a ESTA página foi tirado (ou o usuário
  // foi removido), manda pra página dele / reabre o login. Sem reload aqui: o reload pegaria o
  // auth.js velho do cache de novo.
  function userExists(username) {
    const u = String(username || '').toLowerCase();
    return (typeof USERS !== 'undefined') && Array.isArray(USERS) && USERS.some(x => String(x.username).toLowerCase() === u);
  }
  function recheckInBackground(username) {
    aceRefreshAuth().then((changed) => {
      if (!changed) return;
      // Decide pelo auth.js publicado — não pela sessão: com o armazenamento do navegador bloqueado
      // a sessão nunca existe e isso viraria um ciclo de login.
      const exists = userExists(username);
      if (exists && gatePasses(username)) return;
      const home = exists ? restrictedHome(username) : null;
      if (home && home !== currentPageFile()) { location.replace(homeUrl(home)); return; }
      if (!document.querySelector('.ac-login-screen')) renderLoginScreen();
    });
  }

  // Sessão válida → entra (se passar do gate).
  function withSession(saved) {
    if (gatePasses(saved.username)) {
      appStarted = true;
      Promise.resolve().then(() => opts.onSuccess(saved));
      recheckInBackground(saved.username);
      return;
    }
    // v6.04: barrado com sessão → pode ser o auth.js velho no cache (acesso recém-liberado).
    // Busca o publicado e decide de novo; só então manda pra página dele / mostra o login.
    aceRefreshAuth().then((changed) => {
      if (changed) aceForgetRegions();
      const s = changed ? ((typeof loadSession === 'function') ? loadSession() : null) : saved;
      if (s && changed && gatePasses(s.username)) { appStarted = true; opts.onSuccess(s); return; }
      // Usuário restrito logado fora do seu escopo → manda pra página dele (sem travar numa tela inútil).
      const home = s ? restrictedHome(s.username) : null;
      if (home && home !== currentPageFile()) { location.replace(homeUrl(home)); return; }
      renderLoginScreen();
    });
  }
  // Sessão salva (não vencida) cujo usuário o auth.js carregado não conhece.
  function unknownSessionUser() {
    try {
      const raw = JSON.parse(localStorage.getItem(typeof SESSION_KEY !== 'undefined' ? SESSION_KEY : 'aceolution_latam_session') || 'null');
      return (raw && raw.username && raw.expiresAt && Date.now() < raw.expiresAt) ? String(raw.username) : null;
    } catch (e) { return null; }
  }

  // Auto-login se sessão válida (e passa do gate se aplicável)
  const saved = (typeof loadSession === 'function') ? loadSession() : null;
  if (saved) { withSession(saved); return; }
  // v6.04: conta recém-aprovada com o auth.js velho no cache → a sessão "some" em toda página nova.
  // Busca o publicado antes de pedir a senha de novo.
  if (unknownSessionUser()) {
    aceRefreshAuth().then((changed) => {
      if (changed) aceForgetRegions();
      const s = changed ? ((typeof loadSession === 'function') ? loadSession() : null) : null;
      if (s) withSession(s); else renderLoginScreen();
    });
    return;
  }
  renderLoginScreen();

  function renderLoginScreen() {
    // Cria o DOM
    const screen = document.createElement('div');
    screen.className = 'ac-login-screen';
    screen.innerHTML = `
      <aside class="ac-login-aside" aria-hidden="true">
        <img src="/aceolution-globe-hd.png" alt="" class="ac-login-globe">
        <img src="https://aceolution.com/img/logo2.png" alt="" class="ac-login-aside-logo">
        <div class="ac-login-quote">
          <div class="ac-login-kicker"><i></i>${i18n.kicker}</div>
          <div class="ac-login-headline">${i18n.headline}</div>
          <div class="ac-login-tagline">${i18n.tagline}</div>
        </div>
        <div class="ac-login-aside-foot">© ${new Date().getFullYear()} Aceolution do Brasil</div>
      </aside>
      <div class="ac-login-main">
        <div class="ac-login-card">
          <img src="https://aceolution.com/img/logo2.png" alt="Aceolution" class="ac-login-logo">
          <div class="ac-login-title">${escapeHtml(opts.title || 'Aceolution LATAM')}</div>
          <div class="ac-login-sub">${escapeHtml(opts.sub || '')}</div>
          <form>
            <label for="ac-login-user">${i18n.user}</label>
            <input type="text" id="ac-login-user" required autofocus autocomplete="username">
            <label for="ac-login-pass">${i18n.pass}</label>
            <input type="password" id="ac-login-pass" required autocomplete="current-password">
            <button type="submit" class="ac-login-btn">${i18n.submit}</button>
            <div class="ac-login-error"></div>
          </form>
          <div class="ac-login-request">${i18n.request} <a href="/request-access.html?lang=${lang}">${i18n.requestLink} →</a></div>
          <div class="ac-login-legal">${i18n.legal}</div>
        </div>
      </div>
    `;
    document.body.appendChild(screen);

    const form = screen.querySelector('form');
    const userEl = screen.querySelector('#ac-login-user');
    const passEl = screen.querySelector('#ac-login-pass');
    const btn = screen.querySelector('.ac-login-btn');
    const err = screen.querySelector('.ac-login-error');

    form.addEventListener('submit', async (e) => {
      e.preventDefault();
      const u = userEl.value.trim().toLowerCase();
      const p = passEl.value;
      err.textContent = '';
      err.classList.remove('visible');
      if (!u || !p) {
        err.textContent = i18n.empty;
        err.classList.add('visible');
        return;
      }
      btn.disabled = true; btn.textContent = i18n.checking;
      try {
        let user = await validateLogin(u, p);
        // v6.04: conta recém-aprovada / senha nova / página recém-liberada com o auth.js velho no cache
        if (!user || !gatePasses(user.username)) {
          if (await aceRefreshAuth()) {
            if (!appStarted) aceForgetRegions();
            user = await validateLogin(u, p);
          }
        }
        if (!user) {
          await new Promise(r => setTimeout(r, 350));
          err.textContent = i18n.invalid;
          err.classList.add('visible');
          passEl.value = '';
          passEl.focus();
          btn.disabled = false; btn.textContent = i18n.submit;
          return;
        }
        // Gate de acesso (cargo restrito / super admin / admin)
        if (!gatePasses(user.username)) {
          // Cargo restrito a páginas: credencial válida, mas página fora do escopo → leva pra página dele.
          const home = restrictedHome(user.username);
          if (home && home !== currentPageFile()) {
            saveSession(user);
            location.replace(homeUrl(home));
            return;
          }
          err.textContent = deniedMsg;
          err.classList.add('visible');
          btn.disabled = false; btn.textContent = i18n.submit;
          return;
        }
        saveSession(user);
        screen.remove();
        // Login reaberto por cima da página já iniciada (recheck tirou o acesso) → recomeça limpo.
        // Só recarrega se a sessão gravou (armazenamento bloqueado: o reload voltaria pro login).
        if (appStarted) {
          if (typeof loadSession === 'function' && loadSession()) location.reload();
          return;
        }
        appStarted = true;
        opts.onSuccess(user);
        recheckInBackground(user.username);
      } catch (e2) {
        err.textContent = i18n.generic + ' — ' + e2.message;
        err.classList.add('visible');
        btn.disabled = false; btn.textContent = i18n.submit;
      }
    });
  }
}

/**
 * Loga out do user atual e recarrega a página (cleanup mais simples).
 * Limpa também cache de dados.
 */
function aceLogout(confirmText) {
  if (confirmText && !confirm(confirmText)) return;
  try { clearSession(); } catch (e) {}
  clearDataCache();
  if (typeof removeThemeToggle === 'function') removeThemeToggle();
  location.reload();
}


// =============================================================
// 3) TOPBAR
// =============================================================
const ACE_TOPBAR_I18N = {
  pt: { logout: 'Sair', confirmLogout: 'Sair?', back: '← Hub', refresh: 'Atualizar' },
  es: { logout: 'Salir', confirmLogout: '¿Salir?', back: '← Hub', refresh: 'Actualizar' },
  en: { logout: 'Sign out', confirmLogout: 'Sign out?', back: '← Hub', refresh: 'Refresh' },
};

/**
 * Renderiza o topbar. Cria o elemento e injeta no início do body
 * (ou em opts.mount se passado).
 *
 * @param {object} opts
 * @param {string} opts.region - texto da region (ex: 'LATAM · DASHBOARD')
 * @param {object} opts.user - { username, fullName }
 * @param {boolean} [opts.showBack=true] - mostra link "← Hub"
 * @param {boolean} [opts.showLangSwitch=false] - mostra PT/ES/EN
 * @param {string} [opts.lang='pt'] - idioma corrente
 * @param {function} [opts.onLangChange] - callback(lang)
 * @param {function} [opts.onRefresh] - se setado, mostra botão ⟳ que chama essa fn (refresh manual)
 * @param {Array} [opts.extras] - [{ html, onClick, className }] botões extras antes do user pill
 * @param {HTMLElement} [opts.mount] - elemento alvo (default: prepend no body)
 * @returns {HTMLElement} — o nó do topbar
 */
function injectTopbar(opts) {
  const lang = opts.lang || 'pt';
  // dez/2026: muda junto com o PT/ES/EN do topbar (antes o "Sair?" ficava na língua do carregamento).
  let i18n = ACE_TOPBAR_I18N[lang] || ACE_TOPBAR_I18N.pt;
  const showBack = opts.showBack !== false;
  const showLang = opts.showLangSwitch === true;

  const initials = (opts.user && opts.user.fullName)
    ? opts.user.fullName.split(' ').map(s => s[0] || '').slice(0, 2).join('').toUpperCase()
    : '?';

  const topbar = document.createElement('header');
  topbar.className = 'ac-topbar';
  topbar.innerHTML = `
    <div class="ac-brand">
      <img src="https://aceolution.com/img/logo2.png" alt="Aceolution" class="ac-brand-logo">
      <div class="ac-brand-divider"></div>
      <span class="ac-brand-region"></span>
    </div>
    <div class="ac-topbar-right">
      ${showLang ? `<div class="ac-lang-switch">
        <button type="button" data-lang="pt">PT</button>
        <button type="button" data-lang="es">ES</button>
        <button type="button" data-lang="en">EN</button>
      </div>` : ''}
      ${showBack ? `<a class="ac-back-link" href="admin.html">${escapeHtml(i18n.back)}</a>` : ''}
      <span class="ac-extras-slot"></span>
      <div class="ac-user-pill">
        <div class="ac-user-avatar"></div>
        <span class="ac-user-name"></span>
      </div>
      <button type="button" class="ac-logout-btn"></button>
    </div>
  `;

  // Fill in dynamic content
  topbar.querySelector('.ac-brand-region').textContent = opts.region || '';
  topbar.querySelector('.ac-user-avatar').textContent = initials;
  topbar.querySelector('.ac-user-name').textContent = (opts.user && opts.user.fullName) || '—';
  topbar.querySelector('.ac-logout-btn').textContent = i18n.logout;

  // Wire logout
  topbar.querySelector('.ac-logout-btn').addEventListener('click', () => {
    aceLogout(i18n.confirmLogout);
  });

  // Lang switch
  if (showLang && opts.onLangChange) {
    const langButtons = topbar.querySelectorAll('.ac-lang-switch button');
    langButtons.forEach(b => {
      if (b.dataset.lang === lang) b.classList.add('active');
      b.addEventListener('click', () => {
        const newLang = b.dataset.lang;
        langButtons.forEach(x => x.classList.toggle('active', x.dataset.lang === newLang));
        i18n = ACE_TOPBAR_I18N[newLang] || ACE_TOPBAR_I18N.pt;
        const lo = topbar.querySelector('.ac-logout-btn');
        if (lo) lo.textContent = i18n.logout;
        const bk = topbar.querySelector('.ac-back-link');
        if (bk) bk.textContent = i18n.back;
        const rf = topbar.querySelector('.ac-refresh-btn');
        if (rf) { rf.title = i18n.refresh; rf.setAttribute('aria-label', i18n.refresh); }
        opts.onLangChange(newLang);
      });
    });
  }

  // Extras
  const extrasSlot = topbar.querySelector('.ac-extras-slot');

  // Botão de refresh (opcional) — recarrega os dados da página sob demanda.
  // Fica antes dos extras pra ter posição consistente entre páginas.
  if (typeof opts.onRefresh === 'function') {
    const rbtn = document.createElement('button');
    rbtn.type = 'button';
    rbtn.className = 'ac-topbar-btn ac-refresh-btn';
    rbtn.innerHTML = '⟳';
    rbtn.title = i18n.refresh;
    rbtn.setAttribute('aria-label', i18n.refresh);
    rbtn.addEventListener('click', () => opts.onRefresh());
    extrasSlot.appendChild(rbtn);
  }

  if (Array.isArray(opts.extras)) {
    opts.extras.forEach(ext => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'ac-topbar-btn' + (ext.className ? ' ' + ext.className : '');
      btn.innerHTML = ext.html || '';
      if (ext.onClick) btn.addEventListener('click', ext.onClick);
      extrasSlot.appendChild(btn);
    });
  }

  // Mount
  const target = opts.mount || document.body;
  if (target === document.body) {
    target.insertBefore(topbar, target.firstChild);
  } else {
    target.appendChild(topbar);
  }
  return topbar;
}


// =============================================================
// 4) REGIÃO POR USUÁRIO (v6.00)
// =============================================================
// Cada usuário pode ter `regions` no auth.js (países, nome canônico em inglês),
// definido pelo super admin no admin-users.html (ou ao aprovar uma solicitação
// de acesso do request-access.html). Vazio/ausente = vê todos os países.
// NÃO é segurança (o backend manda tudo): é só pra não encher o mapa e as listas
// de quem trabalha com poucos países.
//
// Uso nas páginas:
//   svFilterByRegion(lista, d => d.country)  → tira o que não é da região
//   svCountryAllowed('México')               → true/false (aceita alias/acento)
//   svAllowedCountries()                     → null (todos) ou ['brazil', ...] (chaves)
//   svRegionNoteHtml(lang)                   → aviso "Mostrando só: Brasil, Argentina" ('' sem região)
const SV_COUNTRIES = [
  { name: 'Brazil',        group: 'LATAM', label: { pt: 'Brasil',         es: 'Brasil',         en: 'Brazil' } },
  { name: 'Argentina',     group: 'LATAM', label: { pt: 'Argentina',      es: 'Argentina',      en: 'Argentina' } },
  { name: 'Chile',         group: 'LATAM', label: { pt: 'Chile',          es: 'Chile',          en: 'Chile' } },
  { name: 'Colombia',      group: 'LATAM', label: { pt: 'Colômbia',       es: 'Colombia',       en: 'Colombia' } },
  { name: 'Mexico',        group: 'LATAM', label: { pt: 'México',         es: 'México',         en: 'Mexico' } },
  { name: 'Peru',          group: 'LATAM', label: { pt: 'Peru',           es: 'Perú',           en: 'Peru' } },
  { name: 'United States', group: 'NA',    label: { pt: 'Estados Unidos', es: 'Estados Unidos', en: 'United States' } },
  { name: 'Canada',        group: 'NA',    label: { pt: 'Canadá',         es: 'Canadá',         en: 'Canada' } },
];
const SV_REGION_GROUPS = {
  LATAM: { label: { pt: 'LATAM', es: 'LATAM', en: 'LATAM' } },
  NA:    { label: { pt: 'América do Norte', es: 'Norteamérica', en: 'North America' } },
};
const SV_COUNTRY_ALIASES = {
  'brasil': 'brazil', 'br': 'brazil', 'ar': 'argentina', 'cl': 'chile', 'co': 'colombia',
  'mx': 'mexico', 'pe': 'peru',
  'us': 'united states', 'usa': 'united states', 'u.s.': 'united states', 'u.s.a.': 'united states',
  'united states of america': 'united states', 'estados unidos': 'united states',
  'eua': 'united states', 'eeuu': 'united states', 'ee.uu.': 'united states', 'ca': 'canada',
};

/** Chave normalizada de país: sem acento, minúscula, com aliases ('México' → 'mexico', 'USA' → 'united states'). */
function svCountryKey(c) {
  if (c == null) return '';
  const k = String(c).trim().toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ');
  return SV_COUNTRY_ALIASES[k] || k;
}

/** Nome do país no idioma (pelo SV_COUNTRIES); país desconhecido volta como veio. */
function svCountryLabel(c, lang) {
  const k = svCountryKey(c);
  const hit = SV_COUNTRIES.find(x => svCountryKey(x.name) === k);
  return hit ? (hit.label[lang] || hit.label.pt) : String(c == null ? '' : c);
}

let _svRegionMemo = { user: undefined, keys: null };
/**
 * Países liberados pro usuário logado (ou pro username dado): array de chaves
 * (svCountryKey) ou null = sem restrição. Sem auth.js novo (sem userRegions) → null.
 */
function svAllowedCountries(username) {
  let u = username;
  if (u == null) {
    try { const s = (typeof loadSession === 'function') ? loadSession() : null; u = s ? s.username : ''; } catch (e) { u = ''; }
  }
  u = String(u || '').toLowerCase();
  if (_svRegionMemo.user === u) return _svRegionMemo.keys;
  let keys = null;
  try {
    const r = (u && typeof userRegions === 'function') ? userRegions(u) : null;
    if (Array.isArray(r) && r.length) keys = r.map(svCountryKey).filter(Boolean);
    if (keys && !keys.length) keys = null;
  } catch (e) { keys = null; }
  _svRegionMemo = { user: u, keys: keys };
  return keys;
}

/** true se o país aparece pro usuário logado. Sem região → sempre true. País vazio com região → false. */
function svCountryAllowed(country, username) {
  const a = svAllowedCountries(username);
  if (!a) return true;
  return a.indexOf(svCountryKey(country)) >= 0;
}

/** Filtra uma lista pela região do usuário. getCountry(item) → país (default item.country). */
function svFilterByRegion(list, getCountry, username) {
  if (!Array.isArray(list)) return list;
  const a = svAllowedCountries(username);
  if (!a) return list;
  const get = typeof getCountry === 'function' ? getCountry : (x => x && x.country);
  return list.filter(x => a.indexOf(svCountryKey(get(x))) >= 0);
}

/** Aviso pequeno "Mostrando só: Brasil, Argentina" pra pôr perto dos filtros. '' quando não há região. */
function svRegionNoteHtml(lang) {
  const a = svAllowedCountries();
  if (!a) return '';
  lang = lang || 'pt';
  const names = a.map(k => svCountryLabel(k, lang)).join(', ');
  const pre = { pt: 'Mostrando só', es: 'Mostrando solo', en: 'Showing only' }[lang] || 'Mostrando só';
  return '<span class="sv-region-note" title="' + escapeHtml(pre + ': ' + names) + '">' +
    '<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="12" cy="12" r="9"/><path d="M3 12h18M12 3a14 14 0 0 1 0 18M12 3a14 14 0 0 0 0 18"/></svg>' +
    '<span>' + escapeHtml(pre) + ': <b>' + escapeHtml(names) + '</b></span></span>';
}


// =============================================================
// Helpers internos
// =============================================================
function escapeHtml(s) {
  return String(s == null ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}
