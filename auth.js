(function () {
  const header = document.querySelector('header');
  if (!header) return;

  let panel = header.querySelector('.sync-panel');
  if (!panel) {
    panel = document.createElement('div');
    panel.className = 'sync-panel auth-standalone';
    panel.innerHTML = '<div class="sync-row"><input id="sync-user" type="text" placeholder="First name" autocomplete="username"><input id="sync-token" type="password" placeholder="Password" autocomplete="current-password"><button type="button" id="sync-connect">Log in</button><button type="button" id="sync-disconnect">Log out</button></div>';
    header.appendChild(panel);
  }
  const username = panel.querySelector('#sync-user');
  const password = panel.querySelector('#sync-token');
  const login = panel.querySelector('#sync-connect');
  const logout = panel.querySelector('#sync-disconnect');
  if (!username || !password || !login || !logout) return;

  username.placeholder = 'First name';
  password.placeholder = 'Password';
  username.setAttribute('aria-label', 'Username');
  password.setAttribute('aria-label', 'Password');
  login.textContent = 'Log in';
  logout.textContent = 'Log out';
  const status = document.createElement('small');
  status.className = 'auth-status';
  status.setAttribute('role', 'status');
  status.setAttribute('aria-live', 'polite');
  panel.appendChild(status);
  let busy = false;

  function setBusy(value) {
    busy = value;
    [username, password, login, logout].forEach((element) => { element.disabled = value; });
  }

  function showUser(user, sessionResolved = true) {
    if (sessionResolved) window.CommanderAudit?.setUser(user);
    const signedIn = Boolean(user);
    username.hidden = signedIn;
    password.hidden = signedIn;
    login.hidden = signedIn;
    logout.hidden = !signedIn;
    status.textContent = signedIn ? `Logged in as ${user.displayName}.` : 'Not logged in.';
    document.querySelectorAll('.page-link[href$="admin-logs.html"]').forEach((link) => {
      const isAdmin = user?.isAdmin === true;
      link.classList.toggle('admin-link-visible', isAdmin);
      link.hidden = !isAdmin;
      link.setAttribute('aria-hidden', isAdmin ? 'false' : 'true');
      if (isAdmin) link.removeAttribute('tabindex');
      else link.setAttribute('tabindex', '-1');
    });
  }

  function announce(user) {
    window.dispatchEvent(new CustomEvent('commander:auth', { detail: { user } }));
  }

  async function request(path, options = {}) {
    const response = await fetch(path, { ...options, credentials: 'same-origin', cache: 'no-store' });
    let data;
    try {
      data = await response.json();
    } catch (error) {
      if (error instanceof SyntaxError) throw new Error('Login service returned an invalid response.');
      throw error;
    }
    if (!response.ok) throw new Error(data.error || 'Login request failed.');
    return data;
  }

  async function refreshSession() {
    if (busy) return;
    setBusy(true);
    try {
      const { user } = await request('/api/auth/session');
      showUser(user);
      announce(user);
    } catch (error) {
      showUser(null, false);
      announce(null);
      status.textContent = 'Login service is unavailable. Open the app through its web server.';
    } finally {
      setBusy(false);
    }
  }

  async function logIn() {
    if (busy) return;
    setBusy(true);
    try {
      const { user } = await request('/api/auth/login', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ username: username.value, password: password.value }),
      });
      password.value = '';
      showUser(user);
      announce(user);
    } catch (error) {
      status.textContent = error instanceof Error ? error.message : 'Login failed.';
    } finally {
      setBusy(false);
    }
  }

  async function logOut() {
    if (busy) return;
    setBusy(true);
    try {
      await request('/api/auth/logout', { method: 'POST' });
      password.value = '';
      showUser(null);
      announce(null);
    } catch (error) {
      status.textContent = error instanceof Error ? error.message : 'Logout failed.';
    } finally {
      setBusy(false);
    }
  }

  login.addEventListener('click', logIn);
  logout.addEventListener('click', logOut);
  [username, password].forEach((input) => input.addEventListener('keydown', (event) => {
    if (event.key === 'Enter') {
      event.preventDefault();
      logIn();
    }
  }));
  window.addEventListener('pageshow', (event) => {
    if (event.persisted) refreshSession();
  });
  document.addEventListener('visibilitychange', () => {
    if (document.visibilityState === 'visible') refreshSession();
  });
  showUser(null);
  refreshSession();
})();
