(function () {
  const header = document.querySelector('header');
  if (!header) return;

  let panel = header.querySelector('.sync-panel');
  if (!panel) {
    panel = document.createElement('div');
    panel.className = 'sync-panel auth-standalone';
    panel.innerHTML = '<div class="sync-row"><input id="sync-user" type="text" placeholder="First name" autocomplete="username"><input id="sync-token" type="password" placeholder="Password" autocomplete="current-password"><button type="button" id="sync-connect">Log in</button><button type="button" id="sync-disconnect">Log out</button></div>';
    const navigation = header.querySelector('.page-switch');
    if (navigation?.parentElement === header) header.insertBefore(panel, navigation);
    else header.appendChild(panel);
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
  const changePassword = document.createElement('button');
  changePassword.type = 'button';
  changePassword.className = 'secondary-button auth-change-password';
  changePassword.textContent = 'Change password';
  panel.querySelector('.sync-row').appendChild(changePassword);
  const forgotPassword = document.createElement('button');
  forgotPassword.type = 'button';
  forgotPassword.className = 'secondary-button auth-forgot-password';
  forgotPassword.textContent = 'Forgot password?';
  panel.querySelector('.sync-row').appendChild(forgotPassword);
  const dialog = document.createElement('dialog');
  dialog.className = 'auth-password-dialog';
  dialog.setAttribute('aria-labelledby', 'auth-password-title');
  dialog.innerHTML = `
    <form class="auth-password-form">
      <h2 id="auth-password-title">Change password</h2>
      <p class="auth-password-instructions"></p>
      <label class="auth-current-field">Current password
        <input name="currentPassword" type="password" autocomplete="current-password" />
      </label>
      <label>New password
        <input name="newPassword" type="password" autocomplete="new-password" minlength="12" required />
      </label>
      <label>Confirm new password
        <input name="confirmPassword" type="password" autocomplete="new-password" minlength="12" required />
      </label>
      <p class="auth-password-status" role="status" aria-live="polite"></p>
      <div class="auth-password-actions">
        <button type="submit">Save password</button>
        <button type="button" class="secondary-button auth-password-cancel">Cancel</button>
        <button type="button" class="secondary-button auth-password-logout" hidden>Log out</button>
      </div>
    </form>`;
  document.body.appendChild(dialog);
  const passwordForm = dialog.querySelector('form');
  const currentField = dialog.querySelector('.auth-current-field');
  const currentInput = passwordForm.elements.currentPassword;
  const newInput = passwordForm.elements.newPassword;
  const confirmInput = passwordForm.elements.confirmPassword;
  const dialogStatus = dialog.querySelector('.auth-password-status');
  const cancel = dialog.querySelector('.auth-password-cancel');
  const dialogLogout = dialog.querySelector('.auth-password-logout');
  let busy = false;
  let requiredChange = false;
  let resolvedUser = null;
  let authAnnounced = false;

  function setBusy(value) {
    busy = value;
    [username, password, login, logout, changePassword, forgotPassword,
      ...passwordForm.querySelectorAll('input, button')].forEach((element) => { element.disabled = value; });
  }

  function openPasswordDialog(required) {
    requiredChange = required;
    currentField.hidden = required;
    currentInput.required = !required;
    cancel.hidden = required;
    dialogLogout.hidden = !required;
    dialog.querySelector('.auth-password-instructions').textContent = required
      ? 'Choose a new password before using your account.'
      : 'Enter your current password and choose a new one.';
    if (!dialog.open) {
      passwordForm.reset();
      dialogStatus.textContent = '';
      dialog.showModal();
      (required ? newInput : currentInput).focus();
    }
  }

  function showUser(user) {
    resolvedUser = user;
    window.CommanderAudit?.setUser(user);
    const signedIn = Boolean(user);
    username.hidden = signedIn;
    password.hidden = signedIn;
    login.hidden = signedIn;
    logout.hidden = !signedIn;
    changePassword.hidden = !signedIn;
    forgotPassword.hidden = signedIn;
    status.textContent = signedIn ? `Logged in as ${user.displayName}.` : 'Not logged in.';
    if (user?.mustChangePassword) openPasswordDialog(true);
    else if (!user && dialog.open) dialog.close();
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
    authAnnounced = true;
    window.dispatchEvent(new CustomEvent('commander:auth', { detail: { user: user?.mustChangePassword ? null : user } }));
  }

  function authResponseReference(response) {
    const ray = response.headers.get('cf-ray') || '';
    return /^[a-f0-9]{16,32}-[a-z]{3}$/i.test(ray) ? `; reference ${ray}` : '';
  }

  function invalidAuthResponse(response) {
    const metadata = { reason: 'invalid-response', target: 'authentication' };
    if (response.status >= 400 && response.status <= 599) metadata.status = response.status;
    window.CommanderAudit?.failure('network', metadata);
    return new Error(`Login service returned an unexpected response (HTTP ${response.status}${authResponseReference(response)}). Try again.`);
  }

  async function request(path, options = {}) {
    const response = await fetch(path, { ...options, credentials: 'same-origin', cache: 'no-store' });
    let data;
    try {
      data = await response.json();
    } catch (error) {
      if (error instanceof SyntaxError) throw invalidAuthResponse(response);
      throw error;
    }
    if (!response.ok) {
      const message = typeof data?.error === 'string' ? data.error : 'Login request failed.';
      throw new Error(response.status >= 500 ? `${message} (HTTP ${response.status}${authResponseReference(response)})` : message);
    }
    if (['/api/auth/session', '/api/auth/login', '/api/auth/password', '/api/auth/logout'].includes(path)) {
      const user = data && typeof data === 'object' && !Array.isArray(data) ? data.user : undefined;
      if ((path === '/api/auth/logout' && user !== null)
        || (user === null && !['/api/auth/session', '/api/auth/logout'].includes(path)) || (user !== null
        && (!user || typeof user !== 'object' || Array.isArray(user)
          || typeof user.username !== 'string' || typeof user.displayName !== 'string'))) {
        throw invalidAuthResponse(response);
      }
    }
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
      if (!authAnnounced) announce(null);
      const detail = error instanceof TypeError ? 'Cannot reach the login service. Check your connection and try again.'
        : error instanceof Error ? error.message : 'Login service is unavailable. Try again.';
      status.textContent = resolvedUser ? `Unable to verify the current login. ${detail}` : detail;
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

  passwordForm.addEventListener('submit', async (event) => {
    event.preventDefault();
    if (busy) return;
    if (newInput.value !== confirmInput.value) {
      dialogStatus.textContent = 'Passwords do not match.';
      return;
    }
    setBusy(true);
    try {
      const { user } = await request('/api/auth/password', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ currentPassword: currentInput.value, newPassword: newInput.value }),
      });
      passwordForm.reset();
      dialog.close();
      showUser(user);
      announce(user);
      status.textContent = 'Password changed. You are logged in.';
    } catch (error) {
      dialogStatus.textContent = error instanceof Error ? error.message : 'Password change failed.';
    } finally {
      setBusy(false);
    }
  });
  changePassword.addEventListener('click', () => openPasswordDialog(false));
  forgotPassword.addEventListener('click', async () => {
    if (busy) return;
    if (!username.value.trim()) {
      status.textContent = 'Enter your username to request a password reset.';
      username.focus();
      return;
    }
    setBusy(true);
    try {
      await request('/api/auth/password-reset-request', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ username: username.value }),
      });
      status.textContent = 'If the account exists, your request was sent. Contact an administrator to verify your identity.';
    } catch (error) {
      status.textContent = error instanceof Error ? error.message : 'Unable to send the reset request.';
    } finally {
      setBusy(false);
    }
  });
  cancel.addEventListener('click', () => { passwordForm.reset(); dialog.close(); });
  dialogLogout.addEventListener('click', logOut);
  dialog.addEventListener('cancel', (event) => {
    if (requiredChange) event.preventDefault();
    else passwordForm.reset();
  });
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
