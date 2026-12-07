// Scrollable suggestion menu for text inputs. The menu lives on <body> with fixed
// positioning so table and card containers can never clip it or block scrolling.
(function () {
  const MAX_HEIGHT = 260;
  let menu = null;
  let active = null;
  let highlighted = -1;

  function ensureMenu() {
    if (menu) return menu;
    menu = document.createElement('div');
    menu.className = 'lookup-menu';
    menu.setAttribute('role', 'listbox');
    menu.hidden = true;
    menu.addEventListener('mousedown', (event) => {
      event.preventDefault();
      const item = event.target.closest('.lookup-menu-item');
      if (item && active) choose(item.dataset.value);
    });
    document.body.appendChild(menu);
    return menu;
  }

  function hide() {
    if (menu) menu.hidden = true;
    active = null;
    highlighted = -1;
  }

  function choose(value) {
    const { input } = active;
    input.value = value;
    input.dispatchEvent(new Event('input', { bubbles: true }));
    input.dispatchEvent(new Event('change', { bubbles: true }));
    hide();
  }

  function position(input) {
    const rect = input.getBoundingClientRect();
    const below = window.innerHeight - rect.bottom;
    const height = Math.min(MAX_HEIGHT, Math.max(below, rect.top) - 8);
    const openUp = below < 140 && rect.top > below;
    menu.style.left = `${Math.max(4, rect.left)}px`;
    menu.style.minWidth = `${rect.width}px`;
    menu.style.maxHeight = `${Math.max(100, height)}px`;
    menu.style.top = openUp ? '' : `${rect.bottom + 2}px`;
    menu.style.bottom = openUp ? `${window.innerHeight - rect.top + 2}px` : '';
  }

  function render(showAll) {
    const { input, getValues } = active;
    const query = showAll ? '' : input.value.trim().toLowerCase();
    const values = getValues().filter((value) => !query || value.toLowerCase().includes(query));
    const el = ensureMenu();
    if (!values.length) {
      hide();
      return;
    }
    el.textContent = '';
    values.forEach((value) => {
      const item = document.createElement('div');
      item.className = 'lookup-menu-item';
      item.setAttribute('role', 'option');
      item.dataset.value = value;
      item.textContent = value;
      el.appendChild(item);
    });
    highlighted = -1;
    position(input);
    el.hidden = false;
    el.scrollTop = 0;
  }

  function move(step) {
    const items = menu.querySelectorAll('.lookup-menu-item');
    if (!items.length) return;
    items[highlighted]?.classList.remove('highlighted');
    highlighted = (highlighted + step + items.length) % items.length;
    items[highlighted].classList.add('highlighted');
    items[highlighted].scrollIntoView({ block: 'nearest' });
  }

  function attach(input, getValues) {
    input.setAttribute('autocomplete', 'off');
    const open = (showAll) => {
      active = { input, getValues };
      render(showAll);
    };
    input.addEventListener('focus', () => open(true));
    input.addEventListener('click', () => { if (!active || active.input !== input || menu.hidden) open(true); });
    input.addEventListener('input', () => open(false));
    input.addEventListener('blur', hide);
    input.addEventListener('keydown', (event) => {
      if (!active || active.input !== input || menu.hidden) {
        if (event.key === 'ArrowDown') { open(true); event.preventDefault(); }
        return;
      }
      if (event.key === 'ArrowDown') { move(1); event.preventDefault(); }
      else if (event.key === 'ArrowUp') { move(-1); event.preventDefault(); }
      else if (event.key === 'Enter' && highlighted >= 0) {
        event.preventDefault();
        choose(menu.querySelectorAll('.lookup-menu-item')[highlighted].dataset.value);
      } else if (event.key === 'Escape') hide();
    });
  }

  window.addEventListener('scroll', (event) => {
    if (menu && !menu.hidden && !menu.contains(event.target)) hide();
  }, true);
  window.addEventListener('resize', hide);

  window.CommanderLookupMenu = { attach };
})();
