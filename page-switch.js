(function () {
  const pageSwitch = document.querySelector('.page-switch');
  const toggleButton = document.querySelector('.page-switch-toggle');
  const panel = document.querySelector('.page-switch-panel');
  if (!pageSwitch || !toggleButton || !panel) return;

  const setOpen = (open) => {
    pageSwitch.classList.toggle('is-open', open);
    toggleButton.setAttribute('aria-expanded', String(open));
  };
  const currentPage = (location.pathname.split('/').pop() || 'index.html').toLowerCase();
  panel.querySelectorAll('.page-link').forEach((link) => {
    const isCurrent = (link.getAttribute('href') || '').trim().toLowerCase() === currentPage;
    link.classList.toggle('is-current', isCurrent);
    if (isCurrent) link.setAttribute('aria-current', 'page');
  });
  toggleButton.addEventListener('click', () => setOpen(!pageSwitch.classList.contains('is-open')));
  panel.addEventListener('click', (event) => {
    if (event.target.closest('.page-link')) setOpen(false);
  });
  document.addEventListener('click', (event) => {
    if (!pageSwitch.contains(event.target)) setOpen(false);
  });
})();
