(function () {
  const pageSwitchGrid = document.querySelector('.page-switch-grid');
  if (pageSwitchGrid && !pageSwitchGrid.querySelector('.page-link[href="drafts.html"]')) {
    const draftsLink = document.createElement('a');
    draftsLink.href = 'drafts.html';
    draftsLink.className = 'page-link';
    draftsLink.textContent = 'Draft & Prerelease';
    pageSwitchGrid.insertBefore(draftsLink, pageSwitchGrid.querySelector('.page-link[href="keywords.html"]'));
  }

  const adminLinks = Array.from(document.querySelectorAll('.page-link[href$="admin-logs.html"]'));
  adminLinks.forEach((link) => {
    link.classList.remove('admin-link-visible');
    link.hidden = true;
    link.setAttribute('aria-hidden', 'true');
    link.setAttribute('tabindex', '-1');
  });
}());