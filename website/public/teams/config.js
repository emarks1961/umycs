// Configuration page of the "Umycs dashboard" Teams tab app (see teams-app/ in the repo).
(function () {
  const link = document.getElementById('link');
  const name = document.getElementById('name');
  const err = document.getElementById('err');

  function valid(value) {
    try {
      const u = new URL(value.trim());
      return u.origin === location.origin && u.pathname === '/api/client-dashboard' &&
        /^(EU|USA)$/i.test(u.searchParams.get('b') || '') && u.searchParams.get('id') && u.searchParams.get('k');
    } catch { return false; }
  }

  function update() {
    const ok = valid(link.value);
    err.textContent = link.value && !ok ? 'This is not a dashboard link from the CRM.' : '';
    microsoftTeams.pages.config.setValidityState(Boolean(ok));
  }

  microsoftTeams.app.initialize().then(function () {
    microsoftTeams.pages.getConfig().then(function (cfg) {
      if (cfg && cfg.contentUrl) { link.value = cfg.contentUrl; name.value = cfg.suggestedDisplayName || name.value; }
      update();
    }).catch(update);

    microsoftTeams.pages.config.registerOnSaveHandler(function (save) {
      const url = link.value.trim();
      const id = new URL(url).searchParams.get('id');
      microsoftTeams.pages.config.setConfig({
        entityId: 'umycs-dashboard-' + id,
        contentUrl: url,
        websiteUrl: url,
        suggestedDisplayName: name.value.trim() || 'Dashboard',
      }).then(function () { save.notifySuccess(); }).catch(function (e) { save.notifyFailure(String(e)); });
    });
    link.addEventListener('input', update);
  });
})();
