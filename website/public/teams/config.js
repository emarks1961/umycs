// Configuration page of the "Umycs dashboard" Teams tab app (see teams-app/ in the repo).
(function () {
  const link = document.getElementById('link');
  const name = document.getElementById('name');
  const err = document.getElementById('err');

  function valid(value) {
    try {
      const u = new URL(value.trim());
      if (u.origin !== location.origin || !u.searchParams.get('k')) return false;
      if (u.pathname === '/api/technical-cases') return true;
      return u.pathname === '/api/client-dashboard' &&
        /^(EU|USA)$/i.test(u.searchParams.get('b') || '') && Boolean(u.searchParams.get('id'));
    } catch { return false; }
  }

  function update() {
    const ok = valid(link.value);
    if (ok && link.value.indexOf('/api/technical-cases') > 0 && name.value === 'Dashboard') name.value = 'Technical cases';
    err.textContent = link.value && !ok ? 'This is not a dashboard or technical cases link from SeaTable.' : '';
    microsoftTeams.pages.config.setValidityState(Boolean(ok));
  }

  microsoftTeams.app.initialize().then(function () {
    microsoftTeams.pages.getConfig().then(function (cfg) {
      if (cfg && cfg.contentUrl) { link.value = cfg.contentUrl; name.value = cfg.suggestedDisplayName || name.value; }
      update();
    }).catch(update);

    microsoftTeams.pages.config.registerOnSaveHandler(function (save) {
      const url = link.value.trim();
      const u = new URL(url);
      const cases = u.pathname === '/api/technical-cases';
      microsoftTeams.pages.config.setConfig({
        entityId: cases ? 'umycs-technical-cases' : 'umycs-dashboard-' + u.searchParams.get('id'),
        contentUrl: url,
        websiteUrl: url,
        suggestedDisplayName: name.value.trim() || (cases ? 'Technical cases' : 'Dashboard'),
      }).then(function () { save.notifySuccess(); }).catch(function (e) { save.notifyFailure(String(e)); });
    });
    link.addEventListener('input', update);
  });
})();
