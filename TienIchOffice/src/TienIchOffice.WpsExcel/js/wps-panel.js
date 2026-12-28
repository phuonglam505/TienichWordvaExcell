// SPDX-License-Identifier: GPL-2.0-or-later
// WPS Spreadsheets TaskPane bootstrapper (loaded by panel.html)
(function () {
  'use strict';

  let panelApi = null;

  function applyNavigationState() {
    if (!panelApi) return;
    const hash = window.location.hash ? window.location.hash.slice(1) : '';
    const params = new URLSearchParams(hash);
    let tab = params.get('tab');
    let notice = params.get('notice');
    let err = params.get('err') === '1';
    let checkUpdate = params.get('checkUpdate') === '1';

    try {
      const Host = window.TienIchWpsHost;
      const raw = Host.storageGet(Host.TP_NAV_KEY);
      if (raw) {
        const pending = JSON.parse(raw);
        if (pending && Date.now() - pending.at < 15000) {
          tab = pending.tab || tab;
          if (pending.notice) {
            notice = pending.notice;
            err = !!pending.err;
          }
          if (pending.checkUpdate) checkUpdate = true;
        }
      }
    } catch (_) {}

    if (panelApi.syncPrefs) panelApi.syncPrefs();
    if (tab) panelApi.activateTab(tab);
    if (notice) panelApi.setStatus(notice, err);
    if (checkUpdate && panelApi.runUpdateCheck) panelApi.runUpdateCheck();
  }

  function boot() {
    const rootEl = document.getElementById('appRoot');
    if (!rootEl || !window.TienIchPanel || !window.TienIchWpsHost) return;
    panelApi = window.TienIchPanel.mountPanel(rootEl, window.TienIchWpsHost.hostAdapter);
    applyNavigationState();
  }

  window.addEventListener('DOMContentLoaded', boot);
  window.addEventListener('hashchange', applyNavigationState);
  window.addEventListener('storage', function (ev) {
    if (window.TienIchWpsHost && ev.key === window.TienIchWpsHost.TP_NAV_KEY) {
      applyNavigationState();
    }
  });
})();
