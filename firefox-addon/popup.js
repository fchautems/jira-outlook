'use strict';
const status = document.querySelector('#status');
const form = document.querySelector('form');
const target = document.querySelector('#target');

async function setup() {
  const [tab] = await browser.tabs.query({active: true, currentWindow: true});
  const current = new URL(tab.url);
  if (current.protocol !== 'http:' || current.hostname !== '127.0.0.1' || !current.port ||
      !/^\/(specifications|spec-batch|spec-import|spec-firefox-result)$/.test(current.pathname)) {
    status.textContent = 'Ouvre d’abord les résultats de l’onglet Spécifications dans Jira Outlook.';
    return;
  }
  const [{result: ready}] = await browser.scripting.executeScript({
    target: {tabId: tab.id},
    func: () => {
      const node = document.querySelector('#jira-firefox-bridge');
      if (!node) return null;
      return {nonce: node.dataset.nonce, servers: JSON.parse(node.dataset.servers)};
    }
  });
  if (!ready || !ready.servers.length) {
    status.textContent = 'Aucun lien direct du portail à télécharger dans ces résultats.';
    return;
  }
  for (const server of ready.servers) {
    const option = document.createElement('option');
    option.textContent = new URL(server).host;
    option.value = server;
    target.append(option);
  }
  status.textContent = 'Le lot utilise ta connexion Firefox. Garde l’onglet Jira Outlook ouvert jusqu’au bilan.';
  form.hidden = false;
  form.addEventListener('submit', async (event) => {
    event.preventDefault();
    if (!event.isTrusted) return;
    form.hidden = true;
    status.textContent = 'Ouverture du suivi du lot…';
    try {
      const result = await browser.runtime.sendMessage({
        action:'firefoxBatch', tab:tab.id, app:current.origin, nonce:ready.nonce, server:target.value
      });
      status.textContent = result.message;
    } catch (_) {
      status.textContent = 'Lot interrompu. Vérifie l’onglet Jira Outlook.';
    }
  });
}
setup().catch(() => { status.textContent = 'Ouvre les résultats de l’onglet Spécifications dans Jira Outlook.'; });
