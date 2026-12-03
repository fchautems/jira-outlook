'use strict';
const label = document.querySelector('#status');
const button = document.querySelector('#show');
const id = location.hash.slice(1);
if (/^[0-9a-f-]{36}$/.test(id)) {
  const port = browser.runtime.connect({name:id});
  let done = false;
  port.onMessage.addListener((event) => {
    label.textContent = event.message;
    if (event.result) {
      done = true;
      button.hidden = false;
      button.onclick = () => browser.tabs.update(event.tab, {active:true}).catch(() => {});
    }
  });
  port.onDisconnect.addListener(() => {
    if (!done) label.textContent = 'Suivi interrompu. Reviens à Jira Outlook pour relancer la recherche.';
  });
}
