'use strict';
const running = new Set();
const queued = new Map();
const MAX_BYTES = 64 * 1024 * 1024;
const pause = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
const SPEC_PATH = /^\/(specifications|spec-batch|spec-import|spec-firefox-result)$/;

function safePlan(plan, expected) {
  if (!/^[a-f0-9]{40}$/.test(plan.token) || !Array.isArray(plan.jobs) || !plan.jobs.length || plan.jobs.length > 40) return false;
  return plan.jobs.every((job, index) => {
    const u = new URL(job.url);
    const filename = String(job.filename);
    return job.index === index && u.protocol === 'https:' && u.origin === expected && !u.username && !u.password && !u.hash && !u.search
      && /^(\/[A-Za-z0-9_-]+)*\/wcservice\/api\/node\/content\/workspace\/SpacesStore\/[a-f0-9]{8}(-[a-f0-9]{4}){3}-[a-f0-9]{12}\/[^/]+$/i.test(u.pathname)
      && filename.startsWith('JiraOutlook-' + plan.token + '/' + index + '/')
      && /^[^/\\:*?"<>|\x00-\x1f]+$/.test(filename.split('/').slice(2).join('/'));
  });
}

async function appPost(job, route, params) {
  let injected;
  try {
    injected = await browser.scripting.executeScript({
      target: {tabId: job.tab},
      func: async (expectedApp, expectedNonce, route, params) => {
        const bridge = document.querySelector('#jira-firefox-bridge');
        if (location.origin !== expectedApp || bridge?.dataset.nonce !== expectedNonce ||
            !['/spec-firefox-plan', '/spec-firefox-file', '/spec-firefox-finish'].includes(route)) {
          return {problem:'La page de résultats a changé. Relance la recherche dans Jira Outlook.'};
        }
        const body = new URLSearchParams({...params, nonce:expectedNonce, csrf:bridge.dataset.csrf});
        let response;
        try {
          response = await fetch(new URL(route, location.origin), {method:'POST', body, credentials:'same-origin'});
        } catch (_) {
          return {problem:'Firefox n’arrive pas à joindre l’application locale. Vérifie qu’elle est à jour et toujours ouverte.'};
        }
        let data;
        try {
          data = await response.json();
        } catch (_) {
          return {problem:'L’application locale n’a pas renvoyé le résultat attendu. Vérifie la version de Jira Outlook.'};
        }
        if (!response.ok) return {problem:data.error || 'L’application a refusé ce lot.'};
        return {data};
      },
      args: [job.app, job.nonce, route, params]
    });
  } catch (_) {
    throw new Error('Firefox n’a plus accès à l’onglet Jira Outlook. Reviens aux résultats et rouvre l’extension.');
  }
  const reply = injected?.[0]?.result;
  if (!reply?.data) throw new Error(reply?.problem || 'Firefox n’a pas pu lire la réponse de l’application locale.');
  return reply.data;
}

async function getFile(spec) {
  const id = await browser.downloads.download({url:spec.url, filename:spec.filename,
                                              saveAs:false, conflictAction:'uniquify'});
  const stop = Date.now() + 75000;
  while (Date.now() < stop) {
    const [item] = await browser.downloads.search({id});
    if (!item || item.state === 'interrupted') throw new Error('Firefox a interrompu le téléchargement.');
    if (item.totalBytes > MAX_BYTES || item.bytesReceived > MAX_BYTES) {
      await browser.downloads.cancel(id).catch(() => {});
      throw new Error('Fichier supérieur à 64 Mio.');
    }
    if (item.state === 'complete' && item.filename) return [id, item];
    await pause(500);
  }
  await browser.downloads.cancel(id).catch(() => {});
  throw new Error('Firefox n’a pas reçu le fichier avant la fin du délai.');
}

async function batch(job, report, cancelled) {
  const current = new URL((await browser.tabs.get(job.tab)).url);
  if (current.origin !== job.app || current.protocol !== 'http:' || current.hostname !== '127.0.0.1' ||
      !SPEC_PATH.test(current.pathname) || running.has(job.tab)) return {message:'Lot déjà en cours ou onglet non reconnu.'};
  running.add(job.tab);
  let stage = 'Préparation du lot';
  try {
    const plan = await appPost(job, '/spec-firefox-plan', {server:job.server});
    if (!safePlan(plan, job.server)) throw new Error('Plan de téléchargement non reconnu.');
    for (const spec of plan.jobs) {
      if (cancelled()) break;
      stage = `Fichier ${spec.index + 1} sur ${plan.jobs.length}`;
      report(`Téléchargement ${spec.index + 1} sur ${plan.jobs.length}…`);
      let id, item;
      try {
        [id, item] = await getFile(spec);
      } catch (err) {
        await appPost(job, '/spec-firefox-file', {batch:plan.token, index:spec.index, failure: String(err.message).slice(0,160)});
        continue;
      }
      const info = await appPost(job, '/spec-firefox-file', {batch:plan.token, index:spec.index, filename:item.filename,
                     mime:item.mime || '', final_url:item.finalUrl || item.url || ''});
      // Remove only this new staged download, and only after a confirmed local copy.
      if (info.classified) await browser.downloads.removeFile(id).catch(() => {});
    }
    stage = 'Bilan du lot';
    const result = await appPost(job, '/spec-firefox-finish', {batch:plan.token});
    await browser.scripting.executeScript({
      target: {tabId: job.tab},
      func: (app, nonce) => {
        if (location.origin === app && document.querySelector('#jira-firefox-bridge')?.dataset.nonce === nonce)
          location.assign('/spec-firefox-result');
      },
      args: [job.app, job.nonce]
    }).catch(() => {});
    return {message: result.message};
  } catch (error) {
    const reason = String(error?.message || 'Le lot est interrompu.').slice(0, 240);
    return {message: `${stage} : ${reason}`};
  } finally {
    running.delete(job.tab);
  }
}

async function startProgress(job) {
  const id = crypto.randomUUID();
  queued.set(id, job);
  try {
    await browser.tabs.create({url: browser.runtime.getURL('progress.html#' + id)});
    return {message:'Le suivi du lot est ouvert dans Firefox.'};
  } catch (error) {
    queued.delete(id);
    throw error;
  }
}

if (typeof browser !== 'undefined') {
  browser.runtime.onMessage.addListener((job, sender) =>
    sender.url === browser.runtime.getURL('popup.html') && job?.action === 'firefoxBatch' ? startProgress(job) : undefined);
  browser.runtime.onConnect.addListener((port) => {
    const id = port.name;
    if (port.sender?.url?.split('#')[0] !== browser.runtime.getURL('progress.html') || !queued.has(id)) return;
    const job = queued.get(id);
    queued.delete(id);
    let closed = false;
    port.onDisconnect.addListener(() => { closed = true; });
    const send = (message, result = false) => {
      if (!closed) {
        try { port.postMessage({message, result, tab:job.tab}); } catch (_) { closed = true; }
      }
    };
    batch(job, send, () => closed).then(result => send(result.message, true), () => send('Téléchargement interrompu.', true));
  });
}
if (typeof module !== 'undefined') module.exports = {safePlan};
