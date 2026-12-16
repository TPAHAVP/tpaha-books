// Registers the service worker (offline app shell). The version query makes each release a fresh worker.
// The pages load this through js/upgrade.js, sometimes after the load event, so both cases register.
import { CONFIG } from './config.js';

if ('serviceWorker' in navigator && /^https?:$/.test(location.protocol)) {
  const register = () => navigator.serviceWorker.register(`sw.js?v=${encodeURIComponent(CONFIG.appVersion)}`).catch(err => console.warn('Service worker not registered:', err));
  if (document.readyState === 'complete') register();
  else window.addEventListener('load', register);
}
