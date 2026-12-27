/**
 * HubClient — Reusable browser SDK for TrackerHub-backed mobile web apps.
 * Handles #hash auto-provisioning, local caching, CORS-safe Apps Script POSTs,
 * background auto-sync, iPhone Add-to-Home-Screen tips, and 1-tap share links.
 */
(function(global) {
  'use strict';

  function escapeHtml(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function pad2(n) {
    return String(n).padStart(2, '0');
  }

  function toLocalIsoWithOffset(date) {
    const d = date instanceof Date ? date : new Date(date);
    const tzOffsetMin = -d.getTimezoneOffset();
    const sign = tzOffsetMin >= 0 ? '+' : '-';
    const absMin = Math.abs(tzOffsetMin);
    return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}T${pad2(d.getHours())}:${pad2(d.getMinutes())}:${pad2(d.getSeconds())}${sign}${pad2(Math.floor(absMin / 60))}:${pad2(absMin % 60)}`;
  }

  function toDateTimeLocalInput(date) {
    const d = date instanceof Date ? date : new Date(date);
    return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}T${pad2(d.getHours())}:${pad2(d.getMinutes())}`;
  }

  function parseDateTimeLocalInput(val) {
    if (!val) return new Date();
    const [datePart, timePart] = val.split('T');
    const [y, m, day] = datePart.split('-').map(Number);
    const [hh, mm] = (timePart || '00:00').split(':').map(Number);
    return new Date(y, m - 1, day, hh, mm, 0);
  }

  function localDateKey(date) {
    const d = date instanceof Date ? date : new Date(date);
    return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
  }

  function formatClock(date) {
    const d = date instanceof Date ? date : new Date(date);
    return isNaN(d.getTime()) ? '' : d.toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' });
  }

  function formatShortDate(date) {
    const d = date instanceof Date ? date : new Date(date);
    const today = localDateKey(new Date());
    const yest = new Date(); yest.setDate(yest.getDate() - 1);
    const tom = new Date(); tom.setDate(tom.getDate() + 1);
    const k = localDateKey(d);
    if (k === today) return 'Today';
    if (k === localDateKey(yest)) return 'Yesterday';
    if (k === localDateKey(tom)) return 'Tomorrow';
    return d.toLocaleDateString([], { weekday: 'short', month: 'short', day: 'numeric' });
  }

  async function copyToClipboard(text) {
    try {
      await navigator.clipboard.writeText(text);
      return true;
    } catch (_) {
      const ta = document.createElement('textarea');
      ta.value = text;
      ta.style.position = 'fixed';
      ta.style.opacity = '0';
      document.body.appendChild(ta);
      ta.select();
      const ok = document.execCommand('copy');
      ta.remove();
      return ok;
    }
  }

  function isIosNonStandalone() {
    const isIos = /iPad|iPhone|iPod/.test(navigator.userAgent);
    const isStandalone = window.navigator.standalone === true || window.matchMedia('(display-mode: standalone)').matches;
    return isIos && !isStandalone;
  }

  async function parseJsonSafe(res) {
    const text = await res.text();
    try {
      return JSON.parse(text);
    } catch (_) {
      if (text.trim().startsWith('<')) {
        throw new Error('Google returned a sign-in page — verify TrackerHub Web App has "Who has access: Anyone".');
      }
      throw new Error('Unexpected response from TrackerHub backend.');
    }
  }

  function createClient(options) {
    const defaultSlug = String(options.slug || 'tracker').trim().toLowerCase();
    const connKey = `trackerhub_conn_${defaultSlug}_v1`;
    const cacheKey = `trackerhub_cache_${defaultSlug}_v1`;

    let conn = null;
    let pollTimer = null;
    let syncInFlight = false;

    function loadConnection() {
      try {
        const raw = localStorage.getItem(connKey);
        return raw ? JSON.parse(raw) : null;
      } catch (_) {
        return null;
      }
    }

    function saveConnection(c) {
      conn = c;
      localStorage.setItem(connKey, JSON.stringify(c));
    }

    function clearConnection() {
      conn = null;
      localStorage.removeItem(connKey);
    }

    function loadCache() {
      try {
        const raw = localStorage.getItem(cacheKey);
        return raw ? JSON.parse(raw) : null;
      } catch (_) {
        return null;
      }
    }

    function saveCache(data) {
      try {
        localStorage.setItem(cacheKey, JSON.stringify(data));
      } catch (_) {}
    }

    function consumeHashProvisioning() {
      const hash = window.location.hash;
      if (!hash || hash.length < 2) return null;
      const params = new URLSearchParams(hash.slice(1));
      const apiUrl = params.get('api');
      const pin = params.get('pin');
      const slug = params.get('slug') || defaultSlug;
      const name = params.get('name');
      if (apiUrl && pin) {
        history.replaceState(null, '', window.location.pathname + window.location.search);
        const provisioned = {
          mode: 'live',
          apiUrl: apiUrl.trim(),
          slug: slug.trim().toLowerCase(),
          pin: pin.trim(),
          user: (name || 'User').trim()
        };
        saveConnection(provisioned);
        return provisioned;
      }
      return null;
    }

    async function fetchState(overrideConn) {
      const c = overrideConn || conn;
      if (!c || c.mode !== 'live') throw new Error('Not connected in live mode');
      const sep = c.apiUrl.includes('?') ? '&' : '?';
      const url = `${c.apiUrl}${sep}action=state&slug=${encodeURIComponent(c.slug)}&pin=${encodeURIComponent(c.pin)}&_t=${Date.now()}`;
      const res = await fetch(url, { method: 'GET', redirect: 'follow' });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const data = await parseJsonSafe(res);
      if (!data.ok) throw new Error(data.error || 'Sync failed');
      saveCache(data);
      return data;
    }

    async function post(action, payload) {
      if (!conn || conn.mode !== 'live') throw new Error('Not connected in live mode');
      // text/plain avoids CORS preflight OPTIONS which Apps Script does not handle
      const res = await fetch(conn.apiUrl, {
        method: 'POST',
        redirect: 'follow',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({
          slug: conn.slug,
          pin: conn.pin,
          action,
          ...(payload || {})
        })
      });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const data = await parseJsonSafe(res);
      if (!data.ok) throw new Error(data.error || 'Save failed');
      saveCache(data);
      return data;
    }

    function buildShareLink(targetUserName) {
      if (!conn || conn.mode !== 'live') return window.location.href;
      const base = window.location.origin + window.location.pathname;
      return `${base}#api=${encodeURIComponent(conn.apiUrl)}&slug=${encodeURIComponent(conn.slug)}&pin=${encodeURIComponent(conn.pin)}&name=${encodeURIComponent(targetUserName || 'Guest')}`;
    }

    function startAutoSync(onData, onError, intervalMs) {
      stopAutoSync();
      const run = async () => {
        if (!conn || conn.mode !== 'live' || syncInFlight) return;
        syncInFlight = true;
        try {
          const fresh = await fetchState();
          if (onData) onData(fresh);
        } catch (err) {
          if (onError) onError(err);
        } finally {
          syncInFlight = false;
        }
      };
      pollTimer = setInterval(() => {
        if (document.visibilityState === 'visible') run();
      }, intervalMs || 30000);
      document.addEventListener('visibilitychange', () => {
        if (document.visibilityState === 'visible') run();
      });
      window.addEventListener('online', run);
      return run;
    }

    function stopAutoSync() {
      if (pollTimer) clearInterval(pollTimer);
      pollTimer = null;
    }

    // Boot connection check
    conn = consumeHashProvisioning() || loadConnection();

    return {
      getConnection: () => conn,
      saveConnection,
      clearConnection,
      loadCache,
      saveCache,
      fetchState,
      post,
      append: (tab, row) => post('append', { tab, row }),
      appendMany: (tab, rows) => post('append', { tab, rows }),
      update: (tab, id, patch, idCol) => post('update', { tab, id, patch, idCol: idCol || 'id' }),
      upsert: (tab, row, idCol) => post('upsert', { tab, row, idCol: idCol || 'id' }),
      softDelete: (tab, id, idCol) => post('softDelete', { tab, id, idCol: idCol || 'id' }),
      restore: (tab, id, idCol) => post('restore', { tab, id, idCol: idCol || 'id' }),
      hardDelete: (tab, id, idCol) => post('hardDelete', { tab, id, idCol: idCol || 'id' }),
      updateConfig: (updates) => post('updateConfig', { updates }),
      batch: (ops) => post('batch', { ops }),
      buildShareLink,
      startAutoSync,
      stopAutoSync
    };
  }

  global.HubClient = {
    create: createClient,
    escapeHtml,
    pad2,
    toLocalIsoWithOffset,
    toDateTimeLocalInput,
    parseDateTimeLocalInput,
    localDateKey,
    formatClock,
    formatShortDate,
    copyToClipboard,
    isIosNonStandalone
  };
})(window);
