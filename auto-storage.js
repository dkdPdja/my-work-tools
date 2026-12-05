'use strict';

window.StudyAutoStorage = (() => {
  const CACHE = 'study-conquest-autosave-v1';
  const TOKEN = 'study-conquest-record-access-v1';
  const LEGACY = 'study-conquest-planner-v1';
  const endpoint = 'https://study-sprout-planner.subak8282.chatgpt.site/api/study-records';
  let fallback = { subjects: [], pending: null };
  let connected = false;
  let useMemory = false;

  function readCache() {
    if (useMemory) return fallback;
    try {
      const state = JSON.parse(localStorage.getItem(CACHE) ?? 'null');
      if (Array.isArray(state?.subjects)) return state;
      const legacy = JSON.parse(localStorage.getItem(LEGACY) ?? '[]');
      return Array.isArray(legacy) ? { subjects: legacy, pending: null } : fallback;
    } catch {
      return fallback;
    }
  }

  function writeCache(state) {
    fallback = state;
    try {
      localStorage.setItem(CACHE, JSON.stringify(state));
      useMemory = false;
    } catch {
      useMemory = true;
    }
  }

  function token() {
    const current = localStorage.getItem(TOKEN);
    if (/^[a-f0-9]{64}$/.test(current ?? '')) return current;
    const bytes = crypto.getRandomValues(new Uint8Array(32));
    const generated = [...bytes].map(byte => byte.toString(16).padStart(2, '0')).join('');
    localStorage.setItem(TOKEN, generated);
    return generated;
  }

  function start({ report, restore, makeId }) {
    const workbook = window.StudyWorkbook;
    let timer;
    let running = false;
    let retry = 1200;
    let scheduled = false;
    let lastRunPending;

    function request(secret, method, headers = {}, body) {
      return fetch(endpoint, {
        method, body, headers: { ...headers, Authorization: 'Bearer ' + secret },
        cache: 'no-store', credentials: 'omit', signal: AbortSignal.timeout(15000)
      });
    }

    function schedule(delay = 220) {
      clearTimeout(timer);
      scheduled = true;
      timer = setTimeout(() => { scheduled = false; void run(); }, delay);
    }

    // 입력이 발생하면 브라우저에 복구본을 남기고, 잠시 뒤 엑셀 파일을 자동으로 갱신한다.
    function update(subjects) {
      writeCache({ subjects, pending: crypto.randomUUID() });
      report('엑셀 파일에 자동 저장 중이에요.');
      schedule();
    }

    async function sync() {
      lastRunPending = readCache().pending;
      const secret = token();
      const old = readCache();
      if (!connected && !old.pending) {
        const response = await request(secret, 'GET');
        if (readCache().pending) return;
        if (response.status === 404) {
          if (old.subjects.length) update(old.subjects);
          else report('기록을 입력하면 엑셀 파일에 자동으로 저장돼요.');
        } else {
          if (!response.ok) throw new Error('Read failed');
          const subjects = await workbook.read(await response.blob(), makeId);
          if (readCache().pending) return;
          writeCache({ subjects, pending: null });
          restore(subjects);
          report('엑셀 파일에서 기록을 불러왔어요.');
        }
        connected = true;
      }

      const edited = readCache();
      if (!edited.pending) return;
      const version = await request(secret, 'HEAD');
      if (!version.ok && version.status !== 404) throw new Error('Version check failed');
      if (readCache().pending !== edited.pending) return;
      const condition = version.status === 404 ? { 'If-None-Match': '*' } :
        { 'If-Match': version.headers.get('ETag') };
      const saved = await request(secret, 'PUT',
        { ...condition, 'Content-Type': workbook.MIME }, workbook.write(edited.subjects));
      if (saved.status === 412) {
        schedule(450);
        return;
      }
      if (saved.status === 413) {
        report('엑셀 파일 용량이 커서 저장하지 못했어요. 과목이나 단원을 줄여 주세요.');
        return;
      }
      if (!saved.ok) throw new Error('Save failed');
      connected = true;
      if (readCache().pending === edited.pending) {
        writeCache({ subjects: edited.subjects, pending: null });
        report('엑셀 자동 저장 완료');
      }
    }

    async function run() {
      if (running) return;
      running = true;
      let failed = false;
      try {
        // 같은 브라우저의 탭들이 하나의 파일을 쓰므로 저장 순서를 맞춘다.
        if (navigator.locks) await navigator.locks.request(CACHE, sync);
        else await sync();
        retry = 1200;
      } catch {
        failed = true;
        report('엑셀 저장 서버 연결을 기다리고 있어요. 연결되면 자동으로 다시 시도해요.');
      } finally {
        running = false;
      }
      if (failed) {
        schedule(retry);
        retry = Math.min(retry * 2, 30000);
      } else if (!scheduled && readCache().pending &&
        readCache().pending !== lastRunPending) {
        schedule();
      }
    }

    window.addEventListener('online', () => schedule(0));
    window.addEventListener('storage', event => {
      if (event.key !== CACHE) return;
      const state = readCache();
      restore(state.subjects);
      if (state.pending) schedule();
      else report('엑셀 자동 저장 완료');
    });
    schedule(0);
    return { update };
  }

  return { start, readCache };
})();
