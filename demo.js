// 試玩模式：不連 Google，直接在這台電腦的瀏覽器裡執行同一份 Code.gs。
// 同一個瀏覽器開多個分頁（老師一頁、各組各一頁）就能模擬整個流程。
window.makeDemoApi = async function () {
  let code = window.DEMO_CODE;
  if (!code) {
    const r = await fetch('apps-script/Code.gs', { cache: 'no-store' });
    if (!r.ok) throw new Error('試玩模式缺少 demo-backend.js，請把它上傳到 GitHub');
    code = await r.text();
  }
  const LS = {
    get(k, d) { try { const v = localStorage.getItem(k); return v ? JSON.parse(v) : d; } catch (e) { return d; } },
    set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) { throw new Error('試玩模式的瀏覽器儲存空間滿了，請按「清除試玩資料」'); } }
  };
  const SK = 'sh_demo_sheets';
  function makeSheet(name) {
    const all = () => LS.get(SK, {});
    const rows = () => all()[name] || [];
    const save = r => { const a = all(); a[name] = r; LS.set(SK, a); };
    return {
      appendRow(row) { const r = rows(); r.push(row.map(x => x instanceof Date ? x.toISOString() : x)); save(r); },
      setFrozenRows() {},
      getLastRow() { return rows().length; },
      getRange(r, c, nr, nc) {
        return {
          getValues() { const rs = rows(); const o = []; for (let i = 0; i < (nr || 1); i++) { const row = rs[r - 1 + i] || []; const line = []; for (let j = 0; j < (nc || 1); j++) line.push(row[c - 1 + j] ?? ''); o.push(line); } return o; },
          getValue() { const rs = rows(); return (rs[r - 1] || [])[c - 1] ?? ''; },
          setValue(v) { const rs = rows(); rs[r - 1] = rs[r - 1] || []; rs[r - 1][c - 1] = v; save(rs); }
        };
      }
    };
  }
  const SpreadsheetApp = {
    getActiveSpreadsheet() {
      return {
        getSheetByName(n) { return LS.get(SK, {})[n] ? makeSheet(n) : null; },
        insertSheet(n) { const a = LS.get(SK, {}); a[n] = []; LS.set(SK, a); return makeSheet(n); }
      };
    }
  };
  const CacheService = { getScriptCache() { return { get() { return null; }, put() {} }; } };
  const LockService = { getScriptLock() { return { tryLock() { return true; }, releaseLock() {} }; } };
  const ContentService = { MimeType: { JSON: 'json' }, createTextOutput(s) { return { s, setMimeType() { return this; } }; } };
  const Utilities = {
    DigestAlgorithm: { SHA_256: 1 },
    computeDigest(_, s) { let h = 2166136261; const out = []; for (let k = 0; k < 8; k++) { for (let i = 0; i < s.length; i++) { h ^= s.charCodeAt(i) + k; h = Math.imul(h, 16777619); } out.push(h & 255, (h >> 8) & 255, (h >> 16) & 255, (h >> 24) & 255); } return out; },
    base64Decode(b64) { return { b64, length: Math.floor(b64.length * 0.75) }; },
    base64Encode(b) { return b.b64; },
    newBlob(bytes, type, name) { return { bytes, type, name }; }
  };
  const IK = 'sh_demo_img_';
  const folder = {
    getName() { return 'StuffHappens_photos'; },
    createFile(blob) {
      const id = 'demo' + Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
      LS.set(IK + id, 'data:' + blob.type + ';base64,' + blob.bytes.b64);
      return { getId() { return id; } };
    }
  };
  const DriveApp = {
    getFoldersByName() { let done = false; return { hasNext() { return !done; }, next() { done = true; return folder; } }; },
    createFolder() { return folder; },
    getFileById(id) {
      const d = LS.get(IK + id, null);
      if (!d) throw new Error('找不到照片');
      const m = d.match(/^data:([^;]+);base64,(.+)$/);
      return {
        getParents() { return { next() { return folder; } }; },
        getBlob() { return { getContentType() { return m[1]; }, getBytes() { return { b64: m[2] }; } }; }
      };
    }
  };
  const mod = new Function('SpreadsheetApp', 'CacheService', 'LockService', 'ContentService', 'Utilities', 'DriveApp',
    code + '\nreturn { doPost: doPost };')(SpreadsheetApp, CacheService, LockService, ContentService, Utilities, DriveApp);
  return async function (body) {
    await new Promise(r => setTimeout(r, 120));
    return JSON.parse(mod.doPost({ postData: { contents: JSON.stringify(body) } }).s);
  };
};
window.clearDemo = function () {
  try { Object.keys(localStorage).filter(k => k.startsWith('sh_demo_')).forEach(k => localStorage.removeItem(k)); } catch (e) {}
};
