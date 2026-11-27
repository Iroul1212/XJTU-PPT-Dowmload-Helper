// ==UserScript==
// @name         XJTU PPT Helper (multi-site)
// @namespace    https://XJTUPPTHelper.com/
// @version      1.6
// @description  学习空间/课堂平台：课件(附件)与录播视频解析、单个/整门课批量下载、导出直链、CSV/文本导出、面板内播放。
// @author       Monika & Noan Cliffe (Enhanced)
// @match        https://lms.xjtu.edu.cn/*
// @match        http://lms.xjtu.edu.cn/*
// @match        https://ispace.xjtu.edu.cn/*
// @match        http://ispace.xjtu.edu.cn/*
// @match        https://v-ispace.xjtu.edu.cn:*/*
// @match        http://v-ispace.xjtu.edu.cn:*/*
// @match        https://class.xjtu.edu.cn/*
// @match        http://class.xjtu.edu.cn/*
// @match        https://v-class.xjtu.edu.cn:*/*
// @match        http://v-class.xjtu.edu.cn:*/*
// @run-at       document-end
// @license      GPL
// @grant        none
// ==/UserScript==

(function () {
    'use strict';

    // ================= 工具 =================
    const sleep = ms => new Promise(r => setTimeout(r, ms));
    const qs = (s, r = document) => r.querySelector(s);
    const esc = (s = '') => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
    const csvE = (s = '') => '"' + String(s).replace(/"/g, '""') + '"';
    const fmtSize = n => { n = Number(n) || 0; return !n ? '' : (n >= 1e9 ? (n / 1e9).toFixed(2) + 'GB' : n >= 1e6 ? (n / 1e6).toFixed(1) + 'MB' : Math.round(n / 1024) + 'KB'); };
    const fmtDur = s => { s = Math.round(Number(s) || 0); if (!s) return ''; const h = Math.floor(s / 3600), m = Math.floor(s % 3600 / 60), x = s % 60; return (h ? h + ':' : '') + String(m).padStart(2, '0') + ':' + String(x).padStart(2, '0'); };
    const CAMERA = { INSTRUCTOR: '教师画面', ENCODER: '电脑画面', SCREEN: '屏幕画面', AUDIO: '音频' };

    // ================= 状态 =================
    let items = [];              // {kind:'video'|'attach', ...}
    let onlyScreen = false;
    let busy = false;
    let closed = false;
    const playerCache = new Map();
    const videoCache = new Map();

    // ================= 样式 =================
    const style = document.createElement('style');
    style.textContent = `
    #xjtu-h{position:fixed;top:24px;right:24px;z-index:2147483647;background:rgba(28,28,32,.94);color:#eaeaea;
      border:1px solid rgba(255,255,255,.18);border-radius:8px;box-shadow:0 6px 22px rgba(0,0,0,.45);
      width:500px;max-width:72vw;max-height:72vh;display:flex;flex-direction:column;resize:both;overflow:hidden;
      font:12px/1.45 system-ui,-apple-system,"Segoe UI",Roboto,sans-serif}
    #xjtu-h .hd{display:flex;justify-content:space-between;align-items:center;padding:6px 10px;background:rgba(0,0,0,.25);
      border-bottom:1px solid rgba(255,255,255,.15);cursor:move;user-select:none}
    #xjtu-h .hd b{font-size:13px}
    #xjtu-h .hd a{color:#999;text-decoration:none;margin-left:8px;font-weight:700}
    #xjtu-h .tb{display:flex;flex-wrap:wrap;gap:5px;padding:6px 10px;border-bottom:1px dashed rgba(255,255,255,.15)}
    #xjtu-h .btn{background:rgba(255,255,255,.1);border:1px solid transparent;border-radius:4px;padding:3px 7px;
      font-size:11.5px;cursor:pointer;color:#dfe6ee;text-decoration:none;display:inline-block}
    #xjtu-h .btn:hover{background:rgba(255,255,255,.2)}
    #xjtu-h .btn.pri{background:rgba(97,175,239,.28);border-color:rgba(97,175,239,.55);color:#bfe2ff}
    #xjtu-h .btn.on{background:rgba(80,220,140,.3);border-color:rgba(80,220,140,.6);color:#c8ffdc}
    #xjtu-h .st{padding:4px 10px;color:#9fb3c8;font-size:11px;min-height:16px;border-bottom:1px solid rgba(255,255,255,.08);word-break:break-all}
    #xjtu-h .bd{overflow:auto;padding:2px 10px 8px}
    #xjtu-h .row{padding:6px 0;border-bottom:1px solid rgba(255,255,255,.07)}
    #xjtu-h .nm{font-size:12.5px;color:#fff;word-break:break-all;margin-bottom:4px}
    #xjtu-h .mt{color:#8fa3b8;font-size:11px;margin-bottom:4px}
    #xjtu-h .lk{display:flex;gap:5px;flex-wrap:wrap}
    #xjtu-h a{color:#61afef;text-decoration:none}
    #xjtu-play{border:1px solid rgba(255,255,255,.15);border-radius:6px;margin:6px 0;background:#000;overflow:hidden}
    #xjtu-play .bar{display:flex;justify-content:space-between;padding:3px 8px;background:rgba(255,255,255,.07);font-size:11px}
    #xjtu-play iframe{display:block;width:100%;height:260px;border:0}
    `;
    document.documentElement.appendChild(style);

    // ================= 面板 =================
    function panel() {
        if (closed) return null;
        let p = qs('#xjtu-h');
        if (p) return p;
        p = document.createElement('div');
        p.id = 'xjtu-h';
        p.innerHTML = `
      <div class="hd" id="xjtu-drag"><b>📄 XJTU PPT Helper <span style="color:#8fa3b8;font-weight:400">v1.6</span></b>
        <span><a href="javascript:void 0" id="xjtu-min">—</a><a href="javascript:void 0" id="xjtu-x">✕</a></span></div>
      <div class="tb">
        <a class="btn pri" id="xjtu-batch" title="解析本课程全部录播并批量下载">📥 批量下载视频</a>
        <a class="btn" id="xjtu-links" title="导出本课程全部录播直链(txt)">📋 导出全部直链</a>
        <a class="btn" id="xjtu-screen" title="批量时只下载电脑画面(课件)">仅课件</a>
        <a class="btn" id="xjtu-once" title="下载当前活动的全部视频与附件">⬇ 一键下载本活动</a>
        <a class="btn pri" id="xjtu-cw" title="批量下载视频课件页所有文件">📥 批量下载课件</a>
        <a class="btn" id="xjtu-csv">CSV</a>
        <a class="btn" id="xjtu-txt">文本</a>
        <a class="btn" id="xjtu-re">🔄</a>
      </div>
      <div class="st" id="xjtu-st">正在探测…</div>
      <div class="bd" id="xjtu-bd"></div>`;
        document.body.appendChild(p);
        p.querySelector('#xjtu-x').onclick = () => { closed = true; p.remove(); };
        p.querySelector('#xjtu-min').onclick = e => {
            const open = p.style.height !== '34px';
            p.style.height = open ? '34px' : '';
            p.style.minHeight = open ? '34px' : '';
            p.style.overflow = open ? 'hidden' : '';
            e.target.textContent = open ? '✚' : '—';
        };
        drag(p, p.querySelector('#xjtu-drag'));
        p.querySelector('#xjtu-batch').onclick = () => batch(true);
        p.querySelector('#xjtu-links').onclick = () => batch(false);
        p.querySelector('#xjtu-screen').onclick = e => {
            onlyScreen = !onlyScreen;
            e.target.classList.toggle('on', onlyScreen);
            st(onlyScreen ? '批量：只下电脑画面(课件)' : '批量：全部机位');
        };
        p.querySelector('#xjtu-once').onclick = downloadThisActivity;
        p.querySelector('#xjtu-cw').onclick = downloadCoursewares;
        p.querySelector('#xjtu-csv').onclick = () => exportList('csv');
        p.querySelector('#xjtu-txt').onclick = () => exportList('txt');
        p.querySelector('#xjtu-re').onclick = () => { items = []; videoCache.clear(); render(); scanActivity(); };
        p.querySelector('#xjtu-bd').addEventListener('click', async ev => {
            const a = ev.target.closest('a[data-a]');
            if (!a) return;
            ev.preventDefault();
            const d = a.dataset;
            try {
                if (d.a === 'play') await play(d.aid, false);
                else if (d.a === 'embed') await play(d.aid, true);
                else if (d.a === 'dlvid') await downloadVideo(d.aid, d.cam || '');
                else if (d.a === 'dlfile') await downloadAttach(d.idx);
                else if (d.a === 'cplink') { const v = await pickVideo(d.aid, d.cam || ''); if (v) copy(v.downloadUrl, '直链已复制'); }
                else if (d.a === 'close') { const b = qs('#xjtu-play'); if (b) b.remove(); }
            } catch (e) { st('异常：' + e.message); }
        });
        return p;
    }
    function drag(el, h) {
        let on = false, sx = 0, sy = 0, ox = 0, oy = 0;
        h.addEventListener('mousedown', e => {
            if (e.target.tagName === 'A') return;
            on = true; sx = e.clientX; sy = e.clientY; ox = el.offsetLeft; oy = el.offsetTop;
            el.style.right = 'auto'; el.style.bottom = 'auto';
        });
        document.addEventListener('mousemove', e => { if (!on) return; el.style.left = (ox + e.clientX - sx) + 'px'; el.style.top = (oy + e.clientY - sy) + 'px'; });
        document.addEventListener('mouseup', () => on = false);
    }
    function st(m) { const e = qs('#xjtu-st'); if (e) e.textContent = m; }

    async function copy(t, msg) {
        try { await navigator.clipboard.writeText(t); st(msg || '已复制'); }
        catch (e) { st('复制失败：' + e.message); }
    }

    // ================= 下载 =================
    async function fetchDownload(urls, name) {
        for (const u of urls) {
            if (!u) continue;
            try {
                const r = await fetch(u, { credentials: 'same-origin' });
                if (!r.ok) continue;
                const ct = (r.headers.get('content-type') || '').toLowerCase();
                if (ct.includes('json') || ct.includes('text/html')) continue;
                const blob = await r.blob();
                if (!blob.size) continue;
                const a = document.createElement('a');
                a.href = URL.createObjectURL(blob);
                a.download = name || 'download';
                a.style.display = 'none';
                document.body.appendChild(a); a.click();
                setTimeout(() => { a.remove(); URL.revokeObjectURL(a.href); }, 4000);
                return true;
            } catch (e) { }
        }
        return false;
    }
    function direct(url, name) {
        const a = document.createElement('a');
        a.href = url; if (name) a.download = name; a.rel = 'noopener'; a.style.display = 'none';
        document.body.appendChild(a); a.click();
        setTimeout(() => a.remove(), 1500);
    }

    // 视频：player-url -> rms embed-token -> capture detail -> download_url
    async function resolveVideos(aid) {
        aid = String(aid);
        const hit = videoCache.get(aid);
        if (hit && Date.now() - hit.at < 3e5) return hit.videos;
        const p = await (await fetch('/api/lessons/' + aid + '/player-url?from_page=course', { credentials: 'same-origin' })).json().catch(() => null);
        if (!p || !p.url) throw new Error('无播放器地址');
        const u = new URL(p.url);
        const jwt = u.searchParams.get('token');
        const m = u.pathname.match(/lesson-activity\/([^/]+)/) || u.pathname.match(/captures\/([^/]+)/);
        if (!m) throw new Error('无 capture code');
        const t = await (await fetch('https://rms-v5.xjtu.edu.cn/api/v1/auth/embed-token?token=' + encodeURIComponent(jwt))).json().catch(() => null);
        if (!t || !t.data) throw new Error('令牌失败');
        const d = await (await fetch('https://rms-v5.xjtu.edu.cn/api/embed/lesson-activities/captures/' + m[1] + '?lesson_activity_id=' + aid, { headers: { Authorization: 'Bearer ' + t.data } })).json().catch(() => null);
        if (!d || !d.data) throw new Error('视频信息失败');
        const base = (d.data.name || '录播').replace(/[\\/:*?"<>|]/g, '_');
        const vids = (d.data.lesson_videos || []).filter(v => v.download_url).map(v => ({
            label: v.label || v.camera_type || 'VIDEO',
            downloadUrl: v.download_url,
            size: v.size || 0,
            fileName: base + '-' + (CAMERA[String(v.label || '').toUpperCase()] || v.label || 'video') + '-' + aid + '.mp4'
        }));
        if (!vids.length) throw new Error('无可下载视频');
        videoCache.set(aid, { at: Date.now(), videos: vids });
        return vids;
    }
    async function pickVideo(aid, cam) {
        const v = await resolveVideos(aid);
        return cam ? (v.find(x => String(x.label).toUpperCase() === String(cam).toUpperCase()) || v[0]) : v[0];
    }
    async function downloadVideo(aid, cam) {
        const vids = await resolveVideos(aid);
        const use = cam ? vids.filter(v => String(v.label).toUpperCase() === String(cam).toUpperCase()) : vids;
        for (let i = 0; i < (use.length ? use : vids).length; i++) {
            const v = (use.length ? use : vids)[i];
            st('下载 ' + (i + 1) + '/' + (use.length || vids.length) + '：' + v.fileName);
            direct(v.downloadUrl, v.fileName);
            await sleep(900);
        }
        st('已下发 ' + (use.length || vids.length) + ' 个视频下载');
    }

    // 附件：多个候选端点依次尝试（不同版本接口路径不一样）
    function attachUrls(o) {
        const list = [];
        const uid = o.uploadId, rid = o.refId, aid = o.activityId;
        if (uid) {
            list.push('/api/uploads/' + uid + '/blob');
            list.push('/api/uploads/' + uid + '/download');
            list.push('/api/uploads/' + uid + '/file');
            list.push('/api/uploads/' + uid + '/preview/aliyun?preview=true&refer_id=' + aid + '&refer_type=learning_activity');
        }
        if (rid) {
            list.push('/api/uploads/reference/' + rid + '/blob');
            list.push('/api/uploads/reference/' + rid + '/download');
        }
        return list;
    }
    async function downloadAttach(idx) {
        const it = items[Number(idx)];
        if (!it) return;
        st('下载附件：' + it.name);
        const ok = await fetchDownload(attachUrls(it), it.name);
        st(ok ? '已下载：' + it.name : '附件下载失败（接口可能已变）：' + it.name);
    }

    // ================= 画面 =================
    function render() {
        const p = panel(); if (!p) return;
        const bd = p.querySelector('#xjtu-bd');
        if (!items.length) { bd.innerHTML = '<div class="mt">未探测到课件或录播。整门课批量请用“📥 批量下载视频”。</div>'; return; }
        const rows = items.map((it, i) => {
            if (it.kind === 'video') {
                const meta = [it.camera ? (CAMERA[it.camera] || it.camera) : '', fmtDur(it.duration), fmtSize(it.size)].filter(Boolean).join(' · ');
                return `<div class="row"><div class="nm">🎬 ${esc(it.name)}</div>${meta ? `<div class="mt">${esc(meta)}</div>` : ''}
          <div class="lk">
            <a class="btn" data-a="play" data-aid="${esc(it.activityId)}">▶ 播放</a>
            <a class="btn" data-a="dlvid" data-aid="${esc(it.activityId)}" data-cam="${esc(it.camera || '')}">⬇ 下载</a>
            <a class="btn" data-a="cplink" data-aid="${esc(it.activityId)}" data-cam="${esc(it.camera || '')}">📋 直链</a>
            <a class="btn" data-a="embed" data-aid="${esc(it.activityId)}">🎬 内嵌</a>
          </div></div>`;
            }
            return `<div class="row"><div class="nm">📄 ${esc(it.name)}</div>
          <div class="mt">${[it.mime, fmtSize(it.size)].filter(Boolean).join(' · ')}</div>
          <div class="lk">
            <a class="btn" data-a="dlfile" data-idx="${i}">⬇ 下载</a>
          </div></div>`;
        });
        bd.innerHTML = rows.join('');
        const nv = items.filter(x => x.kind === 'video').length;
        st('已解析 ' + items.length + ' 项（附件 ' + (items.length - nv) + ' / 视频 ' + nv + '）');
    }

    // ================= 活动数据 =================
    function activityId() {
        const m = (location.hash || '').match(/#\/?(\d{3,})/);
        if (m) return m[1];
        const p = location.pathname.match(/learning-activity\/(\d+)/);
        return p ? p[1] : null;
    }
    function collectFrom(obj, aid) {
        if (!obj || typeof obj !== 'object') return;
        const title = obj.title || obj.name || ('活动 ' + aid);
        const out = [];
        const pushAttach = (name, uploadId, refId, size, mime) => out.push({
            kind: 'attach', key: 'a:' + (uploadId || 'r' + refId) + ':' + name, name: name || '未命名',
            uploadId: uploadId || null, refId: refId || null, size: size || 0, mime: mime || '', activityId: aid
        });
        if (Array.isArray(obj.uploads)) {
            obj.uploads.forEach(u => pushAttach(u.name, u.id, u.reference_id, u.size, u.mimetype));
        }
        if (Array.isArray(obj.upload_references)) {
            obj.upload_references.forEach(r => pushAttach(r.name || (r.upload && r.upload.name), (r.upload && r.upload.id) || r.upload_id, r.id, r.upload && r.upload.size, r.upload && r.upload.mimetype));
        }
        const suite = obj.video_suite;
        if (suite && Array.isArray(suite.videos)) {
            suite.videos.forEach(v => out.push({
                kind: 'video', key: 'v:' + aid + ':' + (v.camera_type || v.label || ''),
                name: title + ' · ' + (CAMERA[String(v.camera_type || v.label || '').toUpperCase()] || v.camera_type || '视频'),
                camera: v.camera_type || v.label || '', activityId: aid,
                duration: (obj.data && obj.data.duration) || 0
            }));
        }
        if (obj.lesson_resource && !suite) {
            out.push({ kind: 'video', key: 'v:' + aid + ':rec', name: title + ' · 录播', camera: '', activityId: aid, duration: (obj.data && obj.data.duration) || 0 });
        }
        if (out.length) {
            const map = new Map(items.map(i => [i.key, i]));
            out.forEach(o => map.set(o.key, Object.assign({}, map.get(o.key) || {}, o)));
            items = Array.from(map.values());
            render();
        }
    }
    async function scanActivity() {
        const aid = activityId();
        if (!aid) { render(); return; }
        for (const u of ['/api/activities/' + aid + '?sub_course_id=0', '/api/activities/' + aid, '/api/activities/' + aid + '/upload_references']) {
            try {
                const r = await fetch(u, { credentials: 'same-origin' });
                if (!r.ok) continue;
                const d = await r.json().catch(() => null);
                if (!d) continue;
                if (Array.isArray(d.references)) collectFrom({ upload_references: d.references, title: '活动 ' + aid }, aid);
                collectFrom(d, aid);
            } catch (e) { }
        }
        render();
    }


    // ================= 课件页批量（courseware） =================
    async function listCoursewares(cid) {
        const cond = encodeURIComponent(JSON.stringify({ category: null, class_ids: [], itemsSortBy: { predicate: 'chapter', reverse: false }, ignore_activity_types: ['lesson'] }));
        const out = [];
        let page = 1, pages = 1;
        while (page <= pages && page <= 40) {
            const r = await fetch('/api/course/' + cid + '/coursewares?conditions=' + cond + '&page=' + page + '&page_size=100', { credentials: 'same-origin' });
            if (!r.ok) break;
            const d = await r.json().catch(() => null);
            if (!d || !Array.isArray(d.activities)) break;
            pages = d.pages || 1;
            for (const a of d.activities) {
                for (const u of (a.uploads || [])) {
                    out.push({ id: u.id, name: u.name || a.title || ('file' + u.id), size: u.size || 0, title: a.title || '' });
                }
            }
            page++;
        }
        return out;
    }
    async function downloadCoursewares() {
        if (busy) { st('正在处理…'); return; }
        const cid = courseId();
        if (!cid) { st('请在课程页面使用（/course/<ID>/courseware）'); return; }
        busy = true;
        try {
            const files = await listCoursewares(cid);
            if (!files.length) { st('本课课件页没有可下载文件'); return; }
            st('共 ' + files.length + ' 个课件（' + fmtSize(files.reduce((s, f) => s + f.size, 0)) + '），开始下载…');
            let ok = 0;
            for (let i = 0; i < files.length; i++) {
                const f = files[i];
                st('下载 ' + (i + 1) + '/' + files.length + '：' + f.name);
                if (await fetchDownload(['/api/uploads/' + f.id + '/blob', '/api/uploads/' + f.id + '/download'], f.name)) ok++;
                await sleep(600);
            }
            st('完成：' + ok + '/' + files.length + ' 个课件已下载');
        } catch (e) { st('课件下载失败：' + e.message); }
        finally { busy = false; }
    }

    // ================= 整门课批量 =================
    function courseId() { return (location.pathname.match(/\/course\/(\d+)/) || [])[1] || null; }
    function findLessons(node, out, depth) {
        out = out || []; depth = depth || 0;
        if (!node || typeof node !== 'object' || depth > 9) return out;
        if (Array.isArray(node)) { node.forEach(n => findLessons(n, out, depth + 1)); return out; }
        const t = String(node.type || '').toLowerCase();
        if ((t === 'lesson' || node.video_suite || node.lesson_resource) && node.id) {
            out.push({ id: node.id, title: node.title || node.name || ('活动 ' + node.id), start: node.start_time || '' });
        }
        Object.values(node).forEach(v => { if (v && typeof v === 'object') findLessons(v, out, depth + 1); });
        return out;
    }
    async function listLessons(cid) {
        const seen = new Map();
        for (const u of ['/api/courses/' + cid + '/activities?sub_course_id=0', '/api/courses/' + cid + '/activities', '/api/courses/' + cid + '/modules']) {
            try {
                const r = await fetch(u, { credentials: 'same-origin' });
                if (!r.ok) continue;
                findLessons(await r.json()).forEach(l => { if (!seen.has(String(l.id))) seen.set(String(l.id), l); });
            } catch (e) { }
        }
        return Array.from(seen.values()).sort((a, b) => String(a.start).localeCompare(String(b.start)));
    }
    async function collectAll(cid) {
        const lessons = await listLessons(cid);
        if (!lessons.length) throw new Error('未找到录播活动（请在课程页面使用）');
        const rows = [];
        for (let i = 0; i < lessons.length; i++) {
            st('解析 ' + (i + 1) + '/' + lessons.length + '：' + lessons[i].title);
            try {
                const vids = await resolveVideos(lessons[i].id);
                let use = vids;
                if (onlyScreen) { const s = vids.filter(v => /ENCODER|SCREEN/i.test(v.label)); if (s.length) use = s; }
                use.forEach(v => rows.push(Object.assign({ title: lessons[i].title }, v)));
            } catch (e) { rows.push({ title: lessons[i].title, err: e.message }); }
        }
        return rows;
    }
    async function batch(download) {
        if (busy) { st('正在处理…'); return; }
        const cid = courseId();
        if (!cid) { st('请在课程页面使用（地址栏需含 /course/<ID>/）'); return; }
        busy = true;
        try {
            const rows = await collectAll(cid);
            const ok = rows.filter(r => r.downloadUrl), bad = rows.filter(r => r.err);
            if (!ok.length) { st('没有解析到可下载视频' + (bad[0] ? '：' + bad[0].err : '')); return; }
            if (download) {
                st('共 ' + ok.length + ' 个文件（' + fmtSize(ok.reduce((s, r) => s + r.size, 0)) + '），开始下发…');
                for (let i = 0; i < ok.length; i++) {
                    st('下载 ' + (i + 1) + '/' + ok.length + '：' + ok[i].fileName);
                    direct(ok[i].downloadUrl, ok[i].fileName);
                    await sleep(1200);
                }
                st('已下发 ' + ok.length + ' 个任务' + (bad.length ? '，失败 ' + bad.length : ''));
            } else {
                const txt = ok.map(r => [r.title, r.label, fmtSize(r.size), r.downloadUrl].join('\t')).join('\n')
                    + (bad.length ? '\n# 失败:\n' + bad.map(r => r.title + '\t' + r.err).join('\n') : '');
                const a = document.createElement('a');
                a.href = URL.createObjectURL(new Blob([txt], { type: 'text/plain;charset=utf-8' }));
                a.download = '录播直链_' + cid + '_' + ok.length + '条.txt';
                document.body.appendChild(a); a.click();
                setTimeout(() => { a.remove(); URL.revokeObjectURL(a.href); }, 3000);
                await copy(txt, '已导出 ' + ok.length + ' 条直链（txt 已下载并复制）');
            }
        } catch (e) { st('批量失败：' + e.message); }
        finally { busy = false; }
    }

    // ================= 本活动一键下载（视频 + 附件） =================
    async function downloadThisActivity() {
        const aids = Array.from(new Set(items.filter(i => i.kind === 'video').map(i => String(i.activityId))));
        let okv = 0, okf = 0;
        for (const aid of aids) {
            try {
                const vids = await resolveVideos(aid);
                const use = onlyScreen ? (vids.filter(v => /ENCODER|SCREEN/i.test(v.label)).length ? vids.filter(v => /ENCODER|SCREEN/i.test(v.label)) : vids) : vids;
                for (const v of use) { direct(v.downloadUrl, v.fileName); okv++; await sleep(900); }
            } catch (e) { st('视频失败：' + e.message); }
        }
        for (let i = 0; i < items.length; i++) {
            if (items[i].kind !== 'attach') continue;
            st('附件 ' + (okf + 1) + '：' + items[i].name);
            if (await fetchDownload(attachUrls(items[i]), items[i].name)) okf++;
            await sleep(400);
        }
        st('完成：视频 ' + okv + ' 个，附件 ' + okf + '/' + items.filter(i => i.kind === 'attach').length + ' 个');
    }

    // ================= 导出 =================
    async function exportList(kind) {
        if (!items.length) { st('无数据'); return; }
        let t = '';
        if (kind === 'csv') {
            t = ['kind', 'name', 'activity_id', 'camera', 'download_url'].map(csvE).join(',') + '\n' +
                items.map(i => [i.kind, i.name, i.activityId || '', i.camera || '', i.kind === 'video' ? (videoCache.get(String(i.activityId)) ? '' : '') : attachUrls(i)[0]].map(csvE).join(',')).join('\n');
        } else {
            t = items.map(i => i.name + '\t' + (i.kind === 'video' ? '/api/lessons/' + i.activityId + '/player-url' : attachUrls(i)[0])).join('\n');
        }
        await copy(t, '已复制 ' + items.length + ' 项');
    }

    // ================= 播放 =================
    async function play(aid, inline) {
        let u = playerCache.get(String(aid));
        if (!u) {
            const d = await (await fetch('/api/lessons/' + aid + '/player-url?from_page=course', { credentials: 'same-origin' })).json().catch(() => null);
            if (!d || !d.url) { st('取播放器地址失败'); return; }
            u = d.url; playerCache.set(String(aid), u);
        }
        if (!inline) { window.open(u, '_blank'); return; }
        const p = panel(); const bd = p.querySelector('#xjtu-bd');
        let box = qs('#xjtu-play');
        if (!box) { box = document.createElement('div'); box.id = 'xjtu-play'; bd.insertBefore(box, bd.firstChild); }
        box.innerHTML = '<div class="bar"><span>🎬 面板内播放</span><a href="javascript:void 0" data-a="close">关闭</a></div><iframe src="' + esc(u) + '" allow="autoplay;fullscreen"></iframe>';
    }

    // ================= 启动 =================
    function boot() {
        panel();
        scanActivity();
        window.addEventListener('hashchange', () => { items = []; render(); scanActivity(); });
        setTimeout(scanActivity, 1500);
    }
    if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', boot); else boot();
})();

