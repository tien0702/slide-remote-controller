/* Trình Chiếu Từ Xa — laptop chiếu PDF, điện thoại điều khiển qua WebRTC (PeerJS). */
(function () {
  'use strict';

  const PREFIX = 'tcvn-remote-';
  const CODE_CHARS = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789';
  const THUMB_W = 480;
  const PPTX_LIB = 'https://cdn.jsdelivr.net/npm/pptx-preview@1.0.7/dist/pptx-preview.umd.js';
  function loadScript(src) {
    return new Promise((resolve, reject) => {
      if (document.querySelector('script[data-src="' + src + '"]')) { resolve(); return; }
      const el = document.createElement('script');
      el.src = src; el.dataset.src = src; el.async = true;
      el.onload = () => resolve(); el.onerror = () => { el.remove(); reject(new Error('load')); };
      document.head.appendChild(el);
    });
  }
  const $ = id => document.getElementById(id);
  const clamp = (i, n) => Math.max(0, Math.min(n - 1, i | 0));

  const store = {
    get(k, d) { try { const v = localStorage.getItem('tc.' + k); return v === null ? d : JSON.parse(v); } catch (e) { return d; } },
    set(k, v) { try { localStorage.setItem('tc.' + k, JSON.stringify(v)); } catch (e) {} }
  };

  function show(id) {
    document.querySelectorAll('.view').forEach(v => { v.hidden = v.id !== id; });
  }

  let toastTimer = null;
  function toast(text, ms) {
    const t = $('toast');
    t.textContent = text;
    t.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => { t.hidden = true; }, ms || 2600);
  }

  function newCode() {
    let s = '';
    const a = new Uint32Array(6);
    crypto.getRandomValues(a);
    for (let i = 0; i < 6; i++) s += CODE_CHARS[a[i] % CODE_CHARS.length];
    return s;
  }
  const cleanCode = s => (s || '').toUpperCase().replace(/[^A-Z0-9]/g, '').slice(0, 6);
  const fmt = ms => {
    const s = Math.max(0, Math.floor(ms / 1000));
    const h = Math.floor(s / 3600), m = Math.floor((s % 3600) / 60), sec = s % 60;
    return (h ? h + ':' + String(m).padStart(2, '0') : String(m).padStart(2, '0')) + ':' + String(sec).padStart(2, '0');
  };
  const fmtShort = ms => { const s = Math.floor(ms / 1000); return Math.floor(s / 60) + ':' + String(s % 60).padStart(2, '0'); };

  /* Làm sạch HTML slide nhận từ laptop trước khi hiển thị (bỏ script, sự kiện, liên kết javascript:) */
  function sanitizeHtml(html) {
    const tpl = document.createElement('template');
    tpl.innerHTML = html;
    tpl.content.querySelectorAll('script, iframe, object, embed, link, meta, style, base, form').forEach(n => n.remove());
    tpl.content.querySelectorAll('*').forEach(el => {
      Array.from(el.attributes).forEach(a => {
        const n = a.name.toLowerCase(), v = (a.value || '').trim().toLowerCase();
        if (n.startsWith('on') || ((n === 'href' || n === 'src' || n === 'xlink:href') && v.startsWith('javascript:'))) el.removeAttribute(a.name);
      });
    });
    return tpl.content;
  }
  function fitSnap(host) {
    const snap = host.querySelector('.snap');
    if (!snap) return;
    const w = +snap.dataset.w, h = +snap.dataset.h;
    const s = Math.min(host.clientWidth / w, host.clientHeight / h) || 0;
    snap.style.transform = 'translate(' + ((host.clientWidth - w * s) / 2) + 'px,' + ((host.clientHeight - h * s) / 2) + 'px) scale(' + s + ')';
  }
  /* Vẽ ảnh xem trước vào một ô: ảnh JPEG (PDF) hoặc HTML (PowerPoint). Trả về true nếu có ảnh. */
  function paintThumb(el, url, snapData) {
    el.textContent = '';
    el.classList.remove('snap-host');
    el.style.backgroundImage = url ? 'url("' + url + '")' : '';
    if (url) return true;
    if (!snapData) return false;
    const snap = document.createElement('div');
    snap.className = 'snap';
    snap.dataset.w = snapData.w; snap.dataset.h = snapData.h;
    snap.style.width = snapData.w + 'px'; snap.style.height = snapData.h + 'px';
    snap.appendChild(snapData.frag.cloneNode(true));
    el.classList.add('snap-host');
    el.appendChild(snap);
    fitSnap(el);
    return true;
  }

  function librariesReady() {
    const missing = [];
    if (!window.Peer) missing.push('PeerJS');
    return missing;
  }

  /* =====================================================================
     CLASS DESK: mở từ công cụ giảng dạy (?classdesk), nhận file qua postMessage
     và báo slide đang chiếu cho cửa sổ Class Desk.
     ===================================================================== */
  const Embed = {
    on: new URLSearchParams(location.search).has('classdesk') && !!window.opener,
    origin: null,
    post(m) {
      if (!this.origin || !window.opener) return;
      try { window.opener.postMessage(Object.assign({ from: 'slide-remote' }, m), this.origin); } catch (e) {}
    }
  };

  /* =====================================================================
     LAPTOP: trang chủ + màn chiếu
     ===================================================================== */
  const Host = {
    pdf: null, count: 0, title: '', notes: [], index: 0,
    blank: 'none', qr: true, thumbs: [], conns: new Set(), peer: null, code: '',
    renderToken: 0, cache: new Map(), cacheKey: '',

    initHome() {
      show('home');
      const st = { pdf: null, pptx: null, txt: null };
      const ext = f => (f.name.split('.').pop() || '').toLowerCase();
      const update = () => {
        const slide = st.pdf || st.pptx;
        const notes = st.pdf ? (st.pptx || st.txt) : (st.txt || st.pptx);
        $('slideName').textContent = slide ? slide.name : 'Chưa có file';
        $('slidePick').classList.toggle('set', !!slide);
        $('slideHow').textContent = st.pdf ? 'Hiển thị từ PDF (chính xác nhất)' : st.pptx ? 'Hiển thị trực tiếp từ PowerPoint' : 'PowerPoint (.pptx) hoặc PDF';
        $('notesName').textContent = notes ? notes.name : 'Chưa có';
        $('notesPick').classList.toggle('set', !!notes);
        $('notesHow').textContent = notes ? (ext(notes) === 'pptx' ? 'Ghi chú người thuyết trình trong PowerPoint' : 'Mỗi slide một đoạn, ngăn bằng dòng ---') : 'Lấy từ file PowerPoint, hoặc file .txt';
        $('startBtn').disabled = !slide;
        $('clearBtn').hidden = !(st.pdf || st.pptx || st.txt);
        if (!slide && st.txt) this.msg('Đã nhận file ghi chú. Thả thêm file PowerPoint hoặc PDF của bộ slide để bắt đầu.');
        else if (st.pptx && !st.pdf) this.msg('Sẵn sàng. Slide sẽ hiển thị trực tiếp từ PowerPoint, phông chữ hoặc hiệu ứng có thể khác đôi chút. Muốn chính xác tuyệt đối, thả thêm file PDF của cùng bộ slide.', 'ok');
        else if (st.pdf) this.msg('Sẵn sàng. Slide hiển thị từ PDF' + (notes ? ', ghi chú lấy từ “' + notes.name + '”.' : '. Chưa có ghi chú: thả thêm file .pptx nếu muốn xem ghi chú trên điện thoại.'), 'ok');
        else this.msg('');
      };
      const take = files => {
        const list = Array.from(files || []);
        let used = 0;
        list.forEach(f => {
          const e = ext(f);
          if (e === 'pdf') { st.pdf = f; used++; }
          else if (e === 'pptx') { st.pptx = f; used++; }
          else if (e === 'txt' || e === 'md') { st.txt = f; used++; }
          else if (['ppt', 'key', 'odp', 'pps', 'ppsx'].includes(e)) toast('Chưa đọc được file .' + e + '. Hãy lưu lại thành .pptx hoặc xuất PDF.', 5000);
          else toast('Không dùng được file “' + f.name + '”. Hãy chọn .pptx, .pdf hoặc .txt', 4000);
        });
        if (used) { const d = $('drop'); d.classList.remove('got'); void d.offsetWidth; d.classList.add('got'); toast('Đã nhận ' + list.filter(f => ['pdf', 'pptx', 'txt', 'md'].includes(ext(f))).map(f => f.name).join(', ')); }
        update();
      };
      $('slideInput').addEventListener('change', e => { take(e.target.files); e.target.value = ''; });

      /* Kéo thả ở bất cứ đâu trên trang */
      let depth = 0;
      const hasFiles = e => !!(e.dataTransfer && Array.from(e.dataTransfer.types || []).includes('Files'));
      document.addEventListener('dragenter', e => { if (!hasFiles(e)) return; e.preventDefault(); depth++; document.body.classList.add('dragging'); });
      document.addEventListener('dragleave', e => { if (!hasFiles(e)) return; depth = Math.max(0, depth - 1); if (!depth) document.body.classList.remove('dragging'); });
      document.addEventListener('dragover', e => { if (!hasFiles(e)) return; e.preventDefault(); e.dataTransfer.dropEffect = $('home').hidden ? 'none' : 'copy'; });
      document.addEventListener('drop', e => {
        if (!hasFiles(e)) return;
        e.preventDefault();
        depth = 0; document.body.classList.remove('dragging');
        if (!$('home').hidden) take(e.dataTransfer.files);
      });

      $('clearBtn').addEventListener('click', () => { st.pdf = st.pptx = st.txt = null; update(); });
      if (Embed.on) {
        addEventListener('message', e => {
          const d = e.data;
          if (e.source !== window.opener || !d || d.type !== 'tc:load' || !Array.isArray(d.files)) return;
          Embed.origin = e.origin;
          st.pdf = st.pptx = st.txt = null;
          take(d.files);
          if (st.pdf || st.pptx) this.load(st);
        });
        this.msg('Đang nhận slide từ Class Desk…');
        try { window.opener.postMessage({ from: 'slide-remote', type: 'tc:ready' }, '*'); } catch (e) {}
      }
      $('startBtn').addEventListener('click', () => this.load(st));
      const demoBtn = $('demoBtn');
      if (demoBtn) demoBtn.addEventListener('click', () => { location.hash = 'demo'; location.reload(); });
      update();
    },

    msg(text, kind) { const m = $('homeMsg'); m.textContent = text; m.className = 'msg ' + (kind || ''); m.hidden = !text; },

    async readNotes(file) {
      if (file.name.toLowerCase().endsWith('.pptx')) {
        const zip = await JSZip.loadAsync(await file.arrayBuffer());
        return NotesParser.notesFromPptxZip(zip, s => new DOMParser().parseFromString(s, 'application/xml'));
      }
      const notes = NotesParser.notesFromText(await file.text());
      return { notes, hidden: 0, all: notes.map(n => ({ hidden: false, notes: n })) };
    },

    async load(st) {
      if (document.body.classList.contains('demo')) { toast('Bản xem thử: hãy mở web trên GitHub Pages để chọn file thật.', 4000); return; }
      const need = [];
      if (!window.Peer) need.push('PeerJS');
      if (st.pdf && !window.pdfjsLib) need.push('pdf.js');
      if ((st.pptx || st.txt) && !window.JSZip) need.push('JSZip');
      if (need.length) { this.msg('Không tải được thư viện ' + need.join(', ') + '. Kiểm tra kết nối mạng rồi tải lại trang.', 'err'); return; }
      $('startBtn').disabled = true;
      let warn = '';
      try {
        if (st.pdf) {
          this.msg('Đang mở PDF…');
          pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
          try {
            this.pdf = await pdfjsLib.getDocument({ data: new Uint8Array(await st.pdf.arrayBuffer()) }).promise;
          } catch (e) { throw new Error('Không mở được file PDF này. Hãy xuất lại PDF từ phần mềm trình chiếu.'); }
          this.mode = 'pdf';
          this.count = this.pdf.numPages;
          this.title = st.pdf.name.replace(/\.pdf$/i, '');
          this.notes = new Array(this.count).fill('');
          const nf = st.pptx || st.txt;
          if (nf) {
            this.msg('Đang đọc ghi chú…');
            try {
              const r = await this.readNotes(nf);
              if (r.hidden) warn += 'Đã bỏ qua ' + r.hidden + ' slide ẩn trong PowerPoint. ';
              if (r.notes.length !== this.count) warn += 'File ghi chú có ' + r.notes.length + ' slide nhưng PDF có ' + this.count + ' trang, ghi chú có thể bị lệch.';
              for (let i = 0; i < this.count; i++) this.notes[i] = r.notes[i] || '';
            } catch (e) { warn = 'Không đọc được ghi chú (' + (e.message || 'lỗi file') + '). Vẫn chiếu được slide.'; }
          }
        } else {
          this.msg('Đang mở PowerPoint… (lần đầu có thể mất vài giây)');
          await this.loadPptx(st.pptx);
          if (st.txt) {
            const r = await this.readNotes(st.txt);
            for (let i = 0; i < this.count; i++) this.notes[i] = r.notes[i] || '';
          }
          if (this.pptxHidden) warn += 'Đã bỏ qua ' + this.pptxHidden + ' slide ẩn. ';
        }
      } catch (e) {
        this.msg(e.message || 'Không mở được file.', 'err');
        $('startBtn').disabled = false;
        return;
      }
      this.thumbs = new Array(this.count).fill(null);
      this.enterScreen();
      if (warn) toast(warn, 7000);
      this.makeThumbs();
    },

    /* ---------- chế độ PowerPoint: hiển thị .pptx trực tiếp ---------- */
    async loadPptx(file) {
      try { await loadScript(PPTX_LIB); } catch (e) {}
      if (!window.pptxPreview) throw new Error('Không tải được bộ hiển thị PowerPoint. Kiểm tra mạng, hoặc dùng file PDF.');
      this.pptxBuf = await file.arrayBuffer();
      let info;
      try {
        const zip = await JSZip.loadAsync(this.pptxBuf.slice(0));
        info = await NotesParser.notesFromPptxZip(zip, s => new DOMParser().parseFromString(s, 'application/xml'));
        /* [Content_Types].xml có thể khai báo phần không có trong gói (PptxGenJS ghi thừa slideMasterN.xml).
           PowerPoint bỏ qua, nhưng pptx-preview gặp lỗi và trả về 0 slide, nên lọc bỏ trước khi hiển thị. */
        let dirty = false;
        const ct = zip.file('[Content_Types].xml');
        if (ct) {
          const xml = await ct.async('string');
          const fixed = xml.replace(/<Override\b[^>]*PartName="\/([^"]+)"[^>]*\/>/g, (m, p) => (zip.file(p) ? m : ''));
          if (fixed !== xml) { zip.file('[Content_Types].xml', fixed); dirty = true; }
        }
        /* pptx-preview đọc màu nền của layout mà không qua bảng clrMap của master: nền dùng schemeClr
           tx1/bg1/tx2/bg2 (VD slide tiêu đề nền tối) bị hiển thị thành trắng. Đổi sẵn sang tên màu theme. */
        const map = { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' };
        const master = zip.file(/^ppt\/slideMasters\/slideMaster\d+\.xml$/)[0];
        if (master) {
          const tag = ((await master.async('string')).match(/<p:clrMap\b[^>]*>/) || [''])[0];
          tag.replace(/\b(bg1|tx1|bg2|tx2)="(\w+)"/g, (m, k, v) => { map[k] = v; return m; });
        }
        for (const f of zip.file(/^ppt\/(slideLayouts\/slideLayout|slides\/slide)\d+\.xml$/)) {
          const x = await f.async('string');
          const y = x.replace(/<p:bg>[\s\S]*?<\/p:bg>/, bg => bg.replace(/(<a:schemeClr\s+val=")(bg1|tx1|bg2|tx2)"/g, (m, a, v) => a + map[v] + '"'));
          if (y !== x) { zip.file(f.name, y); dirty = true; }
        }
        if (dirty) this.pptxBuf = await zip.generateAsync({ type: 'arraybuffer' });
      } catch (e) { throw new Error('File PowerPoint bị lỗi hoặc không phải .pptx. Hãy mở bằng PowerPoint và lưu lại.'); }
      this.ratio = info.size.cy / info.size.cx;
      const th = Math.round(THUMB_W * this.ratio);
      this.thumbPrev = pptxPreview.init($('pptxThumbs'), { width: THUMB_W, height: th, mode: 'slide' });
      try { await this.thumbPrev.load(this.pptxBuf.slice(0)); }
      catch (e) { throw new Error('Không hiển thị được file PowerPoint này. Hãy xuất PDF rồi thả cả PDF và .pptx.'); }
      const total = this.thumbPrev.slideCount;
      let vis = info.all.map((x, i) => (x.hidden ? -1 : i)).filter(i => i >= 0);
      if (total !== info.all.length) vis = Array.from({ length: total }, (_, i) => i);
      if (!vis.length) throw new Error('File PowerPoint không có slide nào để chiếu.');
      this.vis = vis;
      this.pptxHidden = total === info.all.length ? info.hidden : 0;
      this.mode = 'pptx';
      this.count = vis.length;
      this.title = file.name.replace(/\.pptx$/i, '');
      this.notes = vis.map(i => (info.all[i] ? info.all[i].notes : ''));
      $('stageCanvas').hidden = true;
      $('pptxStage').hidden = false;
    },

    async renderPptx(token) {
      const st = $('stage');
      const W = st.clientWidth || innerWidth, H = st.clientHeight || innerHeight;
      const w = Math.floor(Math.min(W, H / this.ratio)), h = Math.floor(w * this.ratio);
      const key = w + 'x' + h;
      if (key !== this.pptxKey || !this.stagePrev) {
        this.pptxKey = key;
        const box = $('pptxStage');
        try { if (this.stagePrev) this.stagePrev.destroy(); } catch (e) {}
        box.innerHTML = '';
        box.style.width = w + 'px'; box.style.height = h + 'px';
        const prev = pptxPreview.init(box, { width: w, height: h, mode: 'slide' });
        this.stagePrev = prev;
        this.stageReady = prev.load(this.pptxBuf.slice(0));
      }
      await this.stageReady;
      if (token !== this.renderToken) return;
      try { this.stagePrev.renderSingleSlide(this.vis[this.index]); } catch (e) {}
    },

    enterScreen() {
      show('screen');
      document.title = this.title + ' · Trình Chiếu Từ Xa';
      this.index = 0;
      this.bindScreen();
      this.render();
      this.setQr(true);
      if (this.demo) return;
      this.startPeer();
      addEventListener('beforeunload', e => { e.preventDefault(); e.returnValue = ''; });
    },

    bindScreen() {
      $('sPrev').onclick = () => this.go(this.index - 1);
      $('sNext').onclick = () => this.go(this.index + 1);
      $('sQr').onclick = () => this.setQr(!this.qr);
      $('qrClose').onclick = () => this.setQr(false);
      $('sFull').onclick = () => this.fullscreen();
      $('sNotes').onclick = () => this.downloadNotes();
      $('sExit').onclick = () => { if (document.fullscreenElement) document.exitFullscreen(); if (this.demo) { toast('Đây là bản xem thử: nút Thoát đưa về trang chủ.'); return; } Embed.post({ type: 'tc:exit' }); if (Embed.origin) { window.close(); return; } location.href = location.pathname; };
      $('stage').addEventListener('click', () => this.go(this.index + 1));
      addEventListener('keydown', e => {
        if (e.target.closest('input, textarea')) return;
        const k = e.key;
        if (['ArrowRight', 'ArrowDown', 'PageDown', ' ', 'Enter', 'n'].includes(k)) { e.preventDefault(); this.go(this.index + 1); }
        else if (['ArrowLeft', 'ArrowUp', 'PageUp', 'Backspace', 'p'].includes(k)) { e.preventDefault(); this.go(this.index - 1); }
        else if (k === 'Home') this.go(0);
        else if (k === 'End') this.go(this.count - 1);
        else if (k === 'f' || k === 'F') this.fullscreen();
        else if (k === 'q' || k === 'Q') this.setQr(!this.qr);
        else if (k === 'b' || k === 'B' || k === '.') this.setBlank(this.blank === 'black' ? 'none' : 'black');
        else if (k === 'w' || k === 'W' || k === ',') this.setBlank(this.blank === 'white' ? 'none' : 'white');
        else if (k === 'Escape' && this.qr) this.setQr(false);
      });
      let idle = null;
      const wake = () => { $('screenBar').classList.add('on'); document.body.style.cursor = ''; clearTimeout(idle); idle = setTimeout(() => { $('screenBar').classList.remove('on'); if (!this.demo) document.body.style.cursor = 'none'; }, 2500); };
      addEventListener('mousemove', wake);
      wake();
      addEventListener('resize', () => { this.cache.clear(); this.render(); });
    },

    fullscreen() {
      const el = document.documentElement;
      if (document.fullscreenElement) { document.exitFullscreen(); return; }
      const p = el.requestFullscreen ? el.requestFullscreen() : null;
      if (p && p.catch) p.catch(() => toast('Trình duyệt chặn toàn màn hình. Bấm phím F trên laptop.'));
    },

    /* ---------- vẽ slide ---------- */
    async drawPage(i, maxW, maxH) {
      if (this.demo) return Demo.drawSlide(i, maxW, maxH);
      const page = await this.pdf.getPage(i + 1);
      const vp1 = page.getViewport({ scale: 1 });
      const scale = Math.min(maxW / vp1.width, maxH / vp1.height);
      const vp = page.getViewport({ scale });
      const c = document.createElement('canvas');
      c.width = Math.max(1, Math.floor(vp.width));
      c.height = Math.max(1, Math.floor(vp.height));
      await page.render({ canvasContext: c.getContext('2d', { alpha: false }), viewport: vp }).promise;
      return c;
    },

    async pageCanvas(i) {
      const dpr = Math.min(window.devicePixelRatio || 1, 2);
      const st = $('stage');
      const w = st.clientWidth || innerWidth, h = st.clientHeight || innerHeight;
      const key = w + 'x' + h + '@' + dpr;
      if (key !== this.cacheKey) { this.cache.clear(); this.cacheKey = key; }
      if (!this.cache.has(i)) this.cache.set(i, this.drawPage(i, w * dpr, h * dpr));
      if (this.cache.size > 6) {
        for (const k of this.cache.keys()) { if (Math.abs(k - this.index) > 2) this.cache.delete(k); if (this.cache.size <= 6) break; }
      }
      return this.cache.get(i);
    },

    async render() {
      if (!this.pdf && !this.demo && this.mode !== 'pptx') return;
      const token = ++this.renderToken;
      $('sCount').textContent = (this.index + 1) + ' / ' + this.count;
      if (this.mode === 'pptx') { this.renderPptx(token); return; }
      try {
        const src = await this.pageCanvas(this.index);
        if (token !== this.renderToken) return;
        const dpr = Math.min(window.devicePixelRatio || 1, 2);
        const out = $('stageCanvas');
        out.width = src.width; out.height = src.height;
        out.style.width = (src.width / dpr) + 'px';
        out.style.height = (src.height / dpr) + 'px';
        out.getContext('2d').drawImage(src, 0, 0);
        if (this.index + 1 < this.count) this.pageCanvas(this.index + 1);
      } catch (e) { /* trang lỗi: giữ trang cũ */ }
    },

    async makeThumbs() {
      for (let i = 0; i < this.count; i++) {
        try {
          let m;
          if (this.mode === 'pptx') {
            this.thumbPrev.renderSingleSlide(this.vis[i]);
            await new Promise(r => setTimeout(r, 30));
            const el = $('pptxThumbs').querySelector('.pptx-preview-slide-wrapper');
            if (!el) continue;
            const clone = el.cloneNode(true);
            await this.shrinkImages(clone);
            const html = clone.outerHTML;
            if (html.length > 4000000) continue;
            m = { t: 'thumbHtml', i, html, w: THUMB_W, h: Math.round(THUMB_W * this.ratio) };
          } else {
            const c = await this.drawPage(i, THUMB_W, THUMB_W);
            const blob = await new Promise(r => c.toBlob(r, 'image/jpeg', 0.78));
            m = { t: 'thumb', i, bytes: await blob.arrayBuffer() };
          }
          this.thumbs[i] = m;
          this.broadcast(m);
        } catch (e) {}
      }
    },

    /* pptx-preview nhúng ảnh gốc dạng base64 vào HTML slide (bộ 30 slide có thể lên tới ~10 MB).
       Thu nhỏ ảnh về cỡ ảnh xem trước để gửi sang điện thoại nhanh. Ảnh trùng nhau chỉ xử lý một lần. */
    async shrinkImages(root) {
      const cache = this.shrinkCache || (this.shrinkCache = new Map());
      const MAX = 720;
      for (const im of root.querySelectorAll('img')) {
        const src = im.getAttribute('src') || '';
        if (src.length < 30000 || !/^data:image\/(png|jpe?g|gif|webp|bmp)/i.test(src)) continue;
        if (!cache.has(src)) {
          cache.set(src, await new Promise(res => {
            const img = new Image();
            img.onload = () => {
              try {
                const s = Math.min(1, MAX / Math.max(img.naturalWidth, img.naturalHeight));
                const c = document.createElement('canvas');
                c.width = Math.max(1, Math.round(img.naturalWidth * s));
                c.height = Math.max(1, Math.round(img.naturalHeight * s));
                c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
                let d = c.toDataURL('image/webp', 0.82);
                if (!d.startsWith('data:image/webp')) d = /^data:image\/jpe?g/i.test(src) ? c.toDataURL('image/jpeg', 0.82) : c.toDataURL('image/png');
                res(d.length < src.length ? d : src);
              } catch (e) { res(src); }
            };
            img.onerror = () => res(src);
            img.src = src;
          }));
        }
        im.setAttribute('src', cache.get(src));
      }
    },

    /* Gửi ảnh xem trước cho một điện thoại: slide đang chiếu và kế tiếp trước, rồi lần lượt các slide khác,
       chờ kênh dữ liệu vơi bớt để lệnh chuyển slide không phải xếp hàng sau cả bộ ảnh. */
    async pushThumbs(conn) {
      const order = Array.from({ length: this.count }, (_, i) => i)
        .sort((a, b) => (a >= this.index ? a - this.index : 1e4 + this.index - a) - (b >= this.index ? b - this.index : 1e4 + this.index - b));
      for (const i of order) {
        const m = this.thumbs[i];
        if (!m) continue;
        while (conn.open && ((conn.dataChannel && conn.dataChannel.bufferedAmount > 256000) || conn.bufferSize > 0)) await new Promise(r => setTimeout(r, 40));
        if (!conn.open) return;
        try { conn.send(m); } catch (e) { return; }
      }
    },

    /* ---------- trạng thái ---------- */
    go(i) {
      i = clamp(i, this.count);
      if (i === this.index) return;
      this.index = i;
      this.render();
      this.sendState();
    },
    setBlank(v) {
      this.blank = v;
      const b = $('blank');
      b.hidden = v === 'none';
      b.className = v === 'white' ? 'white' : 'black';
      this.sendState();
    },
    setQr(v) {
      this.qr = v;
      $('qrOverlay').hidden = !v;
      this.sendState();
    },
    stateMsg() { return { t: 'state', i: this.index, blank: this.blank, qr: this.qr }; },
    sendState() {
      this.broadcast(this.stateMsg());
      Embed.post({ type: 'tc:slide', index: this.index, count: this.count, title: this.title });
    },
    broadcast(m) { this.conns.forEach(c => { if (c.open) { try { c.send(m); } catch (e) {} } }); },

    laser(m) {
      const dot = $('laser');
      if (!m.on) { dot.hidden = true; return; }
      const r = $('stageCanvas').getBoundingClientRect();
      dot.style.left = (r.left + m.x * r.width) + 'px';
      dot.style.top = (r.top + m.y * r.height) + 'px';
      dot.hidden = false;
    },

    downloadNotes() {
      const blob = new Blob([NotesParser.notesToText(this.notes)], { type: 'text/plain;charset=utf-8' });
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = (this.title || 'ghi-chu') + ' - ghi chu.txt';
      document.body.appendChild(a);
      a.click();
      setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
      toast('Đã tải file ghi chú. Lần sau chọn file .txt này ở mục Ghi chú.');
    },

    /* ---------- kết nối ---------- */
    joinUrl() { return location.origin + location.pathname + '?join=' + this.code; },

    drawQr() {
      const qr = qrcode(0, 'M');
      qr.addData(this.joinUrl());
      qr.make();
      $('qrBox').innerHTML = qr.createSvgTag({ cellSize: 6, margin: 2, scalable: true });
      $('qrCode').textContent = this.code;
      /* QR lấy theo địa chỉ trang: mở bằng file:// hoặc localhost thì điện thoại không vào được. */
      if (location.protocol === 'file:' || /^(localhost|127\.|\[::1\]$|0\.0\.0\.0$)/.test(location.hostname)) {
        toast('Mã QR sẽ không mở được trên điện thoại vì trang đang mở bằng ' + (location.protocol === 'file:' ? 'file trên máy' : 'localhost') + '. Hãy chạy start.command (hoặc python3 serve.py) để mở bằng IP mạng LAN.', 12000);
      }
    },

    updateConnUi() {
      const n = Array.from(this.conns).filter(c => c.open).length;
      $('sConn').textContent = n + ' điện thoại';
      $('sDot').classList.toggle('on', n > 0);
      $('qrStatus').textContent = n ? 'Đã kết nối ' + n + ' điện thoại' : (this.peer && this.peer.open ? 'Đang chờ điện thoại…' : 'Đang tạo kết nối…');
    },

    startPeer() {
      let code;
      try { code = sessionStorage.getItem('tc.hostCode'); } catch (e) {}
      this.code = code || newCode();
      try { sessionStorage.setItem('tc.hostCode', this.code); } catch (e) {}
      this.drawQr();
      const peer = new Peer(PREFIX + this.code.toLowerCase(), { debug: 0 });
      this.peer = peer;
      peer.on('open', () => this.updateConnUi());
      peer.on('connection', conn => this.accept(conn));
      peer.on('disconnected', () => { setTimeout(() => { if (!peer.destroyed) peer.reconnect(); }, 1500); });
      peer.on('error', err => {
        if (err.type === 'unavailable-id') {
          try { sessionStorage.removeItem('tc.hostCode'); } catch (e) {}
          peer.destroy();
          this.startPeer();
        } else if (err.type === 'network' || err.type === 'server-error' || err.type === 'socket-error' || err.type === 'socket-closed') {
          $('qrStatus').textContent = 'Mất kết nối máy chủ trung gian, đang thử lại…';
          setTimeout(() => { if (!peer.destroyed && peer.disconnected) peer.reconnect(); }, 3000);
        } else if (err.type === 'browser-incompatible') {
          $('qrStatus').textContent = 'Trình duyệt không hỗ trợ WebRTC. Hãy dùng Chrome, Edge, Safari hoặc Firefox mới.';
        }
      });
    },

    accept(conn) {
      conn.on('open', () => {
        this.conns.add(conn);
        this.updateConnUi();
        conn.send({ t: 'hello', count: this.count, title: this.title, notes: this.notes, code: this.code });
        conn.send(this.stateMsg());
        this.pushThumbs(conn);
        if (this.qr) { setTimeout(() => this.setQr(false), 1200); }
        toast('Điện thoại đã kết nối');
      });
      conn.on('data', m => this.onMessage(m, conn));
      const drop = () => { this.conns.delete(conn); this.updateConnUi(); $('laser').hidden = true; };
      conn.on('close', drop);
      conn.on('error', drop);
    },

    onMessage(m) {
      if (!m || typeof m !== 'object') return;
      switch (m.t) {
        case 'go': this.go(m.i); break;
        case 'blank': this.setBlank(['black', 'white'].includes(m.v) ? m.v : 'none'); break;
        case 'qr': this.setQr(!!m.v); break;
        case 'laser': this.laser(m); break;
        case 'full': this.fullscreen(); break;
        case 'note':
          if (typeof m.text === 'string' && m.i >= 0 && m.i < this.count) {
            this.notes[m.i] = m.text.slice(0, 20000);
            this.broadcast({ t: 'note', i: m.i, text: this.notes[m.i] });
          }
          break;
      }
    }
  };

  /* =====================================================================
     ĐIỆN THOẠI: điều khiển
     ===================================================================== */
  const Remote = {
    code: '', peer: null, conn: null, count: 0, notes: [], title: '', index: 0, noteMode: 'edit',
    blank: 'none', qr: false, thumbUrls: [], thumbHtml: [], tab: 'control', retry: null, wakeLock: null,
    opts: null, timer: null,

    start(code, localConn) {
      this.code = code;
      if (!localConn) store.set('lastCode', code);
      if (!localConn) show('remote');
      document.body.classList.add('is-remote');
      $('setCode').textContent = code;
      this.opts = {
        font: store.get('font', 20), light: store.get('light', false), vibrate: store.get('vibrate', false),
        swipe: store.get('swipe', true), awake: store.get('awake', true)
      };
      this.timer = { running: false, startAt: 0, elapsed: 0, target: store.get('target', 45), slideStart: Date.now(), slideMs: [], warned5: false, warned0: false };
      this.bind();
      this.applyOpts();
      this.renderAll();
      if (localConn) {
        this.conn = localConn;
        localConn.on('data', m => this.onMessage(m));
        this.status('Đã kết nối (xem thử)', true);
      } else this.connect();
      setInterval(() => this.tick(), 500);
    },

    status(text, on) { $('rStatus').textContent = text; $('rDot').classList.toggle('on', !!on); },

    /* ---------- kết nối ---------- */
    connect() {
      clearTimeout(this.retry);
      const missing = librariesReady();
      if (missing.length) { this.status('Không tải được thư viện, kiểm tra mạng', false); return; }
      if (!this.peer || this.peer.destroyed) {
        this.peer = new Peer({ debug: 0 });
        this.peer.on('open', () => this.dial());
        this.peer.on('disconnected', () => { setTimeout(() => { if (this.peer && !this.peer.destroyed) this.peer.reconnect(); }, 1500); });
        this.peer.on('error', err => {
          if (err.type === 'peer-unavailable') this.status('Chưa thấy màn chiếu – kiểm tra mã', false);
          else this.status('Lỗi kết nối, đang thử lại…', false);
          this.scheduleRetry();
        });
      } else if (this.peer.open) {
        this.dial();
      }
    },
    dial() {
      if (this.conn && this.conn.open) return;
      this.status('Đang kết nối…', false);
      const conn = this.peer.connect(PREFIX + this.code.toLowerCase(), { reliable: true });
      this.conn = conn;
      /* WebRTC đôi khi kẹt ở bước dò đường mạng mà không báo lỗi: quá 10 giây thì quay số lại. */
      clearTimeout(this.dialTimer);
      this.dialTimer = setTimeout(() => {
        if (this.conn !== conn || conn.open) return;
        this.conn = null;
        try { conn.close(); } catch (e) {}
        this.status('Kết nối chậm, đang thử lại…', false);
        this.connect();
      }, 10000);
      conn.on('open', () => { clearTimeout(this.dialTimer); this.status('Đã kết nối', true); this.vibrate(30); });
      conn.on('data', m => this.onMessage(m));
      conn.on('close', () => { if (this.conn === conn) { this.status('Mất kết nối, đang thử lại…', false); this.scheduleRetry(); } });
      conn.on('error', () => { if (this.conn === conn) this.scheduleRetry(); });
    },
    scheduleRetry() { clearTimeout(this.retry); clearTimeout(this.dialTimer); this.retry = setTimeout(() => this.connect(), 1500); },
    send(m) { if (this.conn && this.conn.open) { try { this.conn.send(m); return true; } catch (e) {} } return false; },

    onMessage(m) {
      if (!m || typeof m !== 'object') return;
      if (m.t === 'hello') {
        this.count = m.count | 0;
        this.title = String(m.title || '');
        this.notes = Array.isArray(m.notes) ? m.notes.map(String) : [];
        this.thumbUrls.forEach(u => u && URL.revokeObjectURL(u));
        this.thumbUrls = new Array(this.count).fill(null);
        this.thumbHtml = new Array(this.count).fill(null);
        while (this.timer.slideMs.length < this.count) this.timer.slideMs.push(0);
        this.buildGrid();
        this.renderAll();
      } else if (m.t === 'thumb') {
        if (m.i < 0 || m.i >= this.count) return;
        const bytes = m.bytes instanceof Uint8Array ? m.bytes : new Uint8Array(m.bytes);
        if (this.thumbUrls[m.i]) URL.revokeObjectURL(this.thumbUrls[m.i]);
        this.thumbUrls[m.i] = URL.createObjectURL(new Blob([bytes], { type: 'image/jpeg' }));
        const cell = document.querySelector('#slideGrid [data-i="' + m.i + '"] .g-img');
        if (cell) cell.style.backgroundImage = 'url("' + this.thumbUrls[m.i] + '")';
        if (m.i === this.index || m.i === this.index + 1) this.renderPreviews();
      } else if (m.t === 'thumbHtml') {
        if (m.i < 0 || m.i >= this.count || typeof m.html !== 'string') return;
        this.thumbHtml[m.i] = { frag: sanitizeHtml(m.html), w: +m.w || 480, h: +m.h || 270 };
        const cell = document.querySelector('#slideGrid [data-i="' + m.i + '"] .g-img');
        if (cell) paintThumb(cell, null, this.thumbHtml[m.i]);
        if (m.i === this.index || m.i === this.index + 1) this.renderPreviews();
      } else if (m.t === 'state') {
        this.blank = m.blank || 'none';
        this.qr = !!m.qr;
        this.setIndex(m.i | 0, false);
        this.renderTools();
      } else if (m.t === 'note') {
        if (m.i >= 0 && m.i < this.count) { this.notes[m.i] = String(m.text); this.renderNotes(); }
      }
    },

    /* ---------- điều hướng ---------- */
    setIndex(i, fromHere) {
      if (!this.count) return;
      i = clamp(i, this.count);
      if (i === this.index) return;
      const now = Date.now();
      if (this.timer.running) this.timer.slideMs[this.index] = (this.timer.slideMs[this.index] || 0) + (now - this.timer.slideStart);
      this.timer.slideStart = now;
      this.index = i;
      if (fromHere) { this.send({ t: 'go', i }); if (this.opts.vibrate) this.vibrate(15); }
      this.renderAll();
    },
    go(i) { this.setIndex(i, true); },

    /* ---------- giao diện ---------- */
    bind() {
      document.querySelectorAll('.tab').forEach(b => b.addEventListener('click', () => this.setTab(b.dataset.go)));
      $('rClock').addEventListener('click', () => this.setTab('timer'));
      $('rPrev').onclick = () => this.go(this.index - 1);
      $('rNext').onclick = () => this.go(this.index + 1);

      // vuốt trên ghi chú
      let sx = 0, sy = 0, st = 0;
      const area = $('tab-control');
      area.addEventListener('touchstart', e => { const t = e.touches[0]; sx = t.clientX; sy = t.clientY; st = Date.now(); }, { passive: true });
      area.addEventListener('touchend', e => {
        if (!this.opts.swipe) return;
        const t = e.changedTouches[0], dx = t.clientX - sx, dy = t.clientY - sy;
        if (Date.now() - st < 600 && Math.abs(dx) > 60 && Math.abs(dy) < 50) this.go(this.index + (dx < 0 ? 1 : -1));
      }, { passive: true });

      // ghi chú
      $('nEditMode').onclick = () => this.setNoteMode('edit');
      $('nAllMode').onclick = () => this.setNoteMode('all');
      $('noteSave').onclick = () => {
        const text = $('noteEditor').value;
        this.notes[this.index] = text;
        if (this.send({ t: 'note', i: this.index, text })) toast('Đã lưu ghi chú slide ' + (this.index + 1));
        else toast('Chưa kết nối: ghi chú mới chỉ lưu trên điện thoại');
        this.renderNotes();
      };
      $('noteRevert').onclick = () => { $('noteEditor').value = this.notes[this.index] || ''; };
      $('noteCopy').onclick = async () => {
        const text = NotesParser.notesToText(this.notes);
        try { await navigator.clipboard.writeText(text); toast('Đã sao chép ghi chú'); }
        catch (e) { this.setNoteMode('all'); toast('Không sao chép được. Hãy giữ để chọn văn bản.'); }
      };

      // hẹn giờ
      $('tStart').onclick = () => this.toggleTimer();
      $('tReset').onclick = () => this.resetTimer();
      $('tTarget').addEventListener('change', e => this.setTarget(e.target.value));
      document.querySelectorAll('.chip').forEach(c => c.addEventListener('click', () => this.setTarget(c.dataset.min)));

      // công cụ
      $('toolBlack').onclick = () => this.send({ t: 'blank', v: this.blank === 'black' ? 'none' : 'black' });
      $('toolWhite').onclick = () => this.send({ t: 'blank', v: this.blank === 'white' ? 'none' : 'white' });
      $('toolQr').onclick = () => this.send({ t: 'qr', v: !this.qr });
      $('toolFirst').onclick = () => this.go(0);
      $('toolLast').onclick = () => this.go(this.count - 1);
      $('toolFull').onclick = () => { this.send({ t: 'full' }); toast('Nếu laptop không chuyển toàn màn hình, bấm phím F trên laptop'); };
      this.bindLaser();

      // cài đặt
      $('fontUp').onclick = () => { this.opts.font = Math.min(40, this.opts.font + 2); this.applyOpts(); };
      $('fontDown').onclick = () => { this.opts.font = Math.max(14, this.opts.font - 2); this.applyOpts(); };
      [['optLight', 'light'], ['optVibrate', 'vibrate'], ['optSwipe', 'swipe'], ['optAwake', 'awake']].forEach(([id, k]) => {
        $(id).addEventListener('change', e => { this.opts[k] = e.target.checked; this.applyOpts(); });
      });
      $('disconnectBtn').onclick = () => {
        clearTimeout(this.retry);
        try { if (this.peer) this.peer.destroy(); } catch (e) {}
        if (this.conn && this.conn.demo) { toast('Bản xem thử không ngắt kết nối được.'); return; }
        location.href = location.pathname + '?join=';
      };
      addEventListener('resize', () => { document.querySelectorAll('.snap-host').forEach(fitSnap); });
      document.addEventListener('visibilitychange', () => {
        if (document.hidden) return;
        this.keepAwake();
        if (!this.conn || !this.conn.open) this.connect();
      });
    },

    bindLaser() {
      const pad = $('laserPad');
      let active = false, pending = null, raf = 0;
      const flush = () => { raf = 0; if (pending) { this.send(pending); pending = null; } };
      const pos = e => {
        const r = pad.getBoundingClientRect();
        return { x: Math.max(0, Math.min(1, (e.clientX - r.left) / r.width)), y: Math.max(0, Math.min(1, (e.clientY - r.top) / r.height)) };
      };
      const queue = m => { pending = m; if (!raf) raf = requestAnimationFrame(flush); };
      pad.addEventListener('pointerdown', e => { active = true; pad.setPointerCapture(e.pointerId); pad.classList.add('on'); queue(Object.assign({ t: 'laser', on: true }, pos(e))); e.preventDefault(); });
      pad.addEventListener('pointermove', e => { if (active) queue(Object.assign({ t: 'laser', on: true }, pos(e))); });
      const end = () => { if (!active) return; active = false; pad.classList.remove('on'); queue({ t: 'laser', on: false }); };
      pad.addEventListener('pointerup', end);
      pad.addEventListener('pointercancel', end);
    },

    setTab(name) {
      this.tab = name;
      document.querySelectorAll('.panel').forEach(p => { p.hidden = p.dataset.tab !== name; });
      document.querySelectorAll('.tab').forEach(b => { const on = b.dataset.go === name; b.classList.toggle('on', on); b.setAttribute('aria-selected', String(on)); });
      $('rControls').hidden = name === 'tools' || name === 'timer';
      if (name === 'slides') { requestAnimationFrame(() => document.querySelectorAll('#slideGrid .snap-host').forEach(fitSnap)); }
      if (name === 'slides') { const cur = document.querySelector('#slideGrid .g.cur'); if (cur) cur.scrollIntoView({ block: 'center' }); }
      if (name === 'notes') this.renderNotes();
      if (name === 'timer') this.renderTimer();
    },

    setNoteMode(mode) {
      $('nEditMode').classList.toggle('on', mode === 'edit');
      $('nAllMode').classList.toggle('on', mode === 'all');
      $('noteEditWrap').hidden = mode !== 'edit';
      $('noteAll').hidden = mode !== 'all';
      this.noteMode = mode;
      this.renderNotes();
    },

    applyOpts() {
      const o = this.opts;
      document.documentElement.style.setProperty('--note-size', o.font + 'px');
      $('fontVal').textContent = o.font;
      $('optLight').checked = o.light; $('optVibrate').checked = o.vibrate; $('optSwipe').checked = o.swipe; $('optAwake').checked = o.awake;
      $('notes').classList.toggle('light', o.light);
      Object.keys(o).forEach(k => store.set(k, o[k]));
      this.keepAwake();
    },

    async keepAwake() {
      try {
        if (!this.opts.awake) { if (this.wakeLock) { await this.wakeLock.release(); this.wakeLock = null; } return; }
        if (navigator.wakeLock && !document.hidden && !this.wakeLock) {
          this.wakeLock = await navigator.wakeLock.request('screen');
          this.wakeLock.addEventListener('release', () => { this.wakeLock = null; });
        }
      } catch (e) {}
    },
    vibrate(ms) { try { if (navigator.vibrate) navigator.vibrate(ms); } catch (e) {} },

    buildGrid() {
      const g = $('slideGrid');
      g.innerHTML = '';
      for (let i = 0; i < this.count; i++) {
        const b = document.createElement('button');
        b.type = 'button'; b.className = 'g'; b.dataset.i = i;
        const img = document.createElement('span'); img.className = 'g-img';
        const n = document.createElement('span'); n.className = 'g-n'; n.textContent = i + 1;
        const dot = document.createElement('span'); dot.className = 'g-note'; dot.title = 'Có ghi chú'; dot.textContent = 'ghi chú';
        b.append(img, n, dot);
        if (this.thumbUrls[i] || this.thumbHtml[i]) paintThumb(img, this.thumbUrls[i], this.thumbHtml[i]);
        b.addEventListener('click', () => { this.go(i); this.setTab('control'); });
        g.appendChild(b);
      }
      $('gridInfo').textContent = this.count + ' slide';
      $('toolLastSub').textContent = 'Slide ' + this.count;
    },

    renderPreviews() {
      const set = (el, i) => {
        if (i >= this.count) { paintThumb(el, null, null); el.textContent = this.count ? 'Hết' : ''; return; }
        const ok = paintThumb(el, this.thumbUrls[i], this.thumbHtml[i]);
        if (!ok) el.textContent = 'Đang tải…';
      };
      set($('pvCur'), this.index);
      set($('pvNext'), this.index + 1);
    },

    renderNotes() {
      const n = this.notes[this.index] || '';
      const el = $('notes');
      el.textContent = this.count ? (n || 'Slide này chưa có ghi chú.') : 'Đang chờ màn chiếu gửi bộ slide…';
      el.classList.toggle('empty', !n);
      $('noteEditLabel').textContent = 'Slide ' + (this.index + 1) + (this.count ? ' / ' + this.count : '');
      if (document.activeElement !== $('noteEditor')) $('noteEditor').value = n;
      if (this.noteMode === 'all') {
        const all = $('noteAll');
        all.innerHTML = '';
        this.notes.forEach((t, i) => {
          const item = document.createElement('button');
          item.type = 'button';
          item.className = 'na' + (i === this.index ? ' cur' : '');
          const h = document.createElement('b'); h.textContent = 'Slide ' + (i + 1);
          const p = document.createElement('span'); p.textContent = t || '(chưa có ghi chú)';
          item.append(h, p);
          item.addEventListener('click', () => { this.go(i); this.setNoteMode('edit'); });
          all.appendChild(item);
        });
      }
      document.querySelectorAll('#slideGrid .g').forEach(b => {
        const i = +b.dataset.i;
        b.classList.toggle('cur', i === this.index);
        b.classList.toggle('has-note', !!(this.notes[i] || '').trim());
      });
    },

    renderTools() {
      $('toolBlack').setAttribute('aria-pressed', String(this.blank === 'black'));
      $('toolWhite').setAttribute('aria-pressed', String(this.blank === 'white'));
      $('toolQr').setAttribute('aria-pressed', String(this.qr));
    },

    renderAll() {
      $('rCount').textContent = this.count ? (this.index + 1) + ' / ' + this.count : '– / –';
      $('rPrev').disabled = !this.count || this.index === 0;
      $('rNext').disabled = !this.count || this.index >= this.count - 1;
      this.renderPreviews();
      this.renderNotes();
      this.renderTools();
      if (this.tab === 'timer') this.renderTimer();
      $('notes').scrollTop = 0;
    },

    /* ---------- hẹn giờ ---------- */
    elapsed() { return this.timer.elapsed + (this.timer.running ? Date.now() - this.timer.startAt : 0); },
    toggleTimer() {
      const t = this.timer, now = Date.now();
      if (t.running) {
        t.elapsed += now - t.startAt;
        t.slideMs[this.index] = (t.slideMs[this.index] || 0) + (now - t.slideStart);
        t.running = false;
      } else {
        t.startAt = now; t.slideStart = now; t.running = true;
      }
      this.renderTimer();
    },
    resetTimer() {
      const t = this.timer;
      t.running = false; t.elapsed = 0; t.slideMs = new Array(this.count).fill(0); t.warned5 = false; t.warned0 = false;
      this.renderTimer(); this.tick();
    },
    setTarget(v) {
      const n = Math.max(0, Math.min(600, parseInt(v, 10) || 0));
      this.timer.target = n; this.timer.warned5 = false; this.timer.warned0 = false;
      store.set('target', n);
      $('tTarget').value = n;
      this.renderTimer(); this.tick();
    },
    tick() {
      const t = this.timer, el = this.elapsed(), targetMs = t.target * 60000;
      if (targetMs) {
        const left = targetMs - el;
        $('rClock').textContent = (left < 0 ? '+' : '') + fmt(Math.abs(left));
        $('rClock').className = 'r-clock' + (left < 0 ? ' over' : left < 300000 ? ' low' : '');
        if (t.running && !t.warned5 && left <= 300000 && left > 0 && t.target > 5) { t.warned5 = true; this.vibrate([200, 100, 200]); toast('Còn 5 phút'); }
        if (t.running && !t.warned0 && left <= 0) { t.warned0 = true; this.vibrate([400, 150, 400, 150, 400]); toast('Đã hết giờ'); }
      } else {
        $('rClock').textContent = fmt(el);
        $('rClock').className = 'r-clock';
      }
      const onSlide = (t.running ? Date.now() - t.slideStart : 0) + 0;
      $('slideTime').textContent = fmtShort((t.slideMs[this.index] || 0) + onSlide);
      if (this.tab === 'timer') this.renderTimer(true);
    },
    renderTimer(light) {
      const t = this.timer, el = this.elapsed(), targetMs = t.target * 60000;
      $('tStart').textContent = t.running ? 'Tạm dừng' : (el ? 'Tiếp tục' : 'Bắt đầu');
      if (targetMs) {
        const left = targetMs - el;
        $('tMode').textContent = left < 0 ? 'QUÁ GIỜ' : 'CÒN LẠI';
        $('tBig').textContent = fmt(Math.abs(left));
        $('tBig').className = 'timer-big' + (left < 0 ? ' over' : left < 300000 ? ' low' : '');
        $('tSub').textContent = 'Đã nói ' + fmt(el) + ' / ' + t.target + ' phút';
        const timeFrac = Math.min(1, el / targetMs);
        const slideFrac = this.count ? (this.index + 1) / this.count : 0;
        $('barTime').style.width = (timeFrac * 100) + '%';
        $('barSlide').style.width = (slideFrac * 100) + '%';
        if (el > 0 && this.count) {
          const diffMin = (slideFrac - timeFrac) * t.target;
          $('tPace').textContent = Math.abs(diffMin) < 1 ? 'Đúng tiến độ' : diffMin > 0 ? 'Nhanh hơn kế hoạch khoảng ' + Math.round(diffMin) + ' phút' : 'Chậm hơn kế hoạch khoảng ' + Math.round(-diffMin) + ' phút';
          $('tPace').className = 'pace' + (diffMin < -1 ? ' behind' : diffMin > 1 ? ' ahead' : '');
        } else { $('tPace').textContent = 'Thanh trên: thời gian · thanh dưới: số slide đã qua'; $('tPace').className = 'pace'; }
      } else {
        $('tMode').textContent = 'ĐÃ NÓI';
        $('tBig').textContent = fmt(el);
        $('tBig').className = 'timer-big';
        $('tSub').textContent = t.running ? 'Đang đếm' : (el ? 'Đang dừng' : 'Chưa bắt đầu');
        $('barTime').style.width = '0%';
        $('barSlide').style.width = (this.count ? (this.index + 1) / this.count * 100 : 0) + '%';
        $('tPace').textContent = '';
      }
      if (light) return;
      $('tTarget').value = t.target;
      const body = $('timesBody');
      body.innerHTML = '';
      const now = Date.now();
      for (let i = 0; i < this.count; i++) {
        let ms = t.slideMs[i] || 0;
        if (t.running && i === this.index) ms += now - t.slideStart;
        const tr = document.createElement('tr');
        if (i === this.index) tr.className = 'cur';
        const a = document.createElement('td'); a.textContent = 'Slide ' + (i + 1);
        const b = document.createElement('td'); b.textContent = ms ? fmtShort(ms) : '–';
        tr.append(a, b);
        body.appendChild(tr);
      }
    }
  };

  /* =====================================================================
     XEM THỬ: chạy màn chiếu và điện thoại trong cùng một trang, slide mẫu
     ===================================================================== */
  const Demo = {
    slides: [
      { t: 'Game & Web/App tại Việt Nam 2026', s: 'Buổi định hướng nghề nghiệp', bg: '#10172A', fg: '#F6F5F0', ac: '#F2994A',
        n: 'Chào mọi người. Hôm nay chúng ta nhìn vào hai ngành mà rất nhiều bạn trẻ đang cân nhắc: game và web/app.\n\nMục tiêu: hiểu thị trường đang ở đâu, và người mới nên chuẩn bị gì trong 1–5 năm tới.' },
      { t: 'Nội dung buổi định hướng', s: 'Thị trường game · Web/App · Outsource · Nghề nghiệp', bg: '#F6F5F0', fg: '#10172A', ac: '#B4570A',
        n: 'Bốn phần. Ba phần đầu là bức tranh thị trường, phần cuối là phần quan trọng nhất: nên học gì, làm gì.' },
      { t: 'Ngành game Việt: nhỏ trong nước, lớn trên thế giới', s: '~650 triệu USD nội địa · Top 5 phát hành game mobile', bg: '#10172A', fg: '#F6F5F0', ac: '#F2994A',
        n: 'Thị trường nội địa mới khoảng 650 triệu USD, nhưng Việt Nam nằm trong top 5 thế giới về phát hành game mobile theo lượt tải.' },
      { t: 'Cạnh tranh việc làm: đông ứng viên, thiếu người giỏi', s: '85% doanh nghiệp coi kinh nghiệm dự án là tiêu chí số 1', bg: '#F6F5F0', fg: '#10172A', ac: '#B4570A',
        n: 'Việc làm vẫn nhiều nhưng cạnh tranh rất gắt. Hơn một nửa doanh nghiệp tập trung vào hiệu suất, nên mỗi vị trí tuyển đều kỹ hơn.' },
      { t: 'AI không xóa chỗ cho người mới – nó nâng chuẩn đầu vào', s: 'Thông điệp chính của buổi hôm nay', bg: '#F2994A', fg: '#10172A', ac: '#10172A',
        n: 'Doanh nghiệp không trả tiền cho việc gõ code nhanh, mà cho việc hiểu vấn đề, dùng AI hiệu quả và biết khi nào AI sai.' },
      { t: 'Bắt đầu ngay từ tuần này', s: 'Hỏi & Đáp', bg: '#10172A', fg: '#F6F5F0', ac: '#F2994A',
        n: '' }
    ],

    drawSlide(i, maxW, maxH) {
      const d = this.slides[i];
      const W = 1920, H = 1080, scale = Math.min(maxW / W, maxH / H);
      const c = document.createElement('canvas');
      c.width = Math.max(1, Math.floor(W * scale)); c.height = Math.max(1, Math.floor(H * scale));
      const g = c.getContext('2d');
      g.scale(scale, scale);
      g.fillStyle = d.bg; g.fillRect(0, 0, W, H);
      g.fillStyle = d.ac; g.beginPath(); g.arc(1690, 250, 110, 0, Math.PI * 2); g.fill();
      const ui = "'Be Vietnam Pro', 'Segoe UI', Arial, sans-serif";
      g.fillStyle = d.ac; g.font = "700 28px 'JetBrains Mono', monospace";
      g.fillText('SLIDE MẪU · ' + (i + 1) + ' / ' + this.slides.length, 128, 170);
      g.fillStyle = d.fg; g.font = '800 104px ' + ui;
      const words = d.t.split(' '); let line = '', y = 470; const lines = [];
      words.forEach(w => { const test = line ? line + ' ' + w : w; if (g.measureText(test).width > 1400 && line) { lines.push(line); line = w; } else line = test; });
      lines.push(line);
      y = 560 - (lines.length - 1) * 60;
      lines.forEach((l, k) => g.fillText(l, 128, y + k * 120));
      g.globalAlpha = 0.75; g.font = '500 44px ' + ui;
      g.fillText(d.s, 128, y + lines.length * 120 + 40);
      g.globalAlpha = 1;
      g.fillRect(128, 900, 220, 8);
      return Promise.resolve(c);
    },

    pair() {
      const mk = () => ({
        open: true, demo: true, h: {},
        on(e, f) { (this.h[e] = this.h[e] || []).push(f); },
        emit(e, v) { (this.h[e] || []).forEach(f => f(v)); },
        send(m) { const o = this.other; setTimeout(() => o.emit('data', structuredClone(m)), 40); }
      });
      const a = mk(), b = mk(); a.other = b; b.other = a;
      return [a, b];
    },

    start() {
      document.body.classList.add('demo');
      const wrap = document.createElement('div');
      wrap.className = 'demo-wrap';
      wrap.innerHTML =
        '<div class="demo-bar">' +
          '<div class="demo-title"><p class="eyebrow">BẢN XEM THỬ · SLIDE MẪU</p><h1>Trình Chiếu Từ Xa</h1></div>' +
          '<div class="seg" role="group" aria-label="Màn hình xem thử">' +
            '<button type="button" class="seg-btn on" data-demo="live">Chiếu + điều khiển</button>' +
            '<button type="button" class="seg-btn" data-demo="home">Trang chủ laptop</button>' +
            '<button type="button" class="seg-btn" data-demo="join">Nhập mã</button>' +
          '</div>' +
        '</div>' +
        '<p class="demo-note">Bên trái là màn chiếu trên laptop, bên phải là điện thoại. Bấm, vuốt, đổi tab trên điện thoại để thử; màn chiếu đổi theo.</p>' +
        '<div class="demo-stage" id="demoLive">' +
          '<div class="frame-laptop"><span class="frame-label">LAPTOP · MÁY CHIẾU</span><div class="screen-box" id="demoScreen"></div></div>' +
          '<div class="frame-phone"><span class="frame-label">ĐIỆN THOẠI</span><div class="phone-box" id="demoPhone"></div></div>' +
        '</div>' +
        '<div class="demo-stage" id="demoHome" hidden><div class="frame-laptop wide"><span class="frame-label">LAPTOP · TRANG CHỦ</span><div class="page-box" id="demoHomeBox"></div></div></div>' +
        '<div class="demo-stage" id="demoJoin" hidden><div class="frame-phone"><span class="frame-label">ĐIỆN THOẠI · MỞ LINK KHÔNG CÓ MÃ</span><div class="phone-box" id="demoJoinBox"></div></div></div>';
      document.body.prepend(wrap);
      $('demoScreen').appendChild($('screen'));
      $('demoPhone').appendChild($('remote'));
      $('demoHomeBox').appendChild($('home'));
      $('demoJoinBox').appendChild($('join'));
      $('home').hidden = false; $('join').hidden = false;
      $('joinForm').addEventListener('submit', e => { e.preventDefault(); toast('Bản xem thử: trên web thật, mã đúng sẽ mở màn hình điều khiển.'); });
      Host.initHome();
      show('none');
      ['home', 'join'].forEach(id => { $(id).hidden = false; });
      wrap.querySelectorAll('[data-demo]').forEach(b => b.addEventListener('click', () => {
        const m = b.dataset.demo;
        wrap.querySelectorAll('[data-demo]').forEach(x => x.classList.toggle('on', x === b));
        $('demoLive').hidden = m !== 'live'; $('demoHome').hidden = m !== 'home'; $('demoJoin').hidden = m !== 'join';
        if (m === 'live') { Host.cache.clear(); Host.render(); }
      }));

      Host.demo = true;
      Host.count = this.slides.length;
      Host.title = 'Bộ slide mẫu';
      Host.notes = this.slides.map(x => x.n);
      Host.thumbs = new Array(Host.count).fill(null);
      Host.code = 'DEMO42';
      Host.peer = { open: true };
      Host.enterScreen();
      ['home', 'join'].forEach(id => { $(id).hidden = false; });
      $('remote').hidden = false;
      Host.drawQr();
      Host.updateConnUi();
      const [a, b] = this.pair();
      Remote.start('DEMO42', b);
      Host.makeThumbs();
      setTimeout(() => { Host.accept(a); a.emit('open'); }, 1800);
    }
  };

  /* =====================================================================
     KHỞI ĐỘNG
     ===================================================================== */
  function boot() {
    const params = new URLSearchParams(location.search);
    if (window.TC_DEMO || location.hash === '#demo' || params.has('demo')) { Demo.start(); return; }
    if (params.has('join')) {
      const code = cleanCode(params.get('join'));
      if (code.length === 6) { Remote.start(code); return; }
      show('join');
      const input = $('joinCode');
      input.value = store.get('lastCode', '');
      $('joinForm').addEventListener('submit', e => {
        e.preventDefault();
        const c = cleanCode(input.value);
        if (c.length !== 6) { const m = $('joinMsg'); m.textContent = 'Mã gồm 6 ký tự, hiện trên màn chiếu.'; m.className = 'msg err'; m.hidden = false; return; }
        location.search = '?join=' + c;
      });
      return;
    }
    Host.initHome();
  }
  boot();
})();
