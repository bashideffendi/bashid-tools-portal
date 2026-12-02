/**
 * SIAP PKP Filler — Browser-only edition
 * =======================================
 *
 * Di-load oleh bookmarklet ke tab SIAP BPK. Semua processing terjadi di
 * browser user — Excel data + auth token nggak pernah keluar dari laptop.
 * Submit langsung ke SIAP API (same-origin) pakai token segar dari page.
 *
 * Flow:
 * 1. Validate user di tab siap.bpk.go.id halaman Prosedur
 * 2. Extract sub-pemeriksaan ID dari URL
 * 3. Tampilin overlay UI di tab SIAP
 * 4. User upload Excel + isi sheet name + NIP/Nama auditor
 * 5. Parse Excel via SheetJS (CDN)
 * 6. Capture fresh JWT + user_id dari live page request
 * 7. Fetch PIC list — filter prosedur ke yg user PIC saja
 * 8. Fetch prosedur_list dari API
 * 9. Match Excel ↔ prosedur (similarity-based untuk kode duplicate)
 * 10. Submit loop dengan classify_error + early-stop logic
 * 11. Show progress + summary
 */

(function() {
    'use strict';

    const VERSION = '1.5.0';

    // Bookmarklet diklik lagi: pakai overlay lama HANYA kalau masih di
    // sub-pemeriksaan yang sama & versinya sama. Kalau sudah pindah pemeriksaan
    // lewat menu SIAP (SPA, tanpa reload) atau ada versi baru → buang yang lama
    // dan mulai baru. Mencegah Excel pemeriksaan B terkirim ke prosedur A.
    if (window.__siapFiller) {
        const old = window.__siapFiller;
        const oldSt = old.state || {};
        if (oldSt.running) { old.show(); return; }
        const curId = extractSubId();
        const sameExam = curId && oldSt.subId && String(curId).toUpperCase() === String(oldSt.subId).toUpperCase();
        if (sameExam && old.version === VERSION) { old.show(); return; }
        try { if (typeof old.destroy === 'function') old.destroy(); } catch (e) {}
        document.querySelectorAll('.siapf-overlay').forEach(el => el.remove());
        const oldStyle = document.getElementById('siapf-style');
        if (oldStyle) oldStyle.remove();
        try { delete window.__siapFiller; } catch (e) { window.__siapFiller = undefined; }
    }
    const SHEETJS_CDN = 'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js';
    const BASE_API = location.origin;

    // ============ VALIDATION ============
    if (!location.host.endsWith('siap.bpk.go.id')) {
        alert('SIAP PKP Filler cuma jalan di tab SIAP BPK (siap.bpk.go.id).\n\n' +
              'Buka https://siap.bpk.go.id dulu, login, lalu navigate ke ' +
              'Pelaksanaan > Prosedur, baru klik bookmarklet ini.');
        return;
    }
    if (!location.href.includes('/pelaksanaan/prosedur')) {
        if (!confirm('Kamu nggak lagi di halaman Pelaksanaan > Prosedur.\n\n' +
                     'Bookmarklet butuh halaman ini buat extract ID sub-pemeriksaan.\n\n' +
                     'Lanjut paksa? (Mungkin gagal extract.)')) return;
    }

    function extractSubId() {
        const url = location.href;
        const patterns = [
            /subpemeriksaan\/([a-f0-9-]{20,})/i,
            /\/sub[a-z]*\/([a-f0-9-]{20,})/i,
        ];
        for (const p of patterns) {
            const m = url.match(p);
            if (m) return m[1];
        }
        const uuid = url.match(/[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}/i);
        return uuid ? uuid[0] : null;
    }

    const subId = extractSubId();
    if (!subId) {
        alert('Gagal extract ID sub-pemeriksaan dari URL:\n\n' + location.href +
              '\n\nPastikan kamu di halaman Pelaksanaan > Prosedur dari sub-pemeriksaan yg dituju.');
        return;
    }

    // ============ STATE ============
    const state = {
        subId,
        token: null,
        userId: null,
        auditor: null,        // { nip, nama, peran, peranLvl }
        excelData: null,      // list of { no, hasil, langkah }
        sheetName: null,
        excelConfig: { headerRow: 16, dataStartRow: 19, noCol: 1, hasilCol: 7, langkahCol: 2, stepCol: 1 },
        prosedurList: null,   // list of { no, id, nama, parent, akun }
        picStates: null,      // Map<prosedurId, {has_hasil, is_approved}>
        picPeran: null,       // {peran, peranLvl} dari dataPicHasil milik NIP ini
        prefilterStats: null, // {pic_count, filtered_to, skipped_filled, skipped_validated}
        submissions: null,    // list of { id, no, hasil }
        skipped: [],
        running: false,
        skipFilled: false,
        skipValidated: true,  // default ON (safer)
        validasiAT: false,    // opsi: langsung validasi AT setelah terisi (default OFF)
        peranSub: null,       // {NIP, Peran} akun yang sedang login di sub-pemeriksaan ini
        mode: 'lk',           // 'lk' | 'kinerja' (jenis PKP)
        modeUser: null,       // pilihan manual user (diingat lintas Mulai Lagi)
        cancelRequested: false, // user klik X saat proses → berhenti sebelum submit berikutnya
    };

    // ============ UI INJECTION ============
    const STYLE_PREFIX = 'siapf';
    const css = `
.${STYLE_PREFIX}-overlay { position:fixed; top:0; left:0; right:0; bottom:0; background:rgba(15,23,42,.6); backdrop-filter:blur(4px); z-index:2147483646; font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,sans-serif; }
.${STYLE_PREFIX}-modal { position:fixed; top:50%; left:50%; transform:translate(-50%,-50%); width:min(640px,92vw); max-height:88vh; background:#fff; border-radius:16px; box-shadow:0 20px 60px rgba(0,0,0,.3); z-index:2147483647; display:flex; flex-direction:column; overflow:hidden; }
.${STYLE_PREFIX}-header { padding:18px 22px; border-bottom:1px solid #e5e7eb; display:flex; align-items:center; justify-content:space-between; flex-shrink:0; }
.${STYLE_PREFIX}-title { font-size:16px; font-weight:700; color:#0f172a; margin:0; }
.${STYLE_PREFIX}-subtitle { font-size:11px; color:#94a3b8; margin:2px 0 0 0; }
.${STYLE_PREFIX}-close { background:none; border:none; cursor:pointer; padding:6px; color:#64748b; border-radius:6px; }
.${STYLE_PREFIX}-close:hover { background:#f1f5f9; color:#0f172a; }
.${STYLE_PREFIX}-body { padding:20px 22px; overflow-y:auto; flex:1; }
.${STYLE_PREFIX}-section { margin-bottom:18px; }
.${STYLE_PREFIX}-label { display:block; font-size:12px; font-weight:600; color:#475569; margin-bottom:6px; }
.${STYLE_PREFIX}-input, .${STYLE_PREFIX}-select { width:100%; padding:9px 12px; border:1px solid #cbd5e1; border-radius:8px; font-size:13px; box-sizing:border-box; font-family:inherit; }
.${STYLE_PREFIX}-input:focus, .${STYLE_PREFIX}-select:focus { outline:none; border-color:#6366f1; box-shadow:0 0 0 3px rgba(99,102,241,.15); }
.${STYLE_PREFIX}-grid { display:grid; grid-template-columns:1fr 1fr; gap:12px; }
.${STYLE_PREFIX}-grid-3 { display:grid; grid-template-columns:repeat(3,1fr); gap:12px; }
.${STYLE_PREFIX}-grid-4 { display:grid; grid-template-columns:repeat(4,1fr); gap:8px; }
.${STYLE_PREFIX}-btn { padding:11px 22px; background:linear-gradient(135deg,#6366f1,#8b5cf6); color:#fff; border:none; border-radius:9px; font-size:13px; font-weight:700; cursor:pointer; transition:all .15s; font-family:inherit; }
.${STYLE_PREFIX}-btn:hover:not(:disabled) { transform:translateY(-1px); box-shadow:0 6px 16px rgba(99,102,241,.35); }
.${STYLE_PREFIX}-btn:disabled { opacity:.5; cursor:not-allowed; }
.${STYLE_PREFIX}-btn-secondary { background:#f1f5f9; color:#475569; }
.${STYLE_PREFIX}-btn-secondary:hover:not(:disabled) { background:#e2e8f0; box-shadow:none; transform:none; }
.${STYLE_PREFIX}-progress-bar { width:100%; height:8px; background:#e2e8f0; border-radius:4px; overflow:hidden; }
.${STYLE_PREFIX}-progress-fill { height:100%; background:linear-gradient(90deg,#6366f1,#a855f7); transition:width .3s; width:0%; }
.${STYLE_PREFIX}-log { background:#0f172a; color:#e2e8f0; padding:12px; border-radius:8px; font-family:'SF Mono',Monaco,monospace; font-size:11px; max-height:280px; overflow-y:auto; line-height:1.6; }
.${STYLE_PREFIX}-log-ok { color:#34d399; }
.${STYLE_PREFIX}-log-skip { color:#94a3b8; }
.${STYLE_PREFIX}-log-fail { color:#f87171; }
.${STYLE_PREFIX}-log-stopped { color:#fbbf24; font-weight:700; }
.${STYLE_PREFIX}-log-info { color:#60a5fa; }
.${STYLE_PREFIX}-stat-card { padding:10px; border-radius:8px; text-align:center; }
.${STYLE_PREFIX}-stat-num { font-size:22px; font-weight:800; line-height:1; }
.${STYLE_PREFIX}-stat-label { font-size:10px; font-weight:500; margin-top:3px; text-transform:uppercase; letter-spacing:.5px; }
.${STYLE_PREFIX}-banner { padding:10px 14px; border-radius:8px; font-size:12px; line-height:1.5; }
.${STYLE_PREFIX}-banner-info { background:#dbeafe; color:#1e40af; border:1px solid #bfdbfe; }
.${STYLE_PREFIX}-banner-warn { background:#fef3c7; color:#92400e; border:1px solid #fde68a; }
.${STYLE_PREFIX}-banner-ok { background:#d1fae5; color:#065f46; border:1px solid #a7f3d0; }
.${STYLE_PREFIX}-banner-err { background:#fee2e2; color:#991b1b; border:1px solid #fecaca; }
.${STYLE_PREFIX}-step { font-size:11px; font-weight:600; color:#64748b; text-transform:uppercase; letter-spacing:.5px; margin-bottom:10px; }
.${STYLE_PREFIX}-hint { font-size:11px; color:#94a3b8; margin-top:4px; }
`;

    const styleEl = document.createElement('style');
    styleEl.id = STYLE_PREFIX + '-style';
    styleEl.textContent = css;
    document.head.appendChild(styleEl);

    const overlay = document.createElement('div');
    overlay.className = `${STYLE_PREFIX}-overlay`;
    overlay.style.display = 'none';
    overlay.innerHTML = `
        <div class="${STYLE_PREFIX}-modal">
            <div class="${STYLE_PREFIX}-header">
                <div>
                    <h2 class="${STYLE_PREFIX}-title">SIAP PKP Filler</h2>
                    <p class="${STYLE_PREFIX}-subtitle">v${VERSION} · by Bashid Effendi</p>
                </div>
                <button class="${STYLE_PREFIX}-close" id="${STYLE_PREFIX}-close" title="Tutup">
                    <svg width="20" height="20" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path d="M6 18L18 6M6 6l12 12"/></svg>
                </button>
            </div>
            <div class="${STYLE_PREFIX}-body" id="${STYLE_PREFIX}-body"></div>
        </div>
    `;
    document.body.appendChild(overlay);

    const bodyEl = overlay.querySelector('#' + STYLE_PREFIX + '-body');
    overlay.querySelector('#' + STYLE_PREFIX + '-close').addEventListener('click', () => {
        if (state.running) {
            if (!confirm('Hentikan proses? Prosedur yang sudah terkirim tetap tersimpan di SIAP; sisanya tidak dikirim.')) return;
            state.cancelRequested = true;
        }
        overlay.style.display = 'none';
    });

    // ============ HELPER: LOAD SHEETJS ============
    function loadSheetJS() {
        return new Promise((resolve, reject) => {
            if (window.XLSX) return resolve(window.XLSX);
            const s = document.createElement('script');
            s.src = SHEETJS_CDN;
            s.onload = () => window.XLSX ? resolve(window.XLSX) : reject(new Error('XLSX not loaded'));
            s.onerror = () => reject(new Error('Gagal load SheetJS dari CDN'));
            document.head.appendChild(s);
        });
    }

    // ============ CAPTURE TOKEN + USER_ID ============
    function captureLiveTokenAndUserId(timeoutMs = 10000) {
        return new Promise((resolve, reject) => {
            let capturedToken = null;
            let capturedUserId = null;
            const origSetHeader = XMLHttpRequest.prototype.setRequestHeader;
            const origOpen = XMLHttpRequest.prototype.open;
            const origFetch = window.fetch;
            let cleaned = false;

            function cleanup() {
                if (cleaned) return;
                cleaned = true;
                XMLHttpRequest.prototype.setRequestHeader = origSetHeader;
                XMLHttpRequest.prototype.open = origOpen;
                window.fetch = origFetch;
            }

            function tryExtractUserId(url) {
                if (capturedUserId || !url) return;
                const m = url.match(/dataPicHasil\/[^\/]+\/([a-f0-9-]{20,})/i);
                if (m) capturedUserId = m[1];
            }

            XMLHttpRequest.prototype.open = function(method, url) {
                this.__url = url;
                tryExtractUserId(url);
                return origOpen.apply(this, arguments);
            };
            XMLHttpRequest.prototype.setRequestHeader = function(name, value) {
                if (!capturedToken && name && name.toLowerCase() === 'authorization' &&
                    typeof value === 'string' && value.startsWith('Bearer ') &&
                    this.__url && this.__url.includes('/api/')) {
                    capturedToken = value.slice(7);
                }
                return origSetHeader.apply(this, arguments);
            };
            window.fetch = function(input, init) {
                const url = typeof input === 'string' ? input : (input && input.url);
                tryExtractUserId(url);
                if (!capturedToken && init && init.headers) {
                    const auth = init.headers.Authorization || init.headers.authorization ||
                        (typeof init.headers.get === 'function' && init.headers.get('Authorization'));
                    if (auth && typeof auth === 'string' && auth.startsWith('Bearer ')) {
                        capturedToken = auth.slice(7);
                    }
                }
                return origFetch.apply(this, arguments);
            };

            const start = Date.now();
            const poll = setInterval(() => {
                if (capturedToken) {
                    clearInterval(poll);
                    cleanup();
                    resolve({ token: capturedToken, userId: capturedUserId });
                } else if (Date.now() - start > timeoutMs) {
                    clearInterval(poll);
                    cleanup();
                    reject(new Error('Token nggak ter-capture dalam ' + (timeoutMs/1000) + 's'));
                }
            }, 100);

            // Trigger UI: klik tab Akun → Prosedur biar page kirim API request
            setTimeout(() => {
                const links = [...document.querySelectorAll('a')];
                const otherTab = links.find(a => {
                    const txt = a.textContent.trim();
                    return (txt === 'Akun' || txt === 'Dokumen Pemeriksaan') &&
                           (a.href.includes('/akun') || a.href.includes('/dokumen'));
                });
                if (otherTab) {
                    otherTab.click();
                    setTimeout(() => {
                        // Query ulang (DOM SPA berubah setelah klik). LK: "Prosedur";
                        // Kinerja: "Kriteria & Prosedur".
                        const prosLink = [...document.querySelectorAll('a')].find(a => {
                            const t = a.textContent.trim();
                            return (t === 'Prosedur' || t === 'Kriteria & Prosedur') && a.href.includes('/prosedur');
                        });
                        if (prosLink) prosLink.click();
                    }, 1500);
                }
            }, 200);
        });
    }

    // ============ EXCEL PARSING ============
    // Kode KKP PKP Kinerja, mis. "B.1.1.1.3-K2" (awalan "B." opsional).
    const KKP_RE = /^\s*(?:B\s*\.\s*)?(\d+(?:\s*\.\s*\d+)*)\s*\.?\s*[-–—]\s*(K\s*\d+)\s*$/i;
    // Format BAWAAN export SIAP (kolom "KKP No." kosong), kolom A berisi:
    // judul pertanyaan "B.1.1.1.3", kriteria "K1".., atau nomor langkah "1"/"7"/"a".
    // Pola export: blok baris langkah → judul pertanyaannya → daftar kriterianya.
    // Urutan langkah DI DALAM blok acak terhadap K1..Kn (terbukti PKP Kinerja
    // Andrew, 1 Des 2026) — jadi kriteria TIDAK pernah ditebak dari urutan.
    const PERT_RE = /^\s*B(?:\s*\.\s*\d+)+\s*\.?\s*$/i;
    const KRIT_RE = /^\s*K\s*\d+\s*\.?\s*$/i;
    const STEP_RE = /^\s*(?:\d+[a-z]?|[a-z])\s*[.)]?\s*$/i;
    function normPert(s) {
        return String(s || '').replace(/\s+/g, '').replace(/^B\./i, '').replace(/\.+$/, '');
    }

    // mode 'lk'      : kode prosedur di noCol (default A); baris diambil kalau
    //                  kode diawali "B." & kolom Hasil terisi. (Perilaku lama.)
    // mode 'kinerja' : kode KKP di noCol (default E, mis. "B.1.1.1.3-K2"),
    //                  nomor langkah di stepCol (A); baris diambil kalau kolom
    //                  KKP berpola "...-K<n>" & kolom Hasil terisi. Bila KKP
    //                  kosong (format bawaan SIAP), baris langkah tetap diambil
    //                  dgn .noKkp + .pert (pertanyaan dari judul yg menyusulnya).
    // Kalau 0 baris tapi file kelihatan cocok mode lain → results.hint.
    async function parseExcel(file, sheetName, config, mode = 'lk') {
        const XLSX = await loadSheetJS();
        const buf = await file.arrayBuffer();
        const wb = XLSX.read(buf, { type: 'array' });
        if (!wb.SheetNames.includes(sheetName)) {
            throw new Error(`Sheet "${sheetName}" tidak ada. Sheet tersedia: ${wb.SheetNames.join(', ')}`);
        }
        const ws = wb.Sheets[sheetName];
        const results = [];
        if (!ws['!ref']) return results;
        const range = XLSX.utils.decode_range(ws['!ref']);
        // Guard .v == null: sel formula tanpa cached value / sel non-data
        // jangan jadi string "undefined"/"null" yang nyasar ke-submit.
        const cellAt = (r, col) => {
            if (!col || col < 1) return '';
            const cell = ws[XLSX.utils.encode_cell({ r, c: col - 1 })];
            return (cell && cell.v != null) ? String(cell.v).trim() : '';
        };
        let kinerjaLike = 0, lkLike = 0, kkpRows = 0, stepHasil = 0, sawKrit = false, kritRows = 0, pertHasil = 0, adaKrit = false;
        let pending = [], header = '', lastP = '';   // format bawaan: langkah menunggu judul pertanyaannya
        for (let r = config.dataStartRow - 1; r <= range.e.r; r++) {
            const no = cellAt(r, config.noCol);
            const hasil = cellAt(r, config.hasilCol);
            const langkah = cellAt(r, config.langkahCol);
            if (mode === 'kinerja') {
                const a = cellAt(r, config.stepCol || 1);
                const isP = PERT_RE.test(a), isK = !isP && KRIT_RE.test(a);
                const kkpCell = !!(no && KKP_RE.test(no));
                if (isP) {
                    header = lastP = normPert(a);
                    if (hasil) { lkLike++; pertHasil++; }   // simpulan pertanyaan: belum diisi otomatis
                    continue;
                }
                if (isK) {
                    adaKrit = true;
                    // Kriteria pertama sesudah judul = judul itu pertanyaan daun → blok
                    // langkah sebelumnya milik pertanyaan ini.
                    if (header) { pending.forEach(x => { x.pert = header; }); pending = []; header = ''; }
                    // Hasil level kriteria (disimpan SIAP lewat jalur yang sama dgn langkah).
                    if (hasil) { results.push({ no: kkpCell ? no : '', step: a, hasil, langkah, pert: lastP, krit: true }); kritRows++; }
                    continue;
                }
                if (kkpCell) {
                    if (hasil) { results.push({ no, step: a, hasil, langkah }); kkpRows++; }
                    continue;
                }
                if (STEP_RE.test(a) && langkah) {
                    header = '';
                    const row = { no: '', step: a, hasil, langkah, pert: '', noKkp: true };
                    pending.push(row);
                    if (hasil) results.push(row);
                }
            } else {
                if (no && no.startsWith('B.') && hasil) {
                    results.push({ no, hasil, langkah });
                } else if (hasil && KKP_RE.test(cellAt(r, 5))) kinerjaLike++;
                else if (hasil && STEP_RE.test(cellAt(r, 1))) stepHasil++;
                if (KRIT_RE.test(cellAt(r, 1))) sawKrit = true;
            }
        }
        // PKP LK dibuka sbg Kinerja: baris "B.x" berisi hasil lebih banyak dari baris langkah → tolak.
        if (mode === 'kinerja' && !kkpRows && !adaKrit && lkLike && lkLike >= results.length) {
            const none = []; none.hint = 'lk'; return none;
        }
        if (!results.length) {
            if (mode !== 'kinerja' && (kinerjaLike || (sawKrit && stepHasil))) results.hint = 'kinerja';
            if (mode === 'kinerja' && lkLike && !adaKrit) results.hint = 'lk';
        }
        if (mode === 'kinerja') results.pertHasil = pertHasil;
        return results;
    }

    async function getSheetNames(file) {
        const XLSX = await loadSheetJS();
        const buf = await file.arrayBuffer();
        const wb = XLSX.read(buf, { type: 'array', bookSheets: true });
        return wb.SheetNames;
    }

    // ============ DEEP-LINK: BUKA PKP SAYA (file asli di Perencanaan) ============
    // SIAP nggak expose endpoint download file langsung (file disajikan via
    // office viewer ONLYOFFICE-style). Jadi tombol ini LONCAT ke halaman file
    // PKP kamu di Perencanaan → di baris namamu klik "Lihat File" (buka viewer)
    // → download dari viewer buat ambil file ASLI. ("Download File" doang nggak
    // langsung nyimpen — harus Lihat File dulu, dikonfirmasi user 2026-06-21.)
    // Container "Program Kerja Perseorangan" dicari via kontainermenu
    // (indeks A). Verified empiris 2026-06-21: container-id stabil, URL detail
    // /perencanaan/dokumenpemeriksaan/{containerId} nampilin daftar file PKP.
    async function openMyPkp(onStatus, win) {
        const setS = onStatus || (() => {});
        const sid = String(state.subId).toLowerCase();
        const base = `${BASE_API}/pemeriksaan/subpemeriksaan/${state.subId}/perencanaan/dokumenpemeriksaan`;
        const guidRe = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
        let containerId = null;
        try {
            setS('Ambil token dari halaman (tab switch sebentar — normal)…');
            const cap = await captureLiveTokenAndUserId();
            state.token = cap.token;
            setS('Cari dokumen PKP kamu…');
            const resp = await apiGet(`/api/subpemeriksaan/dok/kontainermenu?indeks=A&subid=${sid}`);
            const items = Array.isArray(resp) ? resp : (Array.isArray(resp.data) ? resp.data : []);
            const pkp = items.find(c => /program kerja perseorangan/i.test(JSON.stringify(c)));
            if (pkp) {
                // Ambil GUID container (bukan subId). Coba key id eksplisit dulu,
                // fallback ke field bernilai-GUID pertama yang bukan subId.
                for (const k of ['Id', 'id', 'KontainerId', 'kontainerId', 'IdKontainer']) {
                    if (pkp[k] && guidRe.test(String(pkp[k])) && String(pkp[k]).toLowerCase() !== sid) { containerId = pkp[k]; break; }
                }
                if (!containerId) for (const k in pkp) {
                    const v = pkp[k];
                    if (guidRe.test(String(v)) && String(v).toLowerCase() !== sid) { containerId = v; break; }
                }
            }
        } catch (e) { /* fallback: buka halaman daftar dokumen */ }

        const url = containerId ? `${base}/${containerId}` : base;
        // win dibuka SINKRON di handler (anti popup-block); redirect di sini.
        if (win && !win.closed) { win.location.href = url; } else { window.open(url, '_blank'); }
        return { direct: !!containerId };
    }

    // ============ API CALLS ============
    function getXsrfToken() {
        const m = document.cookie.split(';').map(c => c.trim()).find(c => c.startsWith('XSRF-TOKEN='));
        return m ? decodeURIComponent(m.split('=')[1]) : '';
    }

    // Request dgn batas waktu: kalau SIAP menggantung, jadi error (bukan overlay
    // macet selamanya). Pakai Promise.race supaya tetap jalan walau fetch di
    // halaman dibungkus skrip lain yang tidak meneruskan AbortSignal. Body ikut
    // dibaca di dalam batas waktu yang sama.
    async function fetchJson(path, init, timeoutMs) {
        const ctl = (typeof AbortController !== 'undefined') ? new AbortController() : null;
        const msg = `Timeout ${Math.round(timeoutMs / 1000)}s — SIAP tidak merespons`;
        let timer = null;
        const timeout = new Promise((_, rej) => {
            timer = setTimeout(() => { if (ctl) ctl.abort(); rej(new Error(msg)); }, timeoutMs);
        });
        timeout.catch(() => {});
        try {
            const r = await Promise.race([
                fetch(BASE_API + path, Object.assign({}, init, ctl ? { signal: ctl.signal } : {})),
                timeout
            ]);
            if (!r.ok) {
                let detail = '';
                try { const j = await Promise.race([r.json(), timeout]); detail = j.error ? `${j.error.code}: ${j.error.message}` : JSON.stringify(j); } catch(e) {}
                throw new Error(`HTTP ${r.status} — ${detail}`);
            }
            return await Promise.race([r.json(), timeout]);
        } catch (e) {
            if (e && e.name === 'AbortError') throw new Error(msg);
            throw e;
        } finally {
            clearTimeout(timer);
        }
    }

    async function apiGet(path) {
        return fetchJson(path, {
            headers: {
                'Accept': 'application/json',
                'Authorization': 'Bearer ' + state.token,
                'X-XSRF-TOKEN': getXsrfToken()
            }
        }, 30000);
    }

    async function apiPost(path, payload) {
        return fetchJson(path, {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json',
                'Accept': 'application/json',
                'Authorization': 'Bearer ' + state.token,
                'X-XSRF-TOKEN': getXsrfToken()
            },
            body: JSON.stringify(payload)
        }, 45000);
    }

    // ============ DETECT AUDITOR ============
    async function detectAuditor(prosedurList) {
        if (!prosedurList || !prosedurList.length) return null;
        let lastErr = null;
        for (const item of prosedurList.slice(0, 3)) {
            try {
                const d = await apiGet(`/api/subpemeriksaan/prosedur/detail/${item.id}`);
                if (d.success && d.data && d.data.Pic && d.data.Pic.length) {
                    const pic = d.data.Pic.find(p => p.IsMyNip) || d.data.Pic[0];
                    return {
                        nip: pic.NIP || '',
                        nama: pic.Nama || '',
                        peran: pic.Peran || 'Anggota Tim',
                        peranLvl: pic.PeranLvl || '6'
                    };
                }
            } catch(e) { lastErr = e.message; }
        }
        throw new Error('Auto-detect auditor gagal: ' + (lastErr || 'no Pic data'));
    }

    // ============ FETCH PIC IDs ============
    async function fetchProjectId(subId) {
        // ProjectId (= Pemeriksaan.Id) di slot kedua URL dataPicHasil.
        // Fetch dari endpoint subpemeriksaan/data yang selalu work.
        const d = await apiGet(`/api/subpemeriksaan/data/${subId}`);
        if (!d || !d.data || !d.data.ProjectId) throw new Error('ProjectId not found');
        state.peranSub = d.data.PeranSubPemeriksaan || null;
        return d.data.ProjectId;
    }

    async function fetchUserPicStates(subId, projectId, targetNip) {
        // Return Map<prosedurId, {has_hasil, is_approved}>
        const d = await apiGet(`/api/subpemeriksaan/prosedur/bundle/dataPicHasil/${subId}/${projectId}`);
        if (!d.success || !Array.isArray(d.data)) throw new Error('dataPicHasil response invalid');
        const target = String(targetNip).trim();
        const states = new Map();
        let peran = null;
        for (const it of d.data) {
            if (String(it.NIP || '').trim() === target && it.IsPic) {
                // Peran asli auditor di exam ini (verified format "Anggota Tim"/"6").
                if (!peran && it.Peran && String(it.Peran).trim()) {
                    peran = { peran: String(it.Peran).trim(), peranLvl: it.PeranLvl != null ? String(it.PeranLvl).trim() : '' };
                }
                if (it.PemeriksaanProsedurId) {
                    states.set(it.PemeriksaanProsedurId.toUpperCase(), {
                        has_hasil: !!it.HasilSusun,
                        // Validasi AT (IsSiapReview) juga mengunci isian di SIAP.
                        is_approved: !!(it.IsApprovedByKT || it.IsApprovedByKST || it.IsSiapReview),
                        at: !!it.IsSiapReview
                    });
                }
            }
        }
        state.picPeran = peran;
        return states;
    }

    // ============ MATCH PROSEDUR ============
    function textSimilarity(a, b) {
        if (!a || !b) return 0;
        const al = a.toLowerCase().trim();
        const bl = b.toLowerCase().trim();
        if (al === bl) return 1;
        if (al.slice(0, 80) === bl.slice(0, 80)) return 0.95;
        const aw = new Set(al.split(/\s+/));
        const bw = new Set(bl.split(/\s+/));
        if (!aw.size || !bw.size) return 0;
        let overlap = 0;
        for (const w of aw) if (bw.has(w)) overlap++;
        return overlap / Math.max(aw.size, bw.size);
    }

    function matchProsedur(webProsedurs, excelData) {
        const excelByNo = {};
        for (const d of excelData) {
            if (!excelByNo[d.no]) excelByNo[d.no] = [];
            excelByNo[d.no].push(d);
        }
        const used = new Set();
        const submissions = [];
        const skipped = [];
        for (const item of webProsedurs) {
            const no = item.no;
            const webNama = item.nama || '';
            if (!excelByNo[no]) { skipped.push({ no, reason: 'Tidak ada di Excel' }); continue; }
            const candidates = excelByNo[no];
            const available = candidates.map((c, i) => [i, c]).filter(([i]) => !used.has(no + '|' + i));
            if (!available.length) { skipped.push({ no, reason: 'Semua kemunculan sudah terpakai' }); continue; }
            let best;
            if (available.length === 1) {
                best = available[0];
            } else if (webNama) {
                const scored = available.map(([i, c]) => [textSimilarity(webNama, c.langkah || ''), i, c]);
                scored.sort((a, b) => b[0] - a[0]);
                best = scored[0][0] >= 0.1 ? [scored[0][1], scored[0][2]] : available[0];
            } else {
                best = available[0];
            }
            used.add(no + '|' + best[0]);
            const hasil = best[1].hasil;
            if (hasil && hasil.trim()) {
                // ragu: teks langkah Excel & SIAP kurang mirip → tetap diisi seperti
                // biasa, tapi tidak divalidasi otomatis (validasi mengunci isian).
                const ragu = !(textSimilarity(stripLeadNum(webNama), stripLeadNum(best[1].langkah || '')) >= 0.6);
                submissions.push({ id: item.id, no, hasil: hasil.trim(), ragu });
            } else {
                skipped.push({ no, reason: 'Hasil kosong' });
            }
        }
        return { submissions, skipped };
    }

    // ============ KINERJA: KODE KKP + MATCHING ============
    // Di PKP Kinerja, Kode prosedur web cuma nomor langkah ("1","3"…) dan teks
    // langkah banyak yang IDENTIK antar-kriteria (1 kalimat bisa muncul 31x).
    // Kunci unik = Pertanyaan + Kriteria + nomor langkah = kolom "KKP No."
    // Excel (mis. B.1.1.1.3-K2) + kolom A. Kode Kriteria (K2) & Pertanyaan
    // (1.1.1.3) diambil dari prosedur/detail/{kriteriaId} (Kode + AkunData.Kode),
    // fallback dataAkun. Verified 2026-11-30 exam Kinerja RSUD: 127/127 unik.
    function normKkp(s) {
        const m = String(s || '').match(KKP_RE);
        return m ? `${m[1].replace(/\s+/g, '')}-${m[2].replace(/\s+/g, '').toUpperCase()}` : '';
    }
    // Normalisasi Kode langkah UTUH (bukan cuma angka pertama): spasi & titik/
    // kurung di ujung dibuang, nol di depan tiap angka dibuang. "01"→"1",
    // "7."→"7", "1a"≠"1b", "1.1"≠"1.2", "a"≠"b". Kosong → ''.
    function normStep(s) {
        return String(s == null ? '' : s).toLowerCase().replace(/\s+/g, '')
            .replace(/[.)]+$/, '').replace(/\d+/g, d => String(parseInt(d, 10)));
    }
    // Buang nomor di awal teks langkah: "1. ", "1.10 ", "1.1. ", "1)", "a. ".
    // Dipakai simetris di Excel & SIAP, jadi aman walau teks asli diawali angka.
    function stripLeadNum(t) {
        return String(t || '').replace(/^\s*(?:\d+(?:\.\d+)*(?:[\.\)]\s*|\s+)|[a-z][\.\)]\s*)/i, '').trim();
    }

    // fullList   : semua prosedur exam → semuanya diberi .pert (kode pertanyaan,
    //              dari dataAkun) utk pencocokan baris Excel tanpa No. KKP.
    // skipKriteria: Excel tidak memakai No. KKP sama sekali → kode kriteria tak
    //              diperlukan; lewati puluhan panggilan detail kriteria.
    async function attachKinerjaKeys(list, onStatus, fullList, opts) {
        const setS = onStatus || (() => {});
        const U = x => String(x || '').toUpperCase();
        const akunKode = new Map();
        try {
            const da = await apiGet(`/api/subpemeriksaan/prosedur/bundle/dataAkun/${state.subId}`);
            (Array.isArray(da && da.data) ? da.data : []).forEach(a => akunKode.set(U(a.Id), a.Kode));
        } catch (e) { /* fallback: AkunData di detail kriteria */ }
        const semua = fullList || list;
        for (const p of semua) p.pert = normPert(akunKode.get(U(p.akun)) || '');
        const pertOk = semua.filter(p => p.pert).length;
        if (opts && opts.skipKriteria) {
            for (const p of list) p.kkp = '';
            return { kriteria: 0, kriteriaOk: 0, prosedurOk: 0, errCount: 0, firstErr: '', recovered: 0, pertOk, total: semua.length, akunOk: akunKode.size, kritList: [] };
        }
        const asli = new Map(); // id kriteria (huruf besar) -> id asli dari SIAP
        for (const p of semua) if (p.parent && !asli.has(U(p.parent))) asli.set(U(p.parent), p.parent);
        const kritIds = [...new Set(list.map(p => U(p.parent)).filter(Boolean)
            .concat(((opts && opts.kritIds) || []).map(U)))];
        const krit = new Map(); // kritId -> { kode, akun }
        const gagal = new Set();
        let done = 0, firstErr = '';
        const ambil = async id => {
            try {
                const d = await apiGet(`/api/subpemeriksaan/prosedur/detail/${id}`);
                const dd = d && d.data;
                if (dd && dd.Kode) {
                    krit.set(id, {
                        kode: String(dd.Kode).trim(),
                        akun: dd.AkunData && dd.AkunData.Kode ? String(dd.AkunData.Kode).trim() : '',
                        nama: dd.Nama ? String(dd.Nama) : ''
                    });
                }
                gagal.delete(id);
            } catch (e) {
                // kriteria gagal → dicoba ulang di bawah; tetap gagal → prosedurnya di-skip, bukan ditebak
                gagal.add(id);
                if (!firstErr) firstErr = e.message;
            }
        };
        for (let i = 0; i < kritIds.length; i += 5) {
            await Promise.all(kritIds.slice(i, i + 5).map(async id => { await ambil(id); done++; }));
            setS(`ambil kode kriteria ${done}/${kritIds.length}…`);
        }
        // SIAP kadang lambat sesaat (timeout 30s di satu kriteria). Ini cuma GET (baca), jadi aman diulang:
        // maks 2 putaran, satu per satu supaya tidak menambah beban.
        const awalGagal = gagal.size;
        for (let putaran = 1; putaran <= 2 && gagal.size && !state.cancelRequested; putaran++) {
            await new Promise(r => setTimeout(r, 1500));
            const ids = [...gagal];
            for (let j = 0; j < ids.length && !state.cancelRequested; j++) {
                setS(`ulang kode kriteria ${j + 1}/${ids.length} (putaran ${putaran})…`);
                await ambil(ids[j]);
            }
        }
        const errCount = gagal.size;
        const recovered = awalGagal - errCount;
        if (kritIds.length && !krit.size) {
            throw new Error(`Gagal ambil kode kriteria dari SIAP (${firstErr || 'respons kosong'}). Refresh halaman SIAP / login ulang, lalu Mulai Lagi.`);
        }
        let ok = 0;
        for (const p of list) {
            const k = krit.get(U(p.parent));
            const aKode = (k && k.akun) || akunKode.get(U(p.akun)) || '';
            p.kkp = (k && k.kode && aKode) ? normKkp(`${aKode}-${k.kode}`) : '';
            if (!p.pert && aKode) p.pert = normPert(aKode);
            if (p.kkp) ok++;
        }
        // Daftar kriteria (target pengisian hasil level kriteria). Pertanyaan dari
        // detail kriteria; kalau kosong, dari langkah anaknya (dataAkun).
        const anakPert = new Map();
        for (const p of semua) if (p.parent && p.pert && !anakPert.has(U(p.parent))) anakPert.set(U(p.parent), p.pert);
        const kritList = [...krit].map(([id, k]) => ({
            id: asli.get(id) || id, kode: k.kode, nama: k.nama,
            pert: normPert(k.akun) || anakPert.get(id) || ''
        }));
        return { kriteria: kritIds.length, kriteriaOk: krit.size, prosedurOk: ok, errCount, firstErr, recovered, pertOk, total: semua.length, akunOk: akunKode.size, kritList };
    }

    function normTxt(t) {
        return stripLeadNum(t).toLowerCase().replace(/\s+/g, ' ').trim();
    }

    // Irisan kata (tanpa jalan pintas "80 karakter awal sama" milik
    // textSimilarity — langkah RSUD banyak yang awalannya identik). Dipakai
    // HANYA untuk MENOLAK pasangan yang teksnya jelas lain, tak pernah menerima.
    function wordOverlap(a, b) {
        const tok = s => new Set(String(s).toLowerCase().replace(/[^a-z0-9]+/g, ' ').split(' ').filter(w => w.length > 1));
        const A = tok(a), B = tok(b);
        if (!A.size || !B.size) return 1;
        let n = 0;
        for (const w of A) if (B.has(w)) n++;
        return n / Math.max(A.size, B.size);
    }

    // Irisan kata pada bagian SETELAH awalan yang sama (dimundurkan ke batas
    // kata). Kata umum di awal ("lakukan", "berdasarkan hasil pemahaman…")
    // tak lagi bikin dua langkah berbeda kelihatan mirip. Teks yang cuma beda
    // ekor kecil (titik, kata tambahan di akhir) → sisa salah satunya kosong → 1.
    function tailOverlap(a, b) {
        let i = 0;
        const n = Math.min(a.length, b.length);
        while (i < n && a[i] === b[i]) i++;
        while (i > 0 && i < n && a[i - 1] !== ' ') i--;
        return wordOverlap(a.slice(i), b.slice(i));
    }

    // webList : prosedur yang akan diproses (sudah difilter PIC/skip) + .kkp
    // fullList: SEMUA prosedur exam — buat tahu langkah saudara yang terfilter
    //           (divalidasi/terisi/bukan PIC), supaya barisnya nggak bisa
    //           dialihkan ke langkah lain.
    // Aturan (semua wajib KKP sama):
    //  1. Nomor langkah Excel (kol. A) = Kode web, baris unik di Excel, dan Kode
    //     itu unik di antara langkah kriteria tsb di SIAP → pasang.
    //     (Export SIAP memakai Kode web sbg nomor, mis. 7/8/10 — terverifikasi.)
    //  2. Baris dgn nomor EKSPLISIT yang beda (termasuk huruf: "a" ≠ "b") =
    //     milik langkah lain (atau yang sudah dihapus) → TIDAK PERNAH dipakai.
    //  3. Sisanya (baris tanpa nomor / nomor sama tapi dobel) dipasang hanya
    //     kalau teks langkah SAMA PERSIS dan teks itu unik di antara semua
    //     langkah kriteria tsb di SIAP; atau kriteria memang cuma 1 langkah dan
    //     ada tepat 1 baris tanpa nomor yang teksnya mirip (≥ 0.5).
    //  Selain itu → skip. Salah kirim ke sistem audit lebih buruk dari skip.
    function matchKinerja(webList, excelData, fullList) {
        const U = x => String(x || '').toUpperCase();
        // kriteriaId -> { count, txt: Map(teks -> jumlah), kode: Map(Kode -> jumlah) }
        const perParent = new Map();
        for (const p of (fullList || webList)) {
            const P = U(p.parent);
            if (!P) continue;
            let e = perParent.get(P);
            if (!e) { e = { count: 0, txt: new Map(), kode: new Map(), items: [] }; perParent.set(P, e); }
            e.count++;
            e.items.push(p);
            const t = normTxt(p.nama);
            if (t) e.txt.set(t, (e.txt.get(t) || 0) + 1);
            const k = normStep(p.no);
            if (k) e.kode.set(k, (e.kode.get(k) || 0) + 1);
        }
        const exByKey = new Map();
        excelData.forEach((d, i) => {
            if (d.krit) return;            // baris kriteria → matchKriteria
            const k = normKkp(d.no);
            if (!k) return;
            if (!exByKey.has(k)) exByKey.set(k, []);
            exByKey.get(k).push({ i, d });
        });
        const used = new Set();
        const picked = new Map(); // web.id -> { c: kandidat Excel, via, textDiff }
        const drift = new Map();  // web.id -> alasan skip "PKP Excel versi lama"
        const avail = w => (exByKey.get(w.kkp) || []).filter(c => !used.has(c.i));
        const ownStep = (c, ws) => { const cs = normStep(c.d.step); return !cs || cs === ws; };
        const label = w => w.kkp
            ? `${w.kkp} #${normStep(w.no) || w.no}`
            : `${w.pert ? w.pert + ' ' : ''}#${w.no} "${stripLeadNum(w.nama).slice(0, 30)}"`;

        // Pass 1: nomor langkah sama persis, unik di Excel DAN unik di antara
        // langkah kriteria itu di SIAP (Kode dobel → serahkan ke aturan teks).
        for (const w of webList) {
            const ws = normStep(w.no);
            if (!w.kkp || !ws) continue;
            const info = perParent.get(U(w.parent));
            if (!info || info.kode.get(ws) !== 1) continue;
            const same = avail(w).filter(c => normStep(c.d.step) === ws);
            if (same.length !== 1) continue;
            // Penjaga "PKP Excel versi lama" (nomor langkah sudah bergeser/dipakai
            // ulang di SIAP). Di alur normal teks Excel = nama langkahnya sendiri,
            // jadi dua cek ini tak pernah kepicu; keduanya hanya bisa bikin skip.
            const tx = normTxt(same[0].d.langkah), wt = normTxt(w.nama);
            if (tx && wt && tx !== wt) {
                if (info.items.some(p => p.id !== w.id && normTxt(p.nama) === tx)) {
                    drift.set(w.id, 'Nomor langkah menunjuk langkah lain — PKP Excel mungkin versi lama');
                    continue;
                }
                if (tailOverlap(tx, wt) < 0.5) {
                    drift.set(w.id, 'Teks langkah di Excel jauh beda dengan SIAP — PKP Excel mungkin versi lama');
                    continue;
                }
            }
            used.add(same[0].i);
            picked.set(w.id, { c: same[0], via: 'langkah', textDiff: !!(tx && wt && tx !== wt) });
        }
        // Pass 2: sisanya, dengan aturan 2 & 3.
        for (const w of webList) {
            if (!w.kkp || picked.has(w.id) || drift.has(w.id)) continue;
            const ws = normStep(w.no);
            const cands = avail(w).filter(c => ownStep(c, ws));
            if (!cands.length) continue;
            const info = perParent.get(U(w.parent));
            const wt = normTxt(w.nama);
            let c = null, via = '';
            if (wt && info && info.txt.get(wt) === 1) {
                const exact = cands.filter(x => normTxt(x.d.langkah) === wt);
                if (exact.length === 1) { c = exact[0]; via = 'teks sama persis'; }
            }
            if (!c && info && info.count === 1 && cands.length === 1 && !normStep(cands[0].d.step) &&
                textSimilarity(stripLeadNum(w.nama), stripLeadNum(cands[0].d.langkah)) >= 0.5) {
                c = cands[0]; via = 'kriteria 1 langkah';
            }
            if (c) { used.add(c.i); picked.set(w.id, { c, via }); }
        }

        // Pass 3: baris Excel TANPA No. KKP (format bawaan export SIAP). Kunci =
        // teks langkah SAMA PERSIS + nomor langkah (kol. A) + pertanyaan (judul
        // pertanyaan yang menyusul blok langkahnya di Excel). Dipasang hanya bila
        // tepat SATU prosedur di SELURUH exam yang cocok dan langkah itu tidak
        // diklaim baris Excel lain. Urutan baris dalam blok tidak pernah dipakai.
        const noKkpRows = excelData.map((d, i) => ({ d, i })).filter(x => x.d.noKkp && !x.d.krit && !normKkp(x.d.no));
        const why = new Map(); // web.id -> alasan skip dari pass 3
        if (noKkpRows.length) {
            const byTxt = new Map(); // teks ternormalisasi -> [prosedur SIAP]
            for (const p of (fullList || webList)) {
                const t = normTxt(p.nama);
                if (!t) continue;
                if (!byTxt.has(t)) byTxt.set(t, []);
                byTxt.get(t).push(p);
            }
            const claim = new Map(); // prosedur.id -> [baris Excel]
            for (const x of noKkpRows) {
                const tx = normTxt(x.d.langkah), st = normStep(x.d.step);
                if (!tx) continue;
                let c = (byTxt.get(tx) || []).filter(p => !st || normStep(p.no) === st);
                const pt = normPert(x.d.pert);
                // Batasi ke pertanyaannya hanya kalau SEMUA kandidat punya kode
                // pertanyaan (kalau tidak, pembatasan bisa menyembunyikan kembaran).
                if (pt && c.length && c.every(p => p.pert)) {
                    const inP = c.filter(p => p.pert === pt);
                    if (!inP.length) { c.forEach(p => why.set(p.id, 'Pertanyaan di Excel beda dengan SIAP — tidak dipaksakan')); continue; }
                    c = inP;
                }
                if (c.length > 1) { c.forEach(p => why.set(p.id, 'Teks & nomor langkah dobel di SIAP — tidak dipaksakan')); continue; }
                if (c.length !== 1) continue;
                if (!claim.has(c[0].id)) claim.set(c[0].id, []);
                claim.get(c[0].id).push(x);
            }
            const inWeb = new Set(webList.map(w => w.id));
            for (const [id, xs] of claim) {
                if (picked.has(id) || drift.has(id) || !inWeb.has(id)) continue;
                if (xs.length !== 1 || used.has(xs[0].i)) { why.set(id, 'Lebih dari satu baris Excel untuk langkah ini — tidak dipaksakan'); continue; }
                used.add(xs[0].i);
                picked.set(id, { c: xs[0], via: 'teks + pertanyaan' });
            }
        }

        const submissions = [], skipped = [];
        for (const w of webList) {
            const p = picked.get(w.id);
            if (p) {
                submissions.push({ id: w.id, no: label(w) + (p.via === 'langkah' ? '' : ` (${p.via})`), hasil: p.c.d.hasil.trim(), textDiff: !!p.textDiff });
                continue;
            }
            const ws = normStep(w.no);
            let reason;
            if (drift.has(w.id)) reason = drift.get(w.id);
            else if (why.has(w.id)) reason = why.get(w.id);
            else if (noKkpRows.length && !exByKey.size) reason = 'Tidak ada baris Excel dengan teks & nomor langkah yang sama';
            else if (!w.kkp) reason = 'Kode KKP web gagal direkonstruksi';
            else if (!exByKey.has(w.kkp)) reason = 'KKP tidak ada di Excel';
            else if (!exByKey.get(w.kkp).some(c => ownStep(c, ws))) reason = 'Tidak ada baris Excel utk langkah ini (baris yang ada milik langkah lain)';
            else reason = 'Ambigu dalam kriteria — tidak dipaksakan';
            skipped.push({ no: label(w), reason });
        }
        return { submissions, skipped };
    }

    // Hasil level KRITERIA (baris "K1".."Kn" di Excel). SIAP menyimpannya lewat
    // jalur yang sama dgn langkah (halaman detail & PROSEDUR_store sama —
    // terverifikasi dari kode SIAP 2.11.275, 1 Des 2026). Kunci = pertanyaan +
    // kode kriteria (= No. KKP, mis. 1.1.1.3-K2): dari kolom E bila ada, kalau
    // kosong dari judul pertanyaan tepat di atas baris kriteria.
    // targets: kriteria yang boleh diisi (PIC, lolos opsi skip); semuaKrit: semua
    // kriteria yg dikenal (utk alasan skip yang jujur).
    function matchKriteria(targets, rows, semuaKrit) {
        const kunci = (pert, kode) => (pert && kode) ? normKkp(`${pert}-${kode}`) : '';
        const tByKey = new Map();
        for (const t of targets) {
            const k = kunci(t.pert, t.kode);
            if (!k) continue;
            if (!tByKey.has(k)) tByKey.set(k, []);
            tByKey.get(k).push(t);
        }
        const dikenal = new Set((semuaKrit || targets).map(t => kunci(t.pert, t.kode)).filter(Boolean));
        const rByKey = new Map(), skipped = [], submissions = [];
        rows.forEach(d => {
            const k = normKkp(d.no) || kunci(normPert(d.pert), String(d.step || '').trim());
            if (!k) { skipped.push({ no: `${d.step || '?'} (kriteria)`, reason: 'Pertanyaan kriteria tidak diketahui di Excel' }); return; }
            if (!rByKey.has(k)) rByKey.set(k, []);
            rByKey.get(k).push(d);
        });
        for (const [k, rs] of rByKey) {
            const no = `${k} (kriteria)`;
            const ts = tByKey.get(k) || [];
            if (rs.length > 1) { skipped.push({ no, reason: 'Lebih dari satu baris kriteria ini di Excel — tidak dipaksakan' }); continue; }
            if (!ts.length) {
                skipped.push({ no, reason: dikenal.has(k) ? 'Kriteria dilewati (bukan PIC / sudah divalidasi / sudah terisi)' : 'Kriteria tidak ditemukan di SIAP, atau bukan PIC / dilewati opsi skip' });
                continue;
            }
            if (ts.length > 1) { skipped.push({ no, reason: 'Kode kriteria dobel di SIAP — tidak dipaksakan' }); continue; }
            const d = rs[0], t = ts[0];
            const tx = normTxt(d.langkah), wt = normTxt(t.nama);
            if (tx && wt && tx !== wt && tailOverlap(tx, wt) < 0.5) {
                skipped.push({ no, reason: 'Teks kriteria di Excel beda dengan SIAP — tidak dipaksakan' });
                continue;
            }
            submissions.push({ id: t.id, no, hasil: d.hasil.trim(), textDiff: !!(tx && wt && tx !== wt), krit: true });
        }
        return { submissions, skipped };
    }

    // ============ CLASSIFY ERROR ============
    function classifyError(msg) {
        if (!msg) return { sistemik: true, category: 'unknown' };
        const low = msg.toLowerCase();
        if (low.includes('bukan pic')) return { sistemik: false, category: 'not_pic' };
        if (low.includes('tidak memiliki akses') || low.includes('tidak berhak')) return { sistemik: false, category: 'no_access' };
        if (low.includes('sudah final') || low.includes('sudah disubmit') || low.includes('sudah divalidasi')) return { sistemik: false, category: 'already_done' };
        return { sistemik: true, category: 'sistemik' };
    }

    function padShortText(text, min = 101) {
        if (text.length >= min) return text;
        return text + ' Hasil pengujian telah didokumentasikan dalam kertas kerja pemeriksaan sesuai prosedur yang ditetapkan.';
    }

    function escapeHtml(s) {
        return String(s == null ? '' : s)
            .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
    }

    // Format sama dengan isian manual di editor SIAP (Quill, diverifikasi
    // 2026-11-30 dari 40 isian): satu <p> per baris, baris kosong = <p><br></p>,
    // tanpa newline mentah, karakter khusus di-escape. Teks satu baris (umumnya
    // PKP LK) tetap jadi satu <p>…</p> seperti sebelumnya.
    function formatHasilHtml(text) {
        const lines = String(text).split(/\r\n|\r|\n/).map(l => l.replace(/\s+$/, ''));
        while (lines.length && !lines[0].trim()) lines.shift();
        while (lines.length && !lines[lines.length - 1].trim()) lines.pop();
        return lines.map(l => l.trim() ? '<p>' + escapeHtml(l) + '</p>' : '<p><br></p>').join('');
    }

    // ============ RUN FILLER ============
    async function runFiller(submissions, auditor, onProgress, dryRun = false, maxConsecutive = 5) {
        const total = submissions.length;
        let success = 0, failed = 0, skippedPerm = 0, uncertain = 0;
        let consecutive = 0, stoppedEarly = false, cancelled = false, lastError = null;
        const errors = [], skippedDetails = [], uncertainList = [], terisi = [];

        for (let i = 0; i < submissions.length; i++) {
            if (state.cancelRequested) {
                cancelled = true;
                onProgress(i, total, '—', `STOPPED: Dihentikan user — ${total - i} prosedur tidak dikirim`, 'stopped');
                break;
            }
            const sub = submissions[i];
            let statusText, statusType;
            try {
                const hasil = padShortText(sub.hasil);
                const payload = {
                    hasilPengujian: formatHasilHtml(hasil),
                    nip: auditor.nip, nama: auditor.nama,
                    peran: auditor.peran, peranLvl: auditor.peranLvl, nip2: false
                };
                if (dryRun) {
                    success++; consecutive = 0; terisi.push(sub);
                    statusText = `DRY-RUN OK (${hasil.length} chars)`;
                    statusType = 'info';
                } else {
                    const result = await apiPost(`/api/subpemeriksaan/prosedur/store/${sub.id}`, payload);
                    if (result.success) {
                        success++; consecutive = 0;
                        terisi.push(sub);
                        statusText = 'OK'; statusType = 'ok';
                    } else {
                        const msg = (result.error && result.error.message) || JSON.stringify(result);
                        const { sistemik, category } = classifyError(msg);
                        if (sistemik) {
                            failed++; consecutive++; lastError = msg;
                            errors.push({ no: sub.no, error: msg });
                            statusText = `GAGAL: ${msg}`; statusType = 'fail';
                        } else {
                            skippedPerm++; consecutive = 0;
                            skippedDetails.push({ no: sub.no, reason: msg, category });
                            statusText = `SKIP (${category}): ${msg}`; statusType = 'skip';
                        }
                    }
                }
            } catch(e) {
                const msg = e.message;
                const { sistemik, category } = classifyError(msg);
                if (/^Timeout/.test(msg)) {
                    // Request sudah terkirim tapi jawaban telat: bisa jadi tersimpan.
                    // Jangan dihitung GAGAL (user bisa isi ulang manual sia-sia);
                    // tetap dihitung beruntun supaya early-stop kalau SIAP down.
                    uncertain++; consecutive++; lastError = msg;
                    uncertainList.push(sub.no);
                    statusText = `TIDAK PASTI: ${msg} — mungkin sudah tersimpan, cek di SIAP`; statusType = 'skip';
                } else if (sistemik) {
                    failed++; consecutive++; lastError = msg;
                    errors.push({ no: sub.no, error: msg });
                    statusText = `ERROR: ${msg}`; statusType = 'fail';
                } else {
                    skippedPerm++; consecutive = 0;
                    skippedDetails.push({ no: sub.no, reason: msg, category });
                    statusText = `SKIP (${category}): ${msg}`; statusType = 'skip';
                }
            }
            onProgress(i + 1, total, sub.no, statusText, statusType);
            if (!dryRun && (i + 1) % 10 === 0) await new Promise(r => setTimeout(r, 1000));
            if (consecutive >= maxConsecutive) {
                stoppedEarly = true;
                const stopMsg = `Dihentikan otomatis setelah ${maxConsecutive} error sistemik berturut-turut. Error terakhir: ${lastError}`;
                onProgress(i + 1, total, '—', `STOPPED: ${stopMsg}`, 'stopped');
                break;
            }
        }
        return { success, failed, skippedPerm, skippedDetails, errors, total, stoppedEarly, cancelled, uncertain, uncertainList, lastError, terisi };
    }

    // ============ VALIDASI AT ============
    // Sama dengan tombol "AT" di halaman detail SIAP (komponen validasiProsedur,
    // SIAP 2.11.275): POST prosedur/siapReviu { nip, nama, id: HasilPengujian.Id }.
    // Syaratnya juga ditiru: PIC = akun yang login, peran Anggota Tim, hasil sudah
    // ada, belum divalidasi, bukan dikerjakan orang lain. Karena validasi mengunci
    // isian, isi yang TERSIMPAN di SIAP dibandingkan dulu dengan yang dikirim.
    function teksInti(html) {
        const t = new DOMParser().parseFromString(String(html || ''), 'text/html').body.textContent || '';
        return t.toLowerCase().replace(/[^\p{L}\p{N}]+/gu, '');
    }

    function cekSiapValidasi(pic, sub, nip) {
        if (!pic) return 'NIP ini tidak ada di daftar PIC';
        const hp = pic.HasilPengujian;
        const ps = state.peranSub;
        if (ps && ps.NIP) {
            if (String(ps.NIP).trim() !== nip) return 'NIP di form bukan akun yang sedang login';
        } else if (!pic.IsMyNip) return 'tidak bisa memastikan NIP ini akun yang sedang login';
        const peran = (ps && ps.Peran) || pic.Peran || (state.picPeran && state.picPeran.peran) || '';
        if (String(peran).trim() !== 'Anggota Tim') return `peran bukan Anggota Tim (${peran || 'tidak diketahui'})`;
        if (!pic.IsPic) return 'bukan PIC';
        if (!hp || !hp.Id || !hp.HasilSusun) return 'hasil belum terbaca di SIAP';
        if (pic.ImpersonateNIP) return 'hasil dikerjakan oleh orang lain';
        if (hp.IsApprovedByKT || hp.IsApprovedByKST) return 'sudah divalidasi KST/KT';
        if (hp.IsSiapReview) return 'SUDAH';
        if (teksInti(hp.HasilSusun) !== teksInti(formatHasilHtml(padShortText(sub.hasil)))) return 'isi di SIAP beda dari yang dikirim';
        return '';
    }

    async function ambilDetail(id) {
        let err;
        for (let i = 0; i < 3; i++) {
            if (state.cancelRequested) break;
            try { return await apiGet(`/api/subpemeriksaan/prosedur/detail/${id}`); }
            catch (e) { err = e; await new Promise(r => setTimeout(r, 1000)); }
        }
        throw err || new Error('dihentikan');
    }

    async function runValidasiAT(items, nip, onProgress) {
        const out = { total: items.length, ok: 0, sudah: 0, lewat: [], gagal: [], berhenti: false, batal: false, okIds: [] };
        let beruntun = 0;
        for (let i = 0; i < items.length; i++) {
            if (state.cancelRequested) { out.batal = true; break; }
            const sub = items[i];
            let teks, tipe;
            try {
                const d = await ambilDetail(sub.id);
                const pics = (d && d.data && d.data.Pic) || [];
                const pic = pics.find(p => String(p.NIP || '').trim() === nip);
                const alasan = sub.textDiff || sub.ragu ? 'teks di Excel & SIAP tidak sama persis, cek dulu' : cekSiapValidasi(pic, sub, nip);
                if (alasan === 'SUDAH') { out.sudah++; beruntun = 0; out.okIds.push(sub.id); teks = 'sudah divalidasi sebelumnya'; tipe = 'skip'; }
                else if (alasan) { out.lewat.push({ no: sub.no, reason: alasan }); teks = 'TIDAK DIVALIDASI: ' + alasan; tipe = 'skip'; }
                else if (state.cancelRequested) { out.batal = true; break; }
                else {
                    const r = await apiPost('/api/subpemeriksaan/prosedur/siapReviu', { nip: pic.NIP, nama: pic.Nama, id: pic.HasilPengujian.Id });
                    if (r && (r.success === false || r.error)) throw new Error((r.error && r.error.message) || r.message || 'ditolak SIAP');
                    out.ok++; beruntun = 0; out.okIds.push(sub.id); teks = 'VALIDASI AT OK'; tipe = 'ok';
                }
            } catch (e) {
                if (state.cancelRequested && e.message === 'dihentikan') { out.batal = true; break; }
                beruntun++;
                out.gagal.push({ no: sub.no, id: sub.id, error: e.message });
                teks = /^Timeout/.test(e.message) ? `VALIDASI TIDAK PASTI: ${e.message}` : `VALIDASI GAGAL: ${e.message}`; tipe = 'fail';
            }
            onProgress(i + 1, items.length, sub.no, teks, tipe);
            if (beruntun >= 3) { out.berhenti = true; break; }
        }
        return out;
    }

    // ============ UI VIEWS ============
    function renderStep1() {
        bodyEl.innerHTML = `
            <div class="${STYLE_PREFIX}-step">Step 1 — Setup</div>
            <div class="${STYLE_PREFIX}-banner ${STYLE_PREFIX}-banner-info" style="margin-bottom:14px;">
                <strong>Sub-pemeriksaan ID:</strong> <code style="font-size:11px;">${state.subId}</code>
            </div>
            <div class="${STYLE_PREFIX}-section">
                <label class="${STYLE_PREFIX}-label">File Excel PKP (.xlsx)</label>
                <input type="file" id="${STYLE_PREFIX}-file" class="${STYLE_PREFIX}-input" accept=".xlsx,.xls">
                <p class="${STYLE_PREFIX}-hint" id="${STYLE_PREFIX}-file-hint">Kolom A = nomor prosedur, G = hasil</p>
            </div>
            <div class="${STYLE_PREFIX}-grid ${STYLE_PREFIX}-section">
                <div>
                    <label class="${STYLE_PREFIX}-label">Nama Sheet</label>
                    <select id="${STYLE_PREFIX}-sheet" class="${STYLE_PREFIX}-select" disabled>
                        <option>Pilih file Excel dulu...</option>
                    </select>
                </div>
                <div>
                    <label class="${STYLE_PREFIX}-label">Jenis PKP</label>
                    <select id="${STYLE_PREFIX}-mode" class="${STYLE_PREFIX}-select">
                        <option value="lk">LK</option>
                        <option value="kinerja">Kinerja</option>
                    </select>
                </div>
            </div>
            <div class="${STYLE_PREFIX}-grid ${STYLE_PREFIX}-section">
                <div>
                    <label class="${STYLE_PREFIX}-label">NIP Auditor</label>
                    <input type="text" id="${STYLE_PREFIX}-nip" class="${STYLE_PREFIX}-input" placeholder="240010157">
                </div>
                <div>
                    <label class="${STYLE_PREFIX}-label">Nama Auditor</label>
                    <input type="text" id="${STYLE_PREFIX}-nama" class="${STYLE_PREFIX}-input" placeholder="BASHID EFFENDI">
                </div>
            </div>
            <div class="${STYLE_PREFIX}-section">
                <label class="${STYLE_PREFIX}-label">Belum punya file PKP?</label>
                <button id="${STYLE_PREFIX}-pkp" class="${STYLE_PREFIX}-btn ${STYLE_PREFIX}-btn-secondary" style="width:100%;">📂 Buka PKP Saya di SIAP</button>
                <p class="${STYLE_PREFIX}-hint" id="${STYLE_PREFIX}-pkp-status" style="margin-top:6px;">Di baris namamu: Lihat File → download</p>
            </div>
            <details>
                <summary style="cursor:pointer;font-size:12px;color:#6366f1;font-weight:600;margin-bottom:10px;">Pengaturan Lanjutan (Format Excel)</summary>
                <div class="${STYLE_PREFIX}-grid-4">
                    <div><label class="${STYLE_PREFIX}-label">Header Row</label><input id="${STYLE_PREFIX}-header-row" type="number" class="${STYLE_PREFIX}-input" value="16"></div>
                    <div><label class="${STYLE_PREFIX}-label">Data Start</label><input id="${STYLE_PREFIX}-data-row" type="number" class="${STYLE_PREFIX}-input" value="19"></div>
                    <div><label class="${STYLE_PREFIX}-label">Col No</label><input id="${STYLE_PREFIX}-no-col" type="number" class="${STYLE_PREFIX}-input" value="1"></div>
                    <div><label class="${STYLE_PREFIX}-label">Col Hasil</label><input id="${STYLE_PREFIX}-hasil-col" type="number" class="${STYLE_PREFIX}-input" value="7"></div>
                </div>
            </details>
            <div class="${STYLE_PREFIX}-section" style="background:#f8fafc;border:1px solid #e2e8f0;border-radius:10px;padding:12px;">
                <p style="font-size:11px;font-weight:600;color:#475569;margin:0 0 8px 0;text-transform:uppercase;letter-spacing:.5px;">Opsi Replace</p>
                <label style="display:flex;gap:8px;font-size:12px;color:#334155;cursor:pointer;margin-bottom:6px;align-items:flex-start;">
                    <input type="checkbox" id="${STYLE_PREFIX}-skip-validated" checked style="margin-top:2px;">
                    <span><strong>Skip prosedur yang sudah divalidasi</strong> (AT/KST/KT) — disarankan ON</span>
                </label>
                <label style="display:flex;gap:8px;font-size:12px;color:#334155;cursor:pointer;align-items:flex-start;">
                    <input type="checkbox" id="${STYLE_PREFIX}-skip-filled" style="margin-top:2px;">
                    <span><strong>Skip prosedur yang sudah terisi</strong> — pertahankan isi sebelumnya, jangan overwrite</span>
                </label>
            </div>
            <div class="${STYLE_PREFIX}-section" style="background:#f8fafc;border:1px solid #e2e8f0;border-radius:10px;padding:12px;">
                <p style="font-size:11px;font-weight:600;color:#475569;margin:0 0 8px 0;text-transform:uppercase;letter-spacing:.5px;">Validasi</p>
                <label style="display:flex;gap:8px;font-size:12px;color:#334155;cursor:pointer;align-items:flex-start;">
                    <input type="checkbox" id="${STYLE_PREFIX}-validasi-at" style="margin-top:2px;">
                    <span><strong>Langsung validasi AT</strong> setelah terisi — hasil akan terkunci untuk direviu KST/KT</span>
                </label>
            </div>
            <div class="${STYLE_PREFIX}-section" style="display:flex;gap:10px;justify-content:flex-end;margin-top:14px;margin-bottom:0;">
                <label style="display:flex;align-items:center;gap:6px;font-size:12px;color:#475569;">
                    <input type="checkbox" id="${STYLE_PREFIX}-dryrun"> Dry-run (simulasi)
                </label>
                <button id="${STYLE_PREFIX}-start" class="${STYLE_PREFIX}-btn">Mulai Proses</button>
            </div>
        `;

        const fileInput = bodyEl.querySelector('#' + STYLE_PREFIX + '-file');
        const sheetSelect = bodyEl.querySelector('#' + STYLE_PREFIX + '-sheet');
        const modeSelect = bodyEl.querySelector('#' + STYLE_PREFIX + '-mode');
        const noColInput = bodyEl.querySelector('#' + STYLE_PREFIX + '-no-col');
        const hasilColInput = bodyEl.querySelector('#' + STYLE_PREFIX + '-hasil-col');
        const fileHint = bodyEl.querySelector('#' + STYLE_PREFIX + '-file-hint');
        const colLetter = n => { const v = parseInt(n) || 1; return v >= 1 && v <= 26 ? String.fromCharCode(64 + v) : '#' + v; };
        const updateHint = () => {
            const k = modeSelect.value === 'kinerja';
            const no = colLetter(noColInput.value), ha = colLetter(hasilColInput.value);
            fileHint.textContent = k
                ? `Kolom ${no} = KKP No. (boleh kosong), A = nomor langkah, ${ha} = hasil`
                : `Kolom ${no} = nomor prosedur, ${ha} = hasil`;
        };
        // Ganti Col No hanya kalau masih default jenis lain (1↔5); angka custom dibiarkan.
        const applyMode = () => {
            const k = modeSelect.value === 'kinerja';
            const cur = parseInt(noColInput.value);
            if (!cur || cur === (k ? 1 : 5)) noColInput.value = k ? 5 : 1;
            updateHint();
        };
        // Pilihan manual user diingat lintas "Mulai Lagi"; kalau belum pernah
        // milih, deteksi dari halaman: exam Kinerja punya tab "Kriteria & Prosedur".
        const isKinerjaPage = [...document.querySelectorAll('a')]
            .some(a => a.textContent.trim() === 'Kriteria & Prosedur');
        modeSelect.value = state.modeUser || (isKinerjaPage ? 'kinerja' : 'lk');
        modeSelect.addEventListener('change', () => { state.modeUser = modeSelect.value; applyMode(); });
        noColInput.addEventListener('input', updateHint);
        hasilColInput.addEventListener('input', updateHint);
        applyMode();

        fileInput.addEventListener('change', async () => {
            if (!fileInput.files.length) return;
            sheetSelect.textContent = '';
            try {
                const names = await getSheetNames(fileInput.files[0]);
                // Lewat DOM (bukan innerHTML): nama sheet = data dari file orang lain.
                for (const n of names) {
                    const opt = document.createElement('option');
                    opt.value = n; opt.textContent = n;
                    sheetSelect.appendChild(opt);
                }
                sheetSelect.disabled = false;
            } catch(e) {
                const opt = document.createElement('option');
                opt.textContent = 'Error: ' + e.message;
                sheetSelect.appendChild(opt);
            }
        });

        const pkpBtn = bodyEl.querySelector('#' + STYLE_PREFIX + '-pkp');
        const pkpStatus = bodyEl.querySelector('#' + STYLE_PREFIX + '-pkp-status');
        pkpBtn.addEventListener('click', async () => {
            // Buka tab kosong SINKRON dalam gesture klik biar nggak ke-block popup,
            // baru di-redirect setelah container PKP ketemu.
            const win = window.open('about:blank', '_blank');
            const origText = pkpBtn.textContent;
            pkpBtn.disabled = true;
            try {
                const res = await openMyPkp((m) => { pkpStatus.textContent = m; }, win);
                pkpStatus.textContent = res.direct
                    ? '✓ Daftar file PKP kebuka di tab baru — di baris namamu klik "Lihat File", lalu download dari viewer-nya.'
                    : '✓ Halaman Dokumen kebuka — buka "Program Kerja Perseorangan" → Detail → di baris namamu klik "Lihat File" → download dari viewer.';
            } catch(e) {
                if (win && !win.closed) win.close();
                pkpStatus.textContent = '✗ Gagal: ' + e.message;
            } finally {
                pkpBtn.disabled = false;
                pkpBtn.textContent = origText;
            }
        });

        bodyEl.querySelector('#' + STYLE_PREFIX + '-start').addEventListener('click', async () => {
            if (state.running) return;
            if (!fileInput.files.length) return alert('Upload file Excel dulu!');
            const sheet = sheetSelect.value;
            const nip = bodyEl.querySelector('#' + STYLE_PREFIX + '-nip').value.trim();
            const nama = bodyEl.querySelector('#' + STYLE_PREFIX + '-nama').value.trim();
            if (!nip || !nama) return alert('NIP dan Nama wajib diisi!');
            const dryRun = bodyEl.querySelector('#' + STYLE_PREFIX + '-dryrun').checked;
            const validasiAT = bodyEl.querySelector('#' + STYLE_PREFIX + '-validasi-at').checked;
            if (validasiAT && !dryRun && !confirm('Semua hasil yang berhasil terisi akan langsung divalidasi AT.\n\nSetelah divalidasi, hasil terkunci dan tidak bisa diubah sendiri. Pastikan isi Excel sudah final.\n\nLanjutkan?')) return;
            state.validasiAT = validasiAT;
            state.skipFilled = bodyEl.querySelector('#' + STYLE_PREFIX + '-skip-filled').checked;
            state.skipValidated = bodyEl.querySelector('#' + STYLE_PREFIX + '-skip-validated').checked;
            state.excelConfig.headerRow = parseInt(bodyEl.querySelector('#' + STYLE_PREFIX + '-header-row').value) || 16;
            state.excelConfig.dataStartRow = parseInt(bodyEl.querySelector('#' + STYLE_PREFIX + '-data-row').value) || 19;
            state.excelConfig.noCol = parseInt(bodyEl.querySelector('#' + STYLE_PREFIX + '-no-col').value) || 1;
            state.excelConfig.hasilCol = parseInt(bodyEl.querySelector('#' + STYLE_PREFIX + '-hasil-col').value) || 7;
            state.mode = modeSelect.value === 'kinerja' ? 'kinerja' : 'lk';
            state.sheetName = sheet;
            state.auditor = { nip, nama, peran: 'Anggota Tim', peranLvl: '6' };
            try {
                await runFlow(fileInput.files[0], dryRun);
            } catch(e) {
                bodyEl.innerHTML = `<div class="${STYLE_PREFIX}-banner ${STYLE_PREFIX}-banner-err">${escapeHtml(e && e.message)}</div>
                    <button class="${STYLE_PREFIX}-btn ${STYLE_PREFIX}-btn-secondary" style="margin-top:14px;" onclick="window.__siapFiller.reset()">Mulai Lagi</button>`;
            } finally {
                state.running = false;
            }
        });
    }

    function renderProgress() {
        bodyEl.innerHTML = `
            <div class="${STYLE_PREFIX}-step">Step 2 — Submit Progress</div>
            <div id="${STYLE_PREFIX}-status-banner"></div>
            <div class="${STYLE_PREFIX}-section">
                <div style="display:flex;justify-content:space-between;font-size:13px;color:#475569;margin-bottom:6px;">
                    <span id="${STYLE_PREFIX}-progress-text">0 / 0</span>
                    <span id="${STYLE_PREFIX}-progress-pct" style="font-weight:700;color:#6366f1;">0%</span>
                </div>
                <div class="${STYLE_PREFIX}-progress-bar"><div class="${STYLE_PREFIX}-progress-fill" id="${STYLE_PREFIX}-progress-fill"></div></div>
            </div>
            <div class="${STYLE_PREFIX}-log" id="${STYLE_PREFIX}-log"></div>
            <div id="${STYLE_PREFIX}-summary" style="margin-top:14px;"></div>
        `;
    }

    function appendLog(text, type = 'info') {
        const logEl = bodyEl.querySelector('#' + STYLE_PREFIX + '-log');
        if (!logEl) return;
        const p = document.createElement('div');
        p.className = STYLE_PREFIX + '-log-' + type;
        p.textContent = text;
        logEl.appendChild(p);
        logEl.scrollTop = logEl.scrollHeight;
    }

    function setStatusBanner(html, level = 'info') {
        const el = bodyEl.querySelector('#' + STYLE_PREFIX + '-status-banner');
        if (el) el.innerHTML = `<div class="${STYLE_PREFIX}-banner ${STYLE_PREFIX}-banner-${level}" style="margin-bottom:14px;">${html}</div>`;
    }

    function renderRetry() {
        const el = bodyEl.querySelector('#' + STYLE_PREFIX + '-summary');
        if (el) el.innerHTML = `<button class="${STYLE_PREFIX}-btn ${STYLE_PREFIX}-btn-secondary" style="width:100%;" onclick="window.__siapFiller.reset()">Mulai Lagi</button>`;
    }

    // ============ FULL FLOW ============
    async function runFlow(excelFile, dryRun) {
        renderProgress();
        state.running = true;
        state.cancelRequested = false;

        // Halaman harus masih di sub-pemeriksaan yang sama dgn overlay ini.
        const curId = extractSubId();
        if (!curId || String(curId).toUpperCase() !== String(state.subId).toUpperCase()) {
            throw new Error('Halaman SIAP sudah pindah ke pemeriksaan lain. Tutup overlay ini, lalu klik bookmarklet lagi di halaman Prosedur pemeriksaan yang dituju.');
        }

        // 1. Capture token + userId
        setStatusBanner('Capture token autentikasi dari live page...', 'info');
        appendLog('▶ Capture token dari page (tab akan switch sebentar — normal)', 'info');
        const cap = await captureLiveTokenAndUserId();
        state.token = cap.token;
        state.userId = cap.userId;
        try {
            const payload = JSON.parse(atob(state.token.split('.')[1].replace(/-/g,'+').replace(/_/g,'/')));
            const minLeft = Math.round((payload.exp - Math.floor(Date.now()/1000)) / 60);
            appendLog(`  Token valid ~${minLeft} menit lagi`, 'info');
        } catch(e) {}

        // 2. Parse Excel
        const isKinerja = state.mode === 'kinerja';
        setStatusBanner('Parse Excel...', 'info');
        appendLog('▶ Parse Excel sheet "' + state.sheetName + '" (PKP ' + (isKinerja ? 'Kinerja' : 'LK') + ')', 'info');
        state.excelData = await parseExcel(excelFile, state.sheetName, state.excelConfig, state.mode);
        appendLog(`  ${state.excelData.length} row data ter-parse`, 'info');
        if (!state.excelData.length) {
            const msg = state.excelData.hint === 'kinerja'
                ? 'File ini format PKP Kinerja, sedangkan Jenis PKP = LK. Klik Mulai Lagi, lalu pilih Jenis PKP: Kinerja (dan pastikan file-nya memang untuk pemeriksaan ini).'
                : state.excelData.hint === 'lk'
                ? 'File ini format PKP LK, sedangkan Jenis PKP = Kinerja. Klik Mulai Lagi, lalu pilih Jenis PKP: LK (dan pastikan file-nya memang untuk pemeriksaan ini).'
                : 'Tidak ada baris berisi hasil. Klik Mulai Lagi, lalu cek sheet, Jenis PKP, dan kolom Hasil.';
            appendLog('  ⚠ ' + msg, 'stopped');
            setStatusBanner(msg, 'err');
            renderRetry();
            state.running = false;
            return;
        }

        // 3. Fetch prosedur list
        setStatusBanner('Fetch prosedur list dari SIAP...', 'info');
        appendLog('▶ Fetch prosedur list dari API', 'info');
        const pdata = await apiGet(`/api/subpemeriksaan/prosedur/bundle/data/${state.subId}`);
        if (!pdata.success || !pdata.data) throw new Error('Fetch prosedur gagal: ' + JSON.stringify(pdata.error || pdata));
        state.prosedurList = pdata.data.sort((a, b) => a.NoUrut - b.NoUrut).map(d => ({
            no: d.Kode, id: d.Id, nama: d.Nama || '',
            parent: d.ParentProsedurId || null, akun: d.PemeriksaanAkunId || null
        }));
        appendLog(`  ${state.prosedurList.length} prosedur ter-load`, 'info');

        // 4. Detect auditor if not set or to verify
        // (auditor sudah dari form — skip auto-detect)

        // 5. Pre-filter PIC + apply skip flags
        let filteredList = state.prosedurList;
        setStatusBanner('Fetch PIC list + filter prosedur...', 'info');
        appendLog('▶ Fetch ProjectId + PIC states buat pre-filter', 'info');
        const allowedIds = new Set();   // id prosedur/kriteria (huruf besar) yang boleh diisi
        try {
            const projectId = await fetchProjectId(state.subId);
            state.picStates = await fetchUserPicStates(state.subId, projectId, state.auditor.nip);
            let skippedValidated = 0, skippedFilled = 0;
            for (const [pid, st] of state.picStates) {
                if (state.skipValidated && st.is_approved) { skippedValidated++; continue; }
                if (state.skipFilled && st.has_hasil) { skippedFilled++; continue; }
                allowedIds.add(pid);
            }
            filteredList = state.prosedurList.filter(p => allowedIds.has(p.id.toUpperCase()));
            state.prefilterStats = {
                pic_count: state.picStates.size,
                filtered_to: filteredList.length,
                skipped_validated: skippedValidated,
                skipped_filled: skippedFilled
            };
            const extras = [];
            if (skippedValidated > 0) extras.push(`${skippedValidated} sudah divalidasi`);
            if (skippedFilled > 0) extras.push(`${skippedFilled} sudah terisi`);
            appendLog(`  ${state.picStates.size} PIC, ${filteredList.length} akan diproses${extras.length ? ` (skip: ${extras.join(', ')})` : ''}`, 'ok');
        } catch(e) {
            // Dulu jatuh ke "submit semua" → opsi skip divalidasi/terisi ikut
            // terabaikan & isian bisa tertimpa. Sekarang berhenti, tanpa kirim.
            throw new Error('Gagal ambil status PIC dari SIAP (' + e.message + '). Tidak ada yang dikirim — klik Mulai Lagi untuk coba lagi.');
        }
        if (!state.picStates.size) {
            const msg = `NIP ${state.auditor.nip} tidak terdaftar sebagai PIC di pemeriksaan ini. Tidak ada yang dikirim — cek NIP, lalu Mulai Lagi.`;
            appendLog('  ⚠ ' + msg, 'stopped');
            setStatusBanner(escapeHtml(msg), 'err');
            renderRetry();
            state.running = false;
            return;
        }
        // Kriteria yang boleh diisi (hanya dipakai bila Excel berisi hasil level kriteria).
        const Uc = x => String(x || '').toUpperCase();
        const kritRowsN = isKinerja ? state.excelData.filter(d => d.krit).length : 0;
        const allowedKritIds = kritRowsN
            ? [...new Set(state.prosedurList.map(p => p.parent).filter(Boolean))].filter(id => allowedIds.has(Uc(id)))
            : [];
        if (!filteredList.length && !allowedKritIds.length) {
            const msg = 'Semua prosedur PIC kamu di-skip (sudah divalidasi/terisi sesuai opsi). Tidak ada yang dikirim.';
            appendLog('  ' + msg, 'stopped');
            setStatusBanner(msg, 'warn');
            renderRetry();
            state.running = false;
            return;
        }

        // Peran asli dari data PIC SIAP — hanya mode Kinerja (format diverifikasi
        // live di exam Kinerja) & hanya kalau peran + level dua-duanya ada.
        // Mode LK tetap persis v1.2.3: Anggota Tim / 6.
        if (isKinerja && state.picPeran && state.picPeran.peran && state.picPeran.peranLvl) {
            const beda = state.picPeran.peran !== state.auditor.peran || state.picPeran.peranLvl !== state.auditor.peranLvl;
            state.auditor.peran = state.picPeran.peran;
            state.auditor.peranLvl = state.picPeran.peranLvl;
            appendLog(`  Peran: ${state.auditor.peran} (lvl ${state.auditor.peranLvl}) — dari data PIC${beda ? ' (beda dari default Anggota Tim/6)' : ''}`, beda ? 'skip' : 'info');
        }

        // 6. Match Excel ↔ prosedur
        let matchResult;
        if (isKinerja) {
            const kritN = kritRowsN;
            const noKkpN = state.excelData.filter(d => d.noKkp && !d.krit && !normKkp(d.no)).length;
            const kkpN = state.excelData.length - noKkpN - kritN;
            const perluKriteria = kkpN > 0 || kritN > 0;
            if (kkpN || (kritN && !noKkpN)) {
                setStatusBanner('Kinerja: ambil kode KKP dari SIAP...', 'info');
                appendLog('▶ Kinerja: rekonstruksi kode KKP (Pertanyaan-Kriteria) dari SIAP', 'info');
            } else {
                setStatusBanner('Kinerja: ambil kode pertanyaan dari SIAP...', 'info');
                appendLog(`▶ Kinerja: kolom KKP No. di Excel kosong (format bawaan SIAP) — ${noKkpN} baris dicocokkan lewat pertanyaan + nomor + teks langkah`, 'info');
            }
            if (kritN) appendLog(`  ${kritN} baris hasil level kriteria (K1, K2, …) ikut diisi`, 'info');
            const ks = await attachKinerjaKeys(filteredList, m => setStatusBanner('Kinerja: ' + m, 'info'), state.prosedurList, { skipKriteria: !perluKriteria, kritIds: allowedKritIds });
            if (perluKriteria) {
                appendLog(`  ${ks.kriteriaOk}/${ks.kriteria} kriteria, ${ks.prosedurOk}/${filteredList.length} prosedur dapat kode KKP`,
                    ks.prosedurOk === filteredList.length ? 'ok' : 'skip');
                if (ks.recovered) appendLog(`  ↻ ${ks.recovered} kriteria sempat lambat, berhasil diambil ulang`, 'ok');
                if (ks.errCount) appendLog(`  ⚠ ${ks.errCount} kriteria tetap gagal diambil setelah 2× ulang: ${ks.firstErr} — langkahnya dilewati. Jalankan lagi nanti dengan centang "Skip prosedur yang sudah terisi" supaya yang sudah masuk tidak dikirim ulang`, 'skip');
            }
            if (noKkpN) {
                appendLog(`  ${ks.pertOk}/${ks.total} prosedur SIAP dapat kode pertanyaan${ks.akunOk ? '' : ' (daftar pertanyaan gagal diambil — hanya teks yang unik di seluruh pemeriksaan yang dipasang)'}`, ks.akunOk ? 'ok' : 'skip');
                const noPert = state.excelData.filter(d => d.noKkp && !d.pert).length;
                if (noPert) appendLog(`  ${noPert} baris Excel tanpa judul pertanyaan sesudahnya — hanya dipasang bila teksnya unik di seluruh pemeriksaan`, 'skip');
            }
            matchResult = matchKinerja(filteredList, state.excelData, state.prosedurList);
            if (kritN) {
                const boleh = new Set(allowedKritIds.map(Uc));
                const targets = (ks.kritList || []).filter(k => boleh.has(Uc(k.id)));
                const mk = matchKriteria(targets, state.excelData.filter(d => d.krit), ks.kritList || []);
                appendLog(`  Kriteria: ${mk.submissions.length}/${kritN} baris hasil kriteria cocok`, mk.submissions.length === kritN ? 'ok' : 'skip');
                matchResult = { submissions: matchResult.submissions.concat(mk.submissions), skipped: matchResult.skipped.concat(mk.skipped) };
            }
            if (state.excelData.pertHasil) {
                appendLog(`  ${state.excelData.pertHasil} simpulan pertanyaan di Excel tidak diisi otomatis (belum didukung) — isi manual di tab Pertanyaan`, 'skip');
            }
            if (kkpN) {
                const webEx = [...new Set(filteredList.map(p => p.kkp).filter(Boolean))].slice(0, 3).join(', ');
                const xlEx = [...new Set(state.excelData.map(d => normKkp(d.no)).filter(Boolean))].slice(0, 3).join(', ');
                appendLog(`  Contoh KKP — SIAP: ${webEx || '-'} | Excel: ${xlEx || '-'}`, 'info');
            } else {
                const webEx = [...new Set(filteredList.map(p => p.pert).filter(Boolean))].slice(0, 3).join(', ');
                const xlEx = [...new Set(state.excelData.map(d => d.pert).filter(Boolean))].slice(0, 3).join(', ');
                appendLog(`  Contoh pertanyaan — SIAP: ${webEx || '-'} | Excel: ${xlEx || '-'}`, 'info');
            }
        } else {
            matchResult = matchProsedur(filteredList, state.excelData);
        }
        state.submissions = matchResult.submissions;
        state.skipped = matchResult.skipped;
        const nKrit = state.submissions.filter(s => s.krit).length;
        appendLog(`▶ Match: ${state.submissions.length} submission siap${nKrit ? ` (${state.submissions.length - nKrit} langkah, ${nKrit} kriteria)` : ''}, ${state.skipped.length} skipped`, 'info');
        if (isKinerja) {
            state.skipped.slice(0, 5).forEach(s => appendLog(`  skip ${s.no}: ${s.reason}`, 'skip'));
            const diff = state.submissions.filter(s => s.textDiff);
            if (diff.length) {
                appendLog(`  ⚠ ${diff.length} pasangan teks langkahnya sedikit beda antara Excel & SIAP — cek: ${diff.slice(0, 5).map(s => s.no).join(', ')}${diff.length > 5 ? ', …' : ''}`, 'skip');
            }
        }

        if (!state.submissions.length) {
            setStatusBanner('Tidak ada submission valid. Cek Jenis PKP, format Excel & nomor prosedur.', 'err');
            renderRetry();
            state.running = false;
            return;
        }

        // 7. Submit loop (runFiller juga cek state.cancelRequested tiap iterasi)
        setStatusBanner(`${dryRun ? 'DRY-RUN' : 'SUBMIT'} ${state.submissions.length} prosedur...`, 'info');
        const summary = await runFiller(state.submissions, state.auditor, (cur, total, no, status, type) => {
            const pct = Math.round((cur / total) * 100);
            bodyEl.querySelector('#' + STYLE_PREFIX + '-progress-text').textContent = `${cur} / ${total}`;
            bodyEl.querySelector('#' + STYLE_PREFIX + '-progress-pct').textContent = pct + '%';
            bodyEl.querySelector('#' + STYLE_PREFIX + '-progress-fill').style.width = pct + '%';
            appendLog(`[${cur}/${total}] ${no} — ${status}`, type);
        }, dryRun);

        // 8. Validasi AT (opsional) — hanya yang berhasil terisi di proses ini
        if (state.validasiAT) await langkahValidasi(summary, dryRun);

        state.running = false;
        renderSummary(summary);
    }

    async function langkahValidasi(summary, dryRun) {
        const items = summary.terisi;
        if (dryRun) {
            const n = items.filter(s => !s.textDiff && !s.ragu).length;
            appendLog(`▶ Validasi AT (simulasi): ${n} dari ${items.length} akan divalidasi${n < items.length ? `, ${items.length - n} perlu dicek manual karena teksnya tidak sama persis` : ''}`, 'info');
            return;
        }
        if (summary.cancelled || summary.stoppedEarly) {
            appendLog('▶ Validasi AT tidak dijalankan karena pengisian berhenti di tengah', 'stopped');
            summary.validasi = { total: items.length, ok: 0, sudah: 0, lewat: [], gagal: [], tercatat: null, tidakJalan: true };
            return;
        }
        if (!items.length) return;
        appendLog(`▶ Validasi AT: ${items.length} hasil`, 'info');
        setStatusBanner(`Validasi AT ${items.length} hasil...`, 'info');
        const v = await runValidasiAT(items, String(state.auditor.nip).trim(), (cur, total, no, status, type) => {
            const pct = Math.round((cur / total) * 100);
            bodyEl.querySelector('#' + STYLE_PREFIX + '-progress-text').textContent = `Validasi AT ${cur} / ${total}`;
            bodyEl.querySelector('#' + STYLE_PREFIX + '-progress-pct').textContent = pct + '%';
            bodyEl.querySelector('#' + STYLE_PREFIX + '-progress-fill').style.width = pct + '%';
            appendLog(`[${cur}/${total}] ${no} — ${status}`, type);
        });
        if (v.berhenti) appendLog('  Validasi AT dihentikan setelah 3 gagal berturut-turut. Isian tetap tersimpan', 'stopped');
        if (v.batal) appendLog('  Validasi AT dihentikan user. Isian tetap tersimpan', 'stopped');
        // Bukti akhir dari SIAP, bukan sekadar jawaban POST.
        v.tercatat = null;
        try {
            const st = await fetchUserPicStates(state.subId, await fetchProjectId(state.subId), state.auditor.nip);
            v.tercatat = items.filter(s => { const x = st.get(String(s.id).toUpperCase()); return x && x.at; }).length;
            appendLog(`▶ Tercatat tervalidasi AT di SIAP: ${v.tercatat}/${items.length}`, v.tercatat === items.length ? 'ok' : 'skip');
        } catch (e) {
            appendLog(`  Status akhir validasi gagal dibaca (${e.message}) — cek di SIAP`, 'skip');
        }
        summary.validasi = v;
    }

    function renderSummary(s) {
        let bannerLevel = 'ok', bannerText = '✓ Selesai!';
        if (s.cancelled) { bannerLevel = 'warn'; bannerText = '⏹ Dihentikan user — sisa prosedur tidak dikirim'; }
        else if (s.stoppedEarly) { bannerLevel = 'err'; bannerText = '✗ Dihentikan otomatis'; }
        else if (s.failed > 0 && s.success === 0) { bannerLevel = 'err'; bannerText = '✗ Gagal'; }
        else if (s.failed > 0 || s.uncertain > 0) { bannerLevel = 'warn'; bannerText = '⚠ Selesai dengan error'; }

        let extra = '';
        if (s.stoppedEarly) extra += `<br><span style="font-size:11px;">Error terakhir: ${escapeHtml(s.lastError)}</span>`;
        if (s.uncertain > 0) extra += `<br><span style="font-size:11px;">${s.uncertain} prosedur timeout — mungkin sudah tersimpan, cek di SIAP: ${escapeHtml(s.uncertainList.slice(0, 5).join(', '))}${s.uncertain > 5 ? ', …' : ''}</span>`;
        if (s.validasi) {
            const v = s.validasi, n = v.tercatat == null ? v.ok + v.sudah : v.tercatat;
            if (n < v.total && bannerLevel === 'ok') { bannerLevel = 'warn'; bannerText = '⚠ Terisi, tetapi belum semua tervalidasi AT'; }
            extra += `<br><span style="font-size:11px;">Validasi AT: ${n} dari ${v.total} hasil${n < v.total ? '. Sisanya validasi manual di SIAP (alasan di log)' : ''}</span>`;
        }
        setStatusBanner(bannerText + extra, bannerLevel);

        const sumEl = bodyEl.querySelector('#' + STYLE_PREFIX + '-summary');
        sumEl.innerHTML = `
            <div class="${STYLE_PREFIX}-grid-4" style="margin-bottom:12px;">
                <div class="${STYLE_PREFIX}-stat-card" style="background:#d1fae5;color:#065f46;">
                    <div class="${STYLE_PREFIX}-stat-num">${s.success}</div>
                    <div class="${STYLE_PREFIX}-stat-label">Berhasil</div>
                </div>
                <div class="${STYLE_PREFIX}-stat-card" style="background:#fee2e2;color:#991b1b;">
                    <div class="${STYLE_PREFIX}-stat-num">${s.failed}</div>
                    <div class="${STYLE_PREFIX}-stat-label">Gagal</div>
                </div>
                <div class="${STYLE_PREFIX}-stat-card" style="background:#fef3c7;color:#92400e;">
                    <div class="${STYLE_PREFIX}-stat-num">${s.skippedPerm}</div>
                    <div class="${STYLE_PREFIX}-stat-label">Skip Izin</div>
                </div>
                <div class="${STYLE_PREFIX}-stat-card" style="background:#f1f5f9;color:#475569;">
                    <div class="${STYLE_PREFIX}-stat-num">${state.skipped.length}</div>
                    <div class="${STYLE_PREFIX}-stat-label">No-Match</div>
                </div>
            </div>
            <div style="text-align:center;font-size:11px;color:#94a3b8;margin-bottom:12px;">
                Auditor: <strong>${escapeHtml(state.auditor.nama)}</strong> (${escapeHtml(state.auditor.nip)})
                ${state.prefilterStats ? `<br>Pre-filter: <span style="color:#059669;font-weight:600;">${state.prefilterStats.pic_count} PIC → ${state.prefilterStats.filtered_to} diproses</span>${state.prefilterStats.skipped_validated > 0 ? ` (skip ${state.prefilterStats.skipped_validated} validated)` : ''}${state.prefilterStats.skipped_filled > 0 ? ` (skip ${state.prefilterStats.skipped_filled} filled)` : ''}` : ''}
            </div>
            <div style="display:flex;gap:8px;">
                <button class="${STYLE_PREFIX}-btn ${STYLE_PREFIX}-btn-secondary" style="flex:1;" onclick="window.__siapFiller.reset()">Mulai Lagi</button>
                <button class="${STYLE_PREFIX}-btn" style="flex:1;" onclick="window.__siapFiller.hide()">Tutup</button>
            </div>
        `;
    }

    // ============ PUBLIC API ============
    window.__siapFiller = {
        show: () => { overlay.style.display = 'block'; },
        hide: () => { overlay.style.display = 'none'; },
        reset: () => {
            state.token = null; state.userId = null; state.auditor = null;
            state.excelData = null; state.prosedurList = null;
            state.picStates = null; state.prefilterStats = null; state.picPeran = null;
            state.submissions = null; state.skipped = []; state.running = false;
            renderStep1();
        },
        destroy: () => {
            overlay.remove();
            styleEl.remove();
            try { delete window.__siapFiller; } catch (e) { window.__siapFiller = undefined; }
        },
        state: state,
        version: VERSION,
        // Fungsi murni buat pengujian (tidak dipakai UI).
        _t: { parseExcel, normKkp, normStep, normPert, matchKinerja, matchKriteria, matchProsedur, attachKinerjaKeys, formatHasilHtml, teksInti, cekSiapValidasi },
    };

    // Initial render
    renderStep1();
    overlay.style.display = 'block';

    console.log('SIAP PKP Filler v' + VERSION + ' loaded');
})();
