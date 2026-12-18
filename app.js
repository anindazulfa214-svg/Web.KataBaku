/* ==========================================================================
   KataBaku Pro - Logika Aplikasi (Kamus Lokal data.js → Otomatis KBBI API)
   Alur pemeriksaan:
   1. Cek seluruh kata/frasa terlebih dahulu di kamus lokal (js/data.js).
   2. Jika ada kata yang tidak ditemukan di data.js, otomatis diverifikasi
      ke KBBI REST API dan menampilkan notifikasi sumber pemeriksaan.
   3. Hasil multi-kalimat ditampilkan 1 kalimat per halaman (Sebelumnya/Berikutnya).
   ========================================================================== */

// --- 1. Konfigurasi Global & Kunci Penyimpanan ---
const DEFAULT_KBBI_API = 'https://kbbi-api.ruell.workers.dev';
const MAX_CACHE_ENTRIES = 350;
const MAX_ANALYSIS_WORDS = 50; // Batas maksimal kata yang dapat ditulis & dianalisis
const WORD_TOKEN_REGEX = /[\p{L}\p{M}]+(?:[’'-][\p{L}\p{M}]+)*/gu;

const RANDOM_WORDS_POOL = [
    'memengaruhi', 'mengonsumsi', 'apotek', 'cendekiawan', 'ekstrem',
    'hierarki', 'kualitas', 'menganalisis', 'mengubah', 'nasihat',
    'persentase', 'praktik', 'risiko', 'sekadar', 'silakan', 'terampil'
];

const STORAGE_KEYS = {
    CACHE_KBBI: 'katabaku_kbbi_cache_v2'
};

// State aplikasi terpusat
const appState = {
    koreksiGabungan: {},
    kataBakuSet: new Set(typeof KATA_BAKU_BAWAAN !== 'undefined' ? KATA_BAKU_BAWAAN : []),

    apiBaseUrl: DEFAULT_KBBI_API,
    apiOnline: true,
    apiRateLimited: false,
    kbbiCache: {},

    // Riwayat hanya disimpan di memori sesi halaman (hilang saat halaman di-refresh)
    historyAnalisis: [],
    historyKamus: [],

    daftarKalimat: [],
    kalimatResults: [],
    indeksKalimatAktif: 0,
    selectedTokenKey: null,
    activeTokenFilter: 'all'
};

// --- 2. Utilitas Umum (Normalisasi, Anti-XSS, Notifikasi) ---

function normalisasi(teks) {
    return String(teks || '')
        .normalize('NFKC')
        .toLocaleLowerCase('id-ID')
        .trim()
        .replace(/\s+/g, ' ');
}

function aman(teks) {
    return String(teks ?? '').replace(/[&<>"']/g, ch => ({
        '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
    })[ch]);
}

function jsAttr(teks) {
    return aman(JSON.stringify(String(teks ?? '')));
}

function escapeRegExp(teks) {
    return teks.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function matchCase(source, target) {
    if (source === source.toLocaleUpperCase('id-ID') && source.length > 1) {
        return target.toLocaleUpperCase('id-ID');
    }
    if (source[0] === source[0].toLocaleUpperCase('id-ID')) {
        return target.charAt(0).toLocaleUpperCase('id-ID') + target.slice(1);
    }
    return target;
}

/** Menampilkan notifikasi toast clean di sudut layar. */
function showToast(pesan, type = 'info') {
    const toast = document.getElementById('toast');
    if (!toast) return;
    toast.classList.remove('toast-success', 'toast-info', 'toast-warn');
    toast.classList.add(`toast-${type}`);
    toast.textContent = pesan;
    toast.classList.add('show');
    clearTimeout(toast._timer);
    toast._timer = setTimeout(() => toast.classList.remove('show'), 3200);
}

/** Menampilkan banner notifikasi sumber pemeriksaan (Kamus Lokal vs KBBI API). */
function showSourceNotice(variant, iconClass, title, description) {
    const el = document.getElementById('checkSourceNotice');
    if (!el) return;
    el.className = `source-notice notice-${variant}`;
    el.innerHTML = `
        <div class="source-notice-icon"><i class="${iconClass}"></i></div>
        <div class="source-notice-body">
            <strong>${aman(title)}</strong>
            <span>${aman(description)}</span>
        </div>
    `;
}

function hideSourceNotice() {
    const el = document.getElementById('checkSourceNotice');
    if (el) {
        el.className = 'source-notice hidden';
        el.innerHTML = '';
    }
}

function animateCounter(elementId, targetValue) {
    const el = document.getElementById(elementId);
    if (!el) return;
    const startValue = parseInt(el.textContent, 10) || 0;
    if (startValue === targetValue) return;

    const duration = 260;
    const startTime = performance.now();

    function step(now) {
        const progress = Math.min((now - startTime) / duration, 1);
        const eased = 1 - Math.pow(1 - progress, 3);
        el.textContent = Math.round(startValue + (targetValue - startValue) * eased);
        if (progress < 1) requestAnimationFrame(step);
    }
    requestAnimationFrame(step);
}

// --- 3. Indeks Kamus Lokal Terkurasi (dari js/data.js) ---

function rebuildDictionaryIndex() {
    const baseCorrections = typeof KOREKSI_BAWAAN !== 'undefined' ? KOREKSI_BAWAAN : {};
    const extraPairs = typeof EXCEL_DATASET_FALLBACK !== 'undefined' ? EXCEL_DATASET_FALLBACK : [];
    const baseBakuSet = typeof KATA_BAKU_BAWAAN !== 'undefined' ? KATA_BAKU_BAWAAN : [];

    appState.koreksiGabungan = {};
    appState.kataBakuSet = new Set(baseBakuSet);

    Object.entries(baseCorrections).forEach(([kunci, val]) => {
        appState.koreksiGabungan[normalisasi(kunci)] = {
            baku: val.baku,
            catatan: val.catatan,
            sumber: 'Kamus Lokal'
        };
        appState.kataBakuSet.add(normalisasi(val.baku));
    });

    extraPairs.forEach(item => {
        const tb = normalisasi(item.tidakBaku);
        const b = String(item.baku || '').trim();
        if (!tb || !b) return;
        if (!appState.koreksiGabungan[tb]) {
            appState.koreksiGabungan[tb] = {
                baku: b,
                catatan: `Bentuk bakunya adalah “${b}”.`,
                sumber: 'Kamus Lokal'
            };
        }
        appState.kataBakuSet.add(normalisasi(b));
    });

    ['orang tua', 'terima kasih', 'siapa pun', 'kerja sama', 'cendera mata'].forEach(f => {
        appState.kataBakuSet.add(f);
    });
}

// --- 4. Klien KBBI REST API & Cache LocalStorage ---

function loadLocalCache() {
    try {
        const raw = localStorage.getItem(STORAGE_KEYS.CACHE_KBBI);
        if (raw) appState.kbbiCache = JSON.parse(raw) || {};
    } catch {
        appState.kbbiCache = {};
    }
}

function saveLocalCache() {
    try {
        const keys = Object.keys(appState.kbbiCache);
        if (keys.length > MAX_CACHE_ENTRIES) {
            keys.slice(0, keys.length - MAX_CACHE_ENTRIES).forEach(k => delete appState.kbbiCache[k]);
        }
        localStorage.setItem(STORAGE_KEYS.CACHE_KBBI, JSON.stringify(appState.kbbiCache));
    } catch { }
}

async function queryKbbiApi(word) {
    const key = normalisasi(word);
    if (!key) return null;

    if (Object.prototype.hasOwnProperty.call(appState.kbbiCache, key)) {
        return appState.kbbiCache[key];
    }
    if (appState.apiRateLimited) return null;

    try {
        const base = appState.apiBaseUrl.replace(/\/+$/, '');
        const url = `${base}/api/word/${encodeURIComponent(key)}`;

        const ctrl = new AbortController();
        const timer = setTimeout(() => ctrl.abort(), 5500);
        const resp = await fetch(url, { signal: ctrl.signal });
        clearTimeout(timer);

        if (resp.status === 429) {
            appState.apiRateLimited = true;
            showToast('Kuota KBBI API mencapai batas (HTTP 429).', 'warn');
            return null;
        }

        appState.apiOnline = true;
        const data = await resp.json().catch(() => null);

        if (resp.status === 404 || data?.error) {
            const suggestions = await fetchSimilarWords(key);
            const notFound = { found: false, lemma: key, entries: [], suggestions };
            appState.kbbiCache[key] = notFound;
            saveLocalCache();
            return notFound;
        }

        if (!resp.ok || !data) return null;

        const parsed = data.status === 'success' && data.data
            ? classifyRuellResponse(key, data)
            : classifyGenericResponse(key, data);

        appState.kbbiCache[key] = parsed;
        saveLocalCache();
        return parsed;
    } catch {
        appState.apiOnline = false;
        return null;
    }
}

async function fetchSimilarWords(word) {
    if (appState.apiRateLimited) return [];
    try {
        const base = appState.apiBaseUrl.replace(/\/+$/, '');
        if (!base.includes('ruell.workers.dev')) return [];
        const resp = await fetch(`${base}/api/similar/${encodeURIComponent(word)}`);
        if (!resp.ok) return [];
        const data = await resp.json();
        return (data.suggestions || []).map(s => s.word).slice(0, 5);
    } catch {
        return [];
    }
}

function classifyRuellResponse(queryKey, json) {
    const rawEntries = json?.data?.entri || [];
    if (!rawEntries.length) return { found: false, lemma: queryKey, entries: [], suggestions: [] };

    let isNonBaku = false;
    let bakuTarget = '';

    const entries = rawEntries.map(ent => {
        const definitions = (ent.makna || []).map(m => {
            const subText = (m.submakna || []).join('; ');
            const arrowMatch = subText.match(/^→\s*([^\s;.,]+)/);
            if (arrowMatch) {
                isNonBaku = true;
                bakuTarget = arrowMatch[1];
            }
            return {
                definition: subText,
                labels: (m.kelas || []).map(k => ({ code: k.kode, name: k.nama, kind: k.deskripsi })),
                usageExamples: m.contoh || []
            };
        });

        return {
            entry: ent.nama || queryKey,
            baseWord: (ent.kata_dasar || [])[0] || '',
            definitions,
            nonStandardWords: ent.bentuk_tidak_baku || [],
            derivedWords: ent.kata_turunan || [],
            compoundWords: ent.gabungan_kata || []
        };
    });

    return {
        found: true,
        lemma: queryKey,
        isNonBaku,
        bakuTarget,
        pranala: json?.data?.pranala || '',
        entries
    };
}

function classifyGenericResponse(queryKey, data) {
    const rawEntries = data?.entries || [];
    if (!rawEntries.length) return { found: false, lemma: queryKey, entries: [], suggestions: [] };

    let isNonBaku = false;
    let bakuTarget = '';

    for (const ent of rawEntries) {
        for (const def of (ent.definitions || [])) {
            if (def.referencedLemma && /tidak baku/i.test(def.definition || '')) {
                isNonBaku = true;
                bakuTarget = def.referencedLemma;
                break;
            }
        }
        if (isNonBaku) break;
    }

    return {
        found: true,
        lemma: data.lemma || queryKey,
        isNonBaku,
        bakuTarget,
        entries: rawEntries
    };
}

// --- 5. Mesin Analisis Kalimat Hibrida (Otomatis data.js → KBBI API) ---

function pecahDanCocokkan(teks) {
    const token = teks.match(/[\p{L}\p{M}]+(?:[’'][\p{L}\p{M}]+)*(?:-[\p{L}\p{M}]+)*/gu) || [];
    const hasil = [];
    let i = 0;

    const frasaMaksimal = Math.max(
        1,
        ...Object.keys(appState.koreksiGabungan).map(k => k.split(' ').length),
        ...Array.from(appState.kataBakuSet).map(k => k.split(' ').length)
    );

    while (i < token.length) {
        let cocok = null;
        let panjangCocok = 0;
        for (let panjang = Math.min(frasaMaksimal, token.length - i); panjang >= 1; panjang--) {
            const calon = normalisasi(token.slice(i, i + panjang).join(' '));
            if (Object.prototype.hasOwnProperty.call(appState.koreksiGabungan, calon) || appState.kataBakuSet.has(calon)) {
                cocok = calon;
                panjangCocok = panjang;
                break;
            }
        }
        const teksAsli = token.slice(i, i + (panjangCocok || 1)).join(' ');
        hasil.push({ teksAsli, kunci: cocok || normalisasi(token[i]) });
        i += panjangCocok || 1;
    }
    return hasil;
}

function analisisLokal(item) {
    const data = appState.koreksiGabungan[item.kunci];
    if (data && normalisasi(data.baku) !== item.kunci) {
        return {
            teksAsli: item.teksAsli,
            kunci: item.kunci,
            status: 'tidak-baku',
            koreksi: data.baku,
            catatan: data.catatan,
            sumber: 'Kamus Lokal',
            kbbi: appState.kbbiCache[item.kunci] || null
        };
    }
    if (appState.kataBakuSet.has(item.kunci)) {
        return {
            teksAsli: item.teksAsli,
            kunci: item.kunci,
            status: 'baku',
            koreksi: '',
            catatan: 'Terdaftar sebagai bentuk baku pada kamus lokal (data.js).',
            sumber: 'Kamus Lokal',
            kbbi: appState.kbbiCache[item.kunci] || null
        };
    }
    return {
        teksAsli: item.teksAsli,
        kunci: item.kunci,
        status: 'unknown',
        koreksi: '',
        catatan: 'Belum ada di kamus lokal (data.js).',
        sumber: 'Belum Terdaftar',
        kbbi: appState.kbbiCache[item.kunci] || null
    };
}

function terapkanHasilKbbiKeToken(tok, kbbiRes) {
    if (!kbbiRes) return tok;
    tok.kbbi = kbbiRes;
    if (!kbbiRes.found) {
        tok.status = 'unknown';
        tok.sumber = 'KBBI API (404)';
        tok.catatan = 'Entri tidak ditemukan persis di KBBI API.';
        return tok;
    }
    if (kbbiRes.isNonBaku && kbbiRes.bakuTarget) {
        tok.status = 'tidak-baku';
        tok.koreksi = kbbiRes.bakuTarget;
        tok.sumber = 'KBBI API';
        tok.catatan = `KBBI merujuk “${tok.kunci}” ke bentuk baku “${kbbiRes.bakuTarget}”.`;
    } else {
        tok.status = 'baku';
        tok.koreksi = '';
        tok.sumber = 'KBBI API';
        tok.catatan = 'Terverifikasi sebagai entri baku resmi di KBBI API.';
    }
    return tok;
}

async function analyzeText() {
    const inputEl = document.getElementById('inputText');
    const resultsDiv = document.getElementById('results');
    enforceWordLimit(inputEl, true);
    const input = inputEl.value.trim();

    if (!input) {
        hideSourceNotice();
        resultsDiv.innerHTML = '<div class="sentence-card status-unknown"><strong>Kolom teks masih kosong.</strong> Ketik atau tempel kalimat terlebih dahulu untuk memulai analisis.</div>';
        toggleResultControls(false);
        inputEl.focus();
        return;
    }

    saveToHistory(input);
    appState.daftarKalimat = (input.match(/[^.!?\n]+(?:[.!?]+(?:\s*|$)|$)/gu) || [])
        .map(t => t.trim())
        .filter(Boolean);

    appState.indeksKalimatAktif = 0;
    appState.selectedTokenKey = null;
    appState.activeTokenFilter = 'all';
    syncFilterButtons();

    // Tahap 1: Cek seluruh kata terlebih dahulu di Kamus Lokal (js/data.js)
    appState.kalimatResults = appState.daftarKalimat.map(kalimat => ({
        teks: kalimat,
        tokens: pecahDanCocokkan(kalimat).map(analisisLokal)
    }));

    const allTokensInit = appState.kalimatResults.flatMap(k => k.tokens);
    const localMatchedCount = allTokensInit.filter(t => t.status !== 'unknown').length;
    const unknownKeys = [...new Set(
        allTokensInit.filter(t => t.status === 'unknown').map(t => t.kunci)
    )];

    renderActiveResults();

    // Tahap 2: Jika semua kata sudah ditemukan di data.js → langsung tampilkan notifikasi lokal
    if (unknownKeys.length === 0) {
        showSourceNotice(
            'local',
            'fas fa-database',
            'Diperiksa melalui Kamus Lokal (data.js)',
            `Seluruh ${allTokensInit.length} kata langsung dikenali di kamus lokal tanpa perlu menghubungi KBBI API.`
        );
        showToast('Selesai diperiksa melalui Kamus Lokal (data.js).', 'success');
    } else {
        // Ada kata yang belum ada di data.js → otomatis kirim ke KBBI API
        const prog = document.getElementById('apiProgress');
        const progLabel = document.getElementById('apiProgressLabel');
        const progFill = document.getElementById('apiProgressFill');
        prog.classList.add('show');
        progFill.style.width = '0%';
        progLabel.textContent = `${unknownKeys.length} kata tidak ada di data.js — memeriksa ke KBBI API...`;
        showToast(`${unknownKeys.length} kata tidak ada di kamus lokal, mengecek ke KBBI API...`, 'info');

        let done = 0;
        let idx = 0;
        let apiFoundCount = 0;
        let apiNotFoundCount = 0;
        let apiFailedCount = 0;

        async function worker() {
            while (idx < unknownKeys.length && !appState.apiRateLimited) {
                const key = unknownKeys[idx++];
                const res = await queryKbbiApi(key);
                done++;
                progLabel.textContent = `Memeriksa ke KBBI API (${done}/${unknownKeys.length}): “${key}”...`;
                progFill.style.width = `${Math.round((done / unknownKeys.length) * 100)}%`;

                if (res) {
                    if (res.found) apiFoundCount++;
                    else apiNotFoundCount++;
                    appState.kalimatResults.forEach(k => {
                        k.tokens.forEach(tok => {
                            if (tok.kunci === key) terapkanHasilKbbiKeToken(tok, res);
                        });
                    });
                } else {
                    apiFailedCount++;
                }
            }
        }

        await Promise.all(Array.from({ length: Math.min(4, unknownKeys.length) }, worker));
        setTimeout(() => prog.classList.remove('show'), 380);
        renderActiveResults();

        if (apiFoundCount + apiNotFoundCount > 0) {
            const bagianLokal = localMatchedCount > 0 ? `${localMatchedCount} kata dikenali di data.js, dan ` : '';
            const detailKbbi = apiNotFoundCount > 0
                ? `${apiFoundCount} ditemukan di KBBI, ${apiNotFoundCount} tidak terdaftar`
                : `${apiFoundCount} berhasil diverifikasi di KBBI`;
            showSourceNotice(
                'hybrid',
                'fas fa-cloud',
                'Kamus Lokal (data.js) → Otomatis Lanjut KBBI API',
                `${bagianLokal}${unknownKeys.length} kata tak dikenal di lokal dicek ke KBBI API (${detailKbbi}).`
            );
            showToast(`Verifikasi selesai: ${unknownKeys.length} kata dicek melalui KBBI API.`, 'success');
        } else {
            showSourceNotice(
                'warn',
                'fas fa-triangle-exclamation',
                'Kamus Lokal Aktif — KBBI API Tidak Terjangkau',
                `${unknownKeys.length} kata belum ada di data.js, namun koneksi ke KBBI API sedang tidak tersedia (${apiFailedCount} gagal).`
            );
            showToast('KBBI API tidak terjangkau. Menampilkan hasil dari Kamus Lokal.', 'warn');
        }
    }

    const firstSentence = appState.kalimatResults[appState.indeksKalimatAktif];
    if (firstSentence && firstSentence.tokens.length) {
        const priorityTok = firstSentence.tokens.find(t => t.status === 'tidak-baku') || firstSentence.tokens[0];
        inspectWord(priorityTok.kunci, priorityTok);
    }
}

// --- 6. Render Hasil Analisis (1 Kalimat per Halaman), Filter, & Inspektor KBBI ---

function toggleResultControls(visible) {
    document.getElementById('kpiStrip').classList.toggle('hidden', !visible);
    document.getElementById('filterBar').classList.toggle('hidden', !visible);
}

function setTokenFilter(filterName) {
    appState.activeTokenFilter = filterName;
    syncFilterButtons();
    renderActiveResults();
}

function syncFilterButtons() {
    document.querySelectorAll('[data-token-filter]').forEach(btn => {
        btn.classList.toggle('active', btn.dataset.tokenFilter === appState.activeTokenFilter);
    });
}

function buildCorrectedSentence(sentenceObj) {
    const replacementMap = {};
    sentenceObj.tokens.forEach(tok => {
        if (tok.status === 'tidak-baku' && tok.koreksi) {
            replacementMap[tok.kunci] = tok.koreksi;
        }
    });

    const entries = Object.entries(replacementMap).sort((a, b) => b[0].length - a[0].length);
    if (entries.length === 0) {
        return { correctedText: sentenceObj.teks, diffHtml: aman(sentenceObj.teks), changes: [] };
    }

    const pattern = entries.map(([asal]) => asal.split(' ').map(escapeRegExp).join('\\s+')).join('|');
    const regex = new RegExp(`(?<![\\p{L}\\p{M}])(?:${pattern})(?![\\p{L}\\p{M}])`, 'giu');

    const changes = [];
    const correctedText = sentenceObj.teks.replace(regex, match => {
        const target = replacementMap[normalisasi(match)];
        if (!target) return match;
        const formatted = matchCase(match, target);
        changes.push({ asal: match, baku: formatted });
        return formatted;
    });

    let diffHtml = '';
    let lastIndex = 0;
    regex.lastIndex = 0;
    let m;
    while ((m = regex.exec(sentenceObj.teks)) !== null) {
        diffHtml += aman(sentenceObj.teks.slice(lastIndex, m.index));
        const target = replacementMap[normalisasi(m[0])];
        const formatted = target ? matchCase(m[0], target) : m[0];
        diffHtml += `<span class="diff-old">${aman(m[0])}</span> <span class="diff-new">${aman(formatted)}</span>`;
        lastIndex = regex.lastIndex;
    }
    diffHtml += aman(sentenceObj.teks.slice(lastIndex));

    return { correctedText, diffHtml, changes };
}

function renderActiveResults() {
    const resultsDiv = document.getElementById('results');
    if (!appState.kalimatResults.length) {
        resultsDiv.innerHTML = '';
        toggleResultControls(false);
        return;
    }

    const allTokens = appState.kalimatResults.flatMap(k => k.tokens);
    const totalBaku = allTokens.filter(t => t.status === 'baku').length;
    const totalTidakBaku = allTokens.filter(t => t.status === 'tidak-baku').length;
    const totalApi = allTokens.filter(t => t.sumber === 'KBBI API' || t.sumber === 'KBBI API (404)').length;
    const totalUnknown = allTokens.filter(t => t.status === 'unknown').length;

    toggleResultControls(true);
    animateCounter('kpiBaku', totalBaku);
    animateCounter('kpiTidakBaku', totalTidakBaku);
    animateCounter('kpiApi', totalApi);
    animateCounter('kpiUnknown', totalUnknown);

    // Selalu tampilkan 1 kalimat per halaman agar layar tetap ringkas
    const idx = appState.indeksKalimatAktif;
    const sObj = appState.kalimatResults[idx];
    const { diffHtml, changes } = buildCorrectedSentence(sObj);
    const hasError = changes.length > 0;
    const hasUnknown = sObj.tokens.some(t => t.status === 'unknown');
    const cardClass = hasError ? 'status-tidak-baku' : (hasUnknown ? 'status-unknown' : 'status-baku');

    const badgeHtml = hasError
        ? `<span class="badge badge-tidak"><i class="fas fa-circle-xmark"></i> ${changes.length} Perlu Perbaikan</span>`
        : (hasUnknown
            ? `<span class="badge badge-unknown"><i class="fas fa-circle-question"></i> Ada Kata Belum Terdaftar</span>`
            : `<span class="badge badge-baku"><i class="fas fa-circle-check"></i> Kalimat Sudah Baku</span>`);

    const visibleTokens = sObj.tokens
        .map((tok, tIdx) => ({ tok, tIdx }))
        .filter(({ tok }) => appState.activeTokenFilter === 'all' || tok.status === appState.activeTokenFilter);

    const tokenPills = visibleTokens.length
        ? visibleTokens.map(({ tok, tIdx }) => {
            const sel = appState.selectedTokenKey === tok.kunci ? 'selected' : '';
            const ikon = tok.status === 'tidak-baku'
                ? '<i class="fas fa-times-circle"></i>'
                : (tok.status === 'baku' ? '<i class="fas fa-check-circle"></i>' : '<i class="fas fa-question-circle"></i>');
            const hint = tok.status === 'tidak-baku' ? ` <small style="opacity:.85;">→ ${aman(tok.koreksi)}</small>` : '';
            return `<button type="button" class="token-pill token-${tok.status} ${sel}" onclick="onTokenClick(${idx}, ${tIdx})">${ikon} ${aman(tok.teksAsli)}${hint}</button>`;
        }).join('')
        : '<span class="muted-text">Tidak ada kata pada filter ini di kalimat ini.</span>';

    resultsDiv.innerHTML = `
        <article class="sentence-card ${cardClass}">
            <div class="sentence-header">
                <strong>Kalimat ${idx + 1} dari ${appState.kalimatResults.length}</strong>
                ${badgeHtml}
            </div>
            <div class="interactive-tokens">${tokenPills}</div>
            <div class="correction-box">
                <div class="correction-box-top">
                    <span><i class="fas fa-wand-magic-sparkles"></i> Pratinjau Kalimat Baku</span>
                    ${hasError ? `<button type="button" class="btn btn-emerald btn-xs" onclick="applySentenceCorrection(${idx})">Perbaiki Kalimat Ini</button>` : ''}
                </div>
                <div class="correction-text">${diffHtml}</div>
            </div>
        </article>
    `;

    // Navigasi Sebelumnya / Berikutnya saat teks terdiri dari lebih dari 1 kalimat
    if (appState.kalimatResults.length > 1) {
        resultsDiv.innerHTML += `
            <div class="sentence-nav">
                <button type="button" class="btn btn-outline btn-sm" ${idx === 0 ? 'disabled' : ''} onclick="pindahKalimat(-1)">
                    <i class="fas fa-arrow-left"></i> Sebelumnya
                </button>
                <span class="muted-text" style="font-weight:600;">
                    Kalimat ${idx + 1} dari ${appState.kalimatResults.length}
                </span>
                <button type="button" class="btn btn-outline btn-sm" ${idx >= appState.kalimatResults.length - 1 ? 'disabled' : ''} onclick="pindahKalimat(1)">
                    Berikutnya <i class="fas fa-arrow-right"></i>
                </button>
            </div>
        `;
    }
}

function pindahKalimat(delta) {
    const next = appState.indeksKalimatAktif + delta;
    if (next >= 0 && next < appState.kalimatResults.length) {
        appState.indeksKalimatAktif = next;
        renderActiveResults();
    }
}

function onTokenClick(sentenceIdx, tokenIdx) {
    const tok = appState.kalimatResults[sentenceIdx]?.tokens[tokenIdx];
    if (!tok) return;
    appState.selectedTokenKey = tok.kunci;
    renderActiveResults();
    inspectWord(tok.kunci, tok);
    if (window.innerWidth <= 1024) {
        document.getElementById('inspectorPanel').scrollIntoView({ behavior: 'smooth', block: 'nearest' });
    }
}

function renderSkeletonHtml() {
    return `
        <div style="padding:0.5rem 0;">
            <div class="skeleton lg"></div>
            <div class="skeleton sm"></div>
            <div class="skeleton" style="margin-top:1rem;"></div>
            <div class="skeleton" style="width:88%;"></div>
            <div class="skeleton" style="width:72%;"></div>
        </div>
    `;
}

async function inspectWord(word, localToken = null) {
    const key = normalisasi(word);
    const body = document.getElementById('inspectorBody');
    const badge = document.getElementById('inspectorSourceBadge');

    badge.textContent = 'Memuat KBBI...';
    body.innerHTML = renderSkeletonHtml();

    let kbbiRes = localToken?.kbbi || appState.kbbiCache[key] || null;
    if (!kbbiRes && !appState.apiRateLimited) {
        kbbiRes = await queryKbbiApi(key);
        if (localToken && kbbiRes && localToken.sumber === 'Belum Terdaftar') {
            terapkanHasilKbbiKeToken(localToken, kbbiRes);
            renderActiveResults();
        }
    }

    const koreksiInfo = appState.koreksiGabungan[key];
    badge.textContent = kbbiRes?.found ? 'KBBI API' : (koreksiInfo ? koreksiInfo.sumber : 'Lokal');
    body.innerHTML = buildKbbiDetailHtml(key, kbbiRes, koreksiInfo, true);
}

function buildKbbiDetailHtml(wordKey, kbbiRes, koreksiInfo = null, showEditorActions = false) {
    const firstEntry = kbbiRes?.entries?.[0];
    const displayLemma = kbbiRes?.lemma || wordKey;
    const syllable = firstEntry?.entry || wordKey;
    const baseWord = firstEntry?.baseWord || '';

    const isNonBaku = Boolean(kbbiRes?.isNonBaku || (koreksiInfo && normalisasi(koreksiInfo.baku) !== wordKey));
    const bakuSuggestion = kbbiRes?.bakuTarget || koreksiInfo?.baku || '';

    let statusBadge = '<span class="badge badge-unknown"><i class="fas fa-circle-question"></i> Belum Terverifikasi API</span>';
    if (isNonBaku) {
        statusBadge = '<span class="badge badge-tidak"><i class="fas fa-times-circle"></i> Bentuk Tidak Baku</span>';
    } else if (kbbiRes?.found || appState.kataBakuSet.has(wordKey)) {
        statusBadge = '<span class="badge badge-baku"><i class="fas fa-check-circle"></i> Bentuk Baku</span>';
    } else if (kbbiRes && !kbbiRes.found) {
        statusBadge = '<span class="badge badge-unknown"><i class="fas fa-magnifying-glass"></i> Tidak Ditemukan di KBBI</span>';
    }

    let html = `
        <div class="kbbi-entry-head">
            <div class="kbbi-lemma-row">
                <div class="kbbi-lemma-title-wrap">
                    <div class="kbbi-lemma">${aman(displayLemma)}</div>
                </div>
                ${statusBadge}
            </div>
            <div class="kbbi-syllable">
                Pemenggalan: <strong>${aman(syllable)}</strong>
                ${baseWord ? ` &bull; Kata dasar: <button type="button" class="rel-chip" onclick="inspectWordFromContext(${jsAttr(baseWord)})">${aman(baseWord)}</button>` : ''}
            </div>
        </div>
    `;

    if (isNonBaku && bakuSuggestion) {
        html += `
            <div class="correction-box">
                <div class="correction-box-top"><span>Rekomendasi Bentuk Baku</span></div>
                <p style="margin-bottom:0.65rem;">Gunakan <strong style="font-size:1.05rem;color:var(--emerald-dark);">${aman(bakuSuggestion)}</strong> sebagai bentuk baku.</p>
                <div style="display:flex;flex-wrap:wrap;gap:0.45rem;">
                    <button type="button" class="btn btn-primary btn-sm" onclick="inspectWordFromContext(${jsAttr(bakuSuggestion)})">
                        <i class="fas fa-book-open"></i> Cek “${aman(bakuSuggestion)}”
                    </button>
                    ${showEditorActions ? `
                    <button type="button" class="btn btn-emerald btn-sm" onclick="replaceSingleWordInEditor(${jsAttr(wordKey)}, ${jsAttr(bakuSuggestion)})">
                        <i class="fas fa-wand-magic-sparkles"></i> Ganti di Teks
                    </button>` : ''}
                </div>
            </div>
        `;
    }

    if (koreksiInfo) {
        html += `<p class="muted-text" style="margin-bottom:0.85rem;"><strong>Catatan Kamus Lokal:</strong> ${aman(koreksiInfo.catatan)}</p>`;
    }

    if (kbbiRes?.found && kbbiRes.entries.length) {
        const defsHtml = [];
        const nonStandardSet = new Set();
        const derivedSet = new Set();
        const compoundSet = new Set();

        kbbiRes.entries.forEach(ent => {
            (ent.nonStandardWords || []).forEach(w => nonStandardSet.add(w));
            (ent.derivedWords || []).forEach(w => derivedSet.add(w));
            (ent.compoundWords || []).forEach(w => compoundSet.add(w));

            (ent.definitions || []).forEach(def => {
                const posBadges = (def.labels || [])
                    .map(l => `<span class="kbbi-pos" title="${aman(l.kind || '')}">${aman(l.name || l.code)}</span>`)
                    .join('');
                const examples = (def.usageExamples || []).length
                    ? `<div class="kbbi-example">Contoh: “${def.usageExamples.map(aman).join('”; “')}”</div>`
                    : '';
                defsHtml.push(`<div class="kbbi-def-item"><div>${posBadges}${aman(def.definition)}</div>${examples}</div>`);
            });
        });

        html += `<div class="kbbi-def-list">${defsHtml.slice(0, 8).join('')}</div>`;

        if (nonStandardSet.size) {
            html += `<div class="kbbi-rel-section"><div class="kbbi-rel-title">Bentuk Tidak Baku Terkait</div><div class="rel-chips">${[...nonStandardSet].map(w => `<span class="badge badge-tidak">${aman(w)}</span>`).join('')}</div></div>`;
        }
        if (derivedSet.size) {
            html += `<div class="kbbi-rel-section"><div class="kbbi-rel-title">Kata Turunan</div><div class="rel-chips">${[...derivedSet].slice(0, 12).map(w => `<button type="button" class="rel-chip" onclick="inspectWordFromContext(${jsAttr(w)})">${aman(w)}</button>`).join('')}</div></div>`;
        }
        if (compoundSet.size) {
            html += `<div class="kbbi-rel-section"><div class="kbbi-rel-title">Gabungan Kata</div><div class="rel-chips">${[...compoundSet].slice(0, 10).map(w => `<button type="button" class="rel-chip" onclick="inspectWordFromContext(${jsAttr(w)})">${aman(w)}</button>`).join('')}</div></div>`;
        }
    } else if (kbbiRes && !kbbiRes.found && kbbiRes.suggestions?.length) {
        html += `
            <div class="kbbi-rel-section">
                <div class="kbbi-rel-title">Mungkin Maksud Anda (Saran KBBI)</div>
                <div class="rel-chips">${kbbiRes.suggestions.map(w => `<button type="button" class="rel-chip" onclick="inspectWordFromContext(${jsAttr(w)})">${aman(w)}</button>`).join('')}</div>
            </div>
        `;
    } else if (!appState.apiOnline) {
        html += `<div class="kbbi-def-item muted-text">Koneksi ke KBBI API sedang tidak tersedia. Definisi resmi akan muncul saat internet aktif.</div>`;
    }

    if (!showEditorActions) {
        const pranala = kbbiRes?.pranala || `https://kbbi.kemendikdasmen.go.id/entri/${encodeURIComponent(wordKey)}`;
        html += `
            <div style="margin-top:1rem;padding-top:0.8rem;border-top:1px solid var(--border);">
                <a href="${aman(pranala)}" target="_blank" rel="noopener noreferrer" class="btn btn-outline btn-sm">
                    Buka di KBBI Resmi <i class="fas fa-arrow-up-right-from-square"></i>
                </a>
            </div>
        `;
    }
    return html;
}

function inspectWordFromContext(word) {
    const activeTab = document.querySelector('.view-panel.active')?.id;
    if (activeTab === 'view-kamus') quickDictSearch(word);
    else inspectWord(word);
}

// --- 7. Aksi Penggantian Kata / Kalimat ---

function replaceSingleWordInEditor(asalKey, bakuTarget) {
    const inputEl = document.getElementById('inputText');
    const regex = new RegExp(`(?<![\\p{L}\\p{M}])${escapeRegExp(asalKey).split(' ').join('\\s+')}(?![\\p{L}\\p{M}])`, 'giu');
    inputEl.value = inputEl.value.replace(regex, m => matchCase(m, bakuTarget));
    updateLiveStats();
    analyzeText();
    showToast(`Mengganti “${asalKey}” → “${bakuTarget}”`, 'success');
}

function applySentenceCorrection(sentenceIdx) {
    const sObj = appState.kalimatResults[sentenceIdx];
    if (!sObj) return;
    const { correctedText } = buildCorrectedSentence(sObj);
    const inputEl = document.getElementById('inputText');
    inputEl.value = inputEl.value.replace(sObj.teks, correctedText);
    updateLiveStats();
    analyzeText();
    showToast(`Kalimat ${sentenceIdx + 1} diperbaiki ke bentuk baku.`, 'success');
}

// --- 8. Kamus KBBI Explorer ---

async function searchDictionaryWord() {
    const input = document.getElementById('dictSearchInput');
    const term = normalisasi(input.value);
    if (!term) return;

    saveDictHistory(term);
    const container = document.getElementById('dictResultContainer');
    container.innerHTML = renderSkeletonHtml();

    const res = await queryKbbiApi(term);
    const koreksiInfo = appState.koreksiGabungan[term] || null;
    container.innerHTML = buildKbbiDetailHtml(term, res, koreksiInfo, false);
}

function quickDictSearch(word) {
    document.getElementById('dictSearchInput').value = word;
    searchDictionaryWord();
}

async function fetchRandomDictionaryWord() {
    const randomWord = RANDOM_WORDS_POOL[Math.floor(Math.random() * RANDOM_WORDS_POOL.length)];
    quickDictSearch(randomWord);
}

// --- 9. Navigasi, Riwayat, & Shortcut ---

function switchView(viewName) {
    document.querySelectorAll('.view-panel').forEach(p => p.classList.remove('active'));
    const target = document.getElementById(`view-${viewName}`);
    if (target) target.classList.add('active');

    document.querySelectorAll('.nav-tab-btn, .mobile-bottom-btn').forEach(btn => {
        btn.classList.toggle('active', btn.dataset.view === viewName);
    });
}

function toggleMobileDrawer(forceState) {
    const drawer = document.getElementById('mobileDrawer');
    const isOpen = typeof forceState === 'boolean' ? forceState : !drawer.classList.contains('open');
    drawer.classList.toggle('open', isOpen);
}

/** Membatasi input di kolom penulisan maksimal MAX_ANALYSIS_WORDS (50 kata). */
function enforceWordLimit(inputEl, notify = true) {
    if (!inputEl) return false;
    const val = inputEl.value;
    const matches = [...val.matchAll(WORD_TOKEN_REGEX)];
    if (matches.length > MAX_ANALYSIS_WORDS) {
        const cutIndex = matches[MAX_ANALYSIS_WORDS].index;
        inputEl.value = val.slice(0, cutIndex).replace(/\s+$/, '');
        if (notify) {
            showToast(`Maksimal ${MAX_ANALYSIS_WORDS} kata yang dapat dimasukkan untuk dianalisis.`, 'warn');
        }
        return true;
    }
    return false;
}

function updateLiveStats() {
    const inputEl = document.getElementById('inputText');
    const statsEl = document.getElementById('liveStats');
    const val = inputEl.value;
    const words = (val.match(WORD_TOKEN_REGEX) || []).length;
    const sentences = (val.trim().match(/[^.!?\n]+(?:[.!?]+|$)/gu) || []).filter(s => s.trim()).length;
    statsEl.textContent = `${words}/${MAX_ANALYSIS_WORDS} kata • ${sentences} kalimat`;
    statsEl.classList.toggle('word-limit-reached', words >= MAX_ANALYSIS_WORDS);
}

function saveToHistory(text) {
    const snippet = text.slice(0, 180);
    appState.historyAnalisis = [snippet, ...appState.historyAnalisis.filter(x => x !== snippet)].slice(0, 5);
    renderHistory();
}

function renderHistory() {
    const list = appState.historyAnalisis;
    const sec = document.getElementById('historySection');
    const chips = document.getElementById('historyChips');
    if (!list.length) {
        sec.classList.add('hidden');
        return;
    }
    sec.classList.remove('hidden');
    chips.innerHTML = list.map((item, i) => `
        <button type="button" class="chip-btn" onclick="loadHistoryItem(${i})">
            <i class="fas fa-history"></i> ${aman(item.length > 42 ? item.slice(0, 42) + '…' : item)}
        </button>
    `).join('');
}

function loadHistoryItem(idx) {
    const item = appState.historyAnalisis[idx];
    if (item) {
        document.getElementById('inputText').value = item;
        updateLiveStats();
        analyzeText();
    }
}

function clearHistory() {
    appState.historyAnalisis = [];
    renderHistory();
}

function saveDictHistory(term) {
    appState.historyKamus = [term, ...appState.historyKamus.filter(x => x !== term)].slice(0, 6);
    renderDictHistory();
}

function renderDictHistory() {
    const list = appState.historyKamus;
    const wrap = document.getElementById('dictHistoryChips');
    if (!wrap) return;
    if (!list.length) {
        wrap.innerHTML = '';
        return;
    }
    wrap.innerHTML = `<span class="muted-text" style="font-size:0.8rem;font-weight:600;align-self:center;">Terakhir dicari:</span>` +
        list.map(w => `<button type="button" class="chip-btn" onclick="quickDictSearch(${jsAttr(w)})"><i class="fas fa-clock-rotate-left"></i> ${aman(w)}</button>`).join('');
}

function setupGlobalEvents() {
    const inputEl = document.getElementById('inputText');
    inputEl.addEventListener('input', () => {
        enforceWordLimit(inputEl, true);
        updateLiveStats();
    });
    inputEl.addEventListener('keydown', event => {
        if (event.key === 'Enter' && (event.ctrlKey || event.metaKey)) {
            event.preventDefault();
            analyzeText();
        }
    });

    document.addEventListener('keydown', event => {
        if (event.key === 'Escape') {
            toggleMobileDrawer(false);
        } else if (event.key === '/' && !['INPUT', 'TEXTAREA', 'SELECT'].includes(document.activeElement?.tagName)) {
            event.preventDefault();
            const activeView = document.querySelector('.view-panel.active')?.id;
            if (activeView === 'view-kamus') document.getElementById('dictSearchInput').focus();
            else document.getElementById('inputText').focus();
        }
    });

    const scrollBtn = document.getElementById('scrollTopBtn');
    window.addEventListener('scroll', () => {
        if (scrollBtn) scrollBtn.classList.toggle('visible', window.scrollY > 320);
    }, { passive: true });
}

// --- 10. Inisialisasi Aplikasi ---
(function initApp() {
    // Bersihkan riwayat lama di localStorage jika sebelumnya pernah tersimpan
    try {
        localStorage.removeItem('katabaku_history_v1');
        localStorage.removeItem('katabaku_dict_history_v1');
    } catch { }

    loadLocalCache();
    rebuildDictionaryIndex();
    renderHistory();
    renderDictHistory();
    updateLiveStats();
    setupGlobalEvents();
})();
