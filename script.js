(function () {
  'use strict';

  /* =====================================================
     1. DATA STUDI KASUS PROYEK (MODAL + ARTEFAK BUKTI NYATA)
     ===================================================== */
  const PROJECT_DETAILS = {
    'crm-cleaning': {
      category: 'Studi Kasus 01 • LPK Kolegium THT-BKL (Python Colab & Excel)',
      title: 'Pembersihan & Deduplikasi >120.000 Data CRM Dokter',
      problem:
        'Basis data dokter umum & spesialis (>120.000 kontak) serta berkas peserta pelatihan tersebar di beberapa file CSV terpisah dari formulir registrasi & LMS. Terdapat ribuan duplikasi NIK/email, spasi ganda, serta inkonsistensi format nomor WhatsApp dan wilayah yang memicu gagal kirim dan membebani Excel manual hingga 1,5–2 jam per sesi.',
      steps: [
        'Mengunggah batch file CSV ke Google Colab dan menggabungkannya secara simultan menggunakan pandas.',
        'Melakukan normalisasi spasi, validasi integritas 16 digit NIK, profesi, wilayah, email, dan format nomor telepon.',
        'Menerapkan algoritma deduplikasi df.drop_duplicates(subset=["NIK"], keep="first") agar data pendaftaran awal tetap terjaga.',
        'Memvalidasi selisih jumlah baris secara otomatis (pada batch LMS: 2.828 data awal dikurangi 1.016 duplikat NIK = tepat 1.812 baris bersih) lalu mengekspor ke Excel dengan OpenPyXL.',
      ],
      results: [
        'Waktu pembersihan batch berkurang dari 1,5–2 jam (manual) menjadi kurang dari 30 detik (efisiensi >80%).',
        'Pada batch uji Google Colab (7 file CSV), 1.016 duplikat NIK (35,9%) berhasil dieliminasi dengan akurasi validasi 100% (1.812 aktual = 1.812 target).',
        'Basis data >120.000 dokter terkonsolidasi rapi untuk distribusi agenda simposium dan pelatihan spesialisasi.',
      ],
      evidence: [
        {
          src: 'assets/bukti/colab-code.png',
          caption: 'Pipeline Python (Pandas + OpenPyXL) di Google Colab untuk multi-CSV ingestion.',
        },
        {
          src: 'assets/bukti/colab-output.png',
          caption: 'Output aktual Colab: 2.828 baris -> 1.016 duplikat dihapus -> 1.812 bersih.',
        },
      ],
      tools: ['Python (Google Colab)', 'Pandas', 'OpenPyXL', 'Deduplikasi NIK', 'Microsoft Excel'],
    },
    'broadcast-segmentation': {
      category: 'Studi Kasus 02 • Google Sheets & CRM Broadcast Monitoring',
      title: 'Segmentasi Data & Monitoring Kampanye Broadcast (4 Akun)',
      problem:
        'Pengiriman broadcast informasi simposium dan pelatihan ke basis data dokter melalui WhatsApp dan 4 akun email sebelumnya sulit dievaluasi per minggu secara seragam dan rentan menyasar kontak duplikat atau belum tersegmentasi (dokter umum vs spesialis).',
      steps: [
        'Melakukan segmentasi master database berdasarkan profesi (dokter umum vs spesialis), wilayah, serta kelengkapan kontak aktif.',
        'Membangun sheet Laporan Harian Broadcast Email — 4 Akun (Akun 1 s.d. Akun 4) yang mencatat jumlah Terkirim, Open, dan Klik per tanggal.',
        'Menyusun tabel Rekap Mingguan Otomatis menggunakan formula dinamis (SUMIF, COUNTIF) untuk menghitung Open Rate, CTR, dan CTOR serta memvisualisasikan tren mingguan.',
      ],
      results: [
        'Mencatat dan memantau performa mingguan 4 akun secara terstruktur dengan total 12.050 email terkirim, 3.627 Open, dan 84 Klik.',
        'Mencapai rata-rata Open Rate 30,10% (Akun 2 mencapai 30,96% dari 7.565 email terkirim) sebagai tolok ukur evaluasi mingguan.',
        'Tim operasional dapat memantau performa harian pada minggu terpilih secara visual tanpa menghitung rasio manual.',
      ],
      evidence: [
        {
          src: 'assets/bukti/gsheets-harian.png',
          caption: 'Laporan Harian Broadcast Email — 4 Akun di Google Sheets.',
        },
        {
          src: 'assets/bukti/gsheets-rekap.png',
          caption: 'Rekap Mingguan Otomatis: 12.050 terkirim, 3.627 open, Open Rate 30,10%.',
        },
      ],
      tools: ['Google Sheets', 'SUMIF / COUNTIF', 'Segmentasi Database', 'Email & WA Blast'],
    },
    'report-automation': {
      category: 'Studi Kasus 03 • Excel Dashboard & SQL Retail Analysis',
      title: 'Otomatisasi Laporan Excel (1.000 Transaksi) & Query SQL',
      problem:
        'Data transaksi penjualan retail (1.000 baris, 4 kategori, 4 wilayah, 5 sales rep) masih tercampur sebelum diaudit, kolom kalkulasi profit & periode belum tersedia, dan evaluasi pencapaian target tim penjualan perlu ditarik cepat secara relasional.',
      steps: [
        'Memisahkan proses audit di Excel ke dalam 4 tab terstruktur: BEFORE CLEANING -> AFTER CLEANING (menambahkan kolom Profit, Month, Year) -> pivot data -> dashboard.',
        'Menyusun Pivot Table & 4 grafik eksekutif (Tren Bulanan, Kategori, Distribusi Regional, Peringkat Sales Rep).',
        'Mengimplementasikan 8 query SQL di MySQL / phpMyAdmin mulai dari WHERE, ORDER BY, CASE WHEN profit_tier, GROUP BY region, hingga INNER JOIN tabel target_sales_rep.',
      ],
      results: [
        'Merekap total omzet $5.019.265,23, total profit $6.487.847,07, dan 25.355 unit terjual secara akurat.',
        'Mengidentifikasi North sebagai wilayah omzet terbesar ($1.369.612,51; 27,3%) dan South sebagai wilayah dengan rata-rata transaksi tertinggi ($5.107,30).',
        'Membuktikan melalui SQL INNER JOIN bahwa sales rep David dan Eve melampaui target bulanan >115%.',
      ],
      evidence: [
        {
          src: 'assets/bukti/sql-region.png',
          caption: 'Hasil query SQL GROUP BY region di phpMyAdmin (North $1.369.612,51).',
        },
        {
          src: 'assets/bukti/excel-trend.png',
          caption: 'Visualisasi Tren Penjualan & Profit Bulanan dari workbook Excel yang dibersihkan.',
        },
      ],
      tools: ['Microsoft Excel', 'Pivot Table', 'MySQL / phpMyAdmin', 'INNER JOIN', 'CASE WHEN'],
    },
  };

  /* =====================================================
     2. DATA VISUALISASI INTERAKTIF (TERMASUK ANGKA NYATA)
     ===================================================== */
  const SIMULATION_DATASETS = {
    all: {
      labelsStat: [
        'Integritas Master CRM',
        'Estimasi Duplikasi Dibersihkan',
        'Waktu Pemrosesan',
        'Kapasitas Data Siap Pakai',
      ],
      beforeQuality: '62,4%',
      afterQuality: '99,4%',
      duplicatesRemoved: '18.400+ baris',
      formattedFixed: '1,5–2 Jam → <30 dtk',
      readyRows: '120.000+ kontak',
      footnote:
        '*Metrik Master CRM menggambarkan konsolidasi >120.000 data dokter (LPK Kolegium THT-BKL) dengan pipeline Python Google Colab & Google Sheets.',
      percentageLabels: [
        'Validitas NIK & Identitas',
        'Bebas Duplikasi Kontak',
        'Format Nomor WA / Email Standar',
        'Tersegmentasi (Umum vs Spesialis)',
      ],
      beforePct: [64.0, 58.0, 52.5, 75.0],
      afterPct: [99.6, 100.0, 98.5, 99.5],
      errorLabels: [
        'Entri Duplikat (NIK/Email)',
        'Format No. WA / Teks Tidak Standar',
        'Kolom Kontak Belum Lengkap',
        'Belum Terpetakan Wilayah',
      ],
      beforeErrors: [18400, 22600, 14200, 11800],
      afterErrors: [0, 620, 480, 310],
    },
    colab: {
      labelsStat: [
        'Efisiensi Baris Unik (Batch LMS)',
        'Duplikat NIK Dihapus (Aktual)',
        'NIK Kosong Tetap Aman',
        'Total Akhir Tervalidasi (Aktual)',
      ],
      beforeQuality: '64,1% Unik',
      afterQuality: '100% Valid',
      duplicatesRemoved: '1.016 baris (dari 2.828)',
      formattedFixed: '4 baris terproteksi',
      readyRows: '1.812 baris bersih',
      footnote:
        '*Angka persis diambil dari log eksekusi Google Colab (CLEANING DATA LMS): 7 file CSV, 2.828 baris gabungan -> 1.016 duplikat NIK dihapus -> 1.812 baris bersih.',
      percentageLabels: [
        'Proporsi Data Unik Terpakai',
        'Ketepatan Validasi Jumlah Akhir',
        'Eliminasi Duplikat NIK',
        'Keutuhan Data Non-NIK Kosong',
      ],
      beforePct: [64.1, 0.0, 0.0, 100.0],
      afterPct: [100.0, 100.0, 100.0, 100.0],
      errorLabels: [
        'Total Baris Gabungan (7 CSV)',
        'Duplikat NIK Terdeteksi',
        'Baris Unik Hasil Akhir',
        'Data NIK Kosong Disimpan',
      ],
      beforeErrors: [2828, 1016, 0, 4],
      afterErrors: [1812, 0, 1812, 4],
    },
    broadcast: {
      labelsStat: [
        'Rata-Rata Open Rate (4 Akun)',
        'Total Email Terkirim / Minggu',
        'Total Email Dibuka (Open)',
        'Total Interaksi Klik (CTR 0,70%)',
      ],
      beforeQuality: 'Belum Terukur',
      afterQuality: '30,10% Open Rate',
      duplicatesRemoved: '12.050 terkirim',
      formattedFixed: '3.627 open',
      readyRows: '84 klik (CTOR 2,32%)',
      footnote:
        '*Angka persis dari tab Broadcast Email (Rekap Mingguan Otomatis) di Google Sheets NEW MASTER DATABASE DOKTER (BLASTING).',
      percentageLabels: ['Akun 1', 'Akun 2', 'Akun 3', 'Akun 4'],
      beforePct: [1.0, 0.67, 0.74, 0.47], // CTR (%)
      afterPct: [28.49, 30.96, 27.69, 29.77], // Open Rate (%)
      errorLabels: ['Akun 1', 'Akun 2', 'Akun 3', 'Akun 4'],
      beforeErrors: [1495, 7565, 1495, 1495], // Terkirim
      afterErrors: [426, 2342, 414, 445], // Open
    },
  };

  /* =====================================================
     3. NAVIGASI MOBILE & FOOTER YEAR
     ===================================================== */
  const navToggle = document.getElementById('navToggle');
  const navMenu = document.getElementById('navMenu');
  const currentYearEl = document.getElementById('currentYear');

  if (currentYearEl) {
    currentYearEl.textContent = String(new Date().getFullYear());
  }

  if (navToggle && navMenu) {
    navToggle.addEventListener('click', function () {
      const isOpen = navMenu.classList.toggle('open');
      navToggle.setAttribute('aria-expanded', String(isOpen));
    });

    navMenu.querySelectorAll('a').forEach(function (link) {
      link.addEventListener('click', function () {
        navMenu.classList.remove('open');
        navToggle.setAttribute('aria-expanded', 'false');
      });
    });
  }

  /* =====================================================
     4. TAB ARTEFAK BUKTI KERJA (COLAB / IPYNB / SHEETS / SQL / EXCEL)
     ===================================================== */
  let treemapRendered = false;

  function renderPlotlyTreemap(targetId, heightPx) {
    const el = document.getElementById(targetId);
    if (!el || !window.SULTHON_TREEMAP) return;

    if (typeof window.Plotly === 'undefined') {
      el.innerHTML =
        '<div style="padding:18px;font-size:0.85rem;color:#334155;">Treemap Plotly membutuhkan koneksi CDN Plotly (https://cdn.plot.ly). Silakan buka file .ipynb atau cek koneksi internet.</div>';
      return;
    }

    const dataCopy = window.SULTHON_TREEMAP.data;
    const layoutCopy = Object.assign({}, window.SULTHON_TREEMAP.layout, {
      height: heightPx,
    });

    window.Plotly.react(el, dataCopy, layoutCopy, {
      responsive: true,
      displaylogo: false,
      modeBarButtonsToRemove: ['lasso2d', 'select2d'],
    });
  }

  function ensureInlineTreemap() {
    const proofPanel = document.getElementById('proof-ipynb');
    const treemapPanel = document.getElementById('treemapPanel');
    if (!proofPanel || proofPanel.hidden || !treemapPanel || treemapPanel.hidden) return;

    window.requestAnimationFrame(function () {
      if (!treemapRendered) {
        renderPlotlyTreemap('treemapChart', 340);
        treemapRendered = true;
      } else if (typeof window.Plotly !== 'undefined') {
        const el = document.getElementById('treemapChart');
        if (el) window.Plotly.Plots.resize(el);
      }
    });
  }

  document.querySelectorAll('.proof-tab').forEach(function (tabBtn) {
    tabBtn.addEventListener('click', function () {
      const targetKey = tabBtn.getAttribute('data-proof');

      document.querySelectorAll('.proof-tab').forEach(function (el) {
        const isActive = el === tabBtn;
        el.classList.toggle('active', isActive);
        el.setAttribute('aria-selected', String(isActive));
      });

      document.querySelectorAll('.proof-panel').forEach(function (panel) {
        const match = panel.id === 'proof-' + targetKey;
        panel.classList.toggle('active', match);
        panel.hidden = !match;
      });

      if (targetKey === 'ipynb') {
        ensureInlineTreemap();
      }
    });
  });

  const COUNTRY_CHARTS = {
    treemap: {
      captionHtml:
        '<strong>Output Aktual Sel 8 (.ipynb)</strong> — Treemap interaktif <em>Distribusi Kasus COVID-19 Berdasarkan Wilayah &amp; Negara</em> (klik area wilayah untuk zoom).',
    },
    log: {
      src: 'assets/bukti/colab-negara-log.png',
      alt: 'Grafik Kasus Terkonfirmasi per Negara di Western Pacific (Skala Logaritmik) dari file Pyton (pengolahan data).ipynb',
      zoomCaption:
        'Output Aktual Sel 6 (.ipynb): Kasus Terkonfirmasi per Negara di Western Pacific (Skala Logaritmik).',
      captionHtml:
        '<strong>Output Aktual Sel 6 (.ipynb)</strong> — Grafik kasus terkonfirmasi per negara wilayah <em>Western Pacific</em> (skala logaritmik).',
    },
    sea: {
      src: 'assets/bukti/colab-negara-sea.png',
      alt: 'Grafik Jumlah Kasus Terkonfirmasi di Seluruh Negara (South-East Asia) dari file Pyton (pengolahan data).ipynb',
      zoomCaption:
        'Output Aktual Sel 5 (.ipynb): Jumlah Kasus Terkonfirmasi di Seluruh Negara (South-East Asia).',
      captionHtml:
        '<strong>Output Aktual Sel 5 (.ipynb)</strong> — Grafik jumlah kasus terkonfirmasi per negara wilayah <em>South-East Asia</em>.',
    },
  };

  const treemapPanel = document.getElementById('treemapPanel');
  const treemapExpandBtn = document.getElementById('treemapExpandBtn');
  const treemapModal = document.getElementById('treemapModal');
  const treemapModalClose = document.getElementById('treemapModalClose');
  const countryChartImg = document.getElementById('countryChartImg');
  const countryChartZoomBtn = document.getElementById('countryChartZoomBtn');
  const countryChartCaption = document.getElementById('countryChartCaption');

  document.querySelectorAll('.country-pill').forEach(function (pill) {
    pill.addEventListener('click', function () {
      const key = pill.getAttribute('data-country-chart');
      const chart = COUNTRY_CHARTS[key];
      if (!chart) return;

      document.querySelectorAll('.country-pill').forEach(function (el) {
        const active = el === pill;
        el.classList.toggle('active', active);
        el.setAttribute('aria-selected', String(active));
      });

      if (key === 'treemap') {
        if (treemapPanel) treemapPanel.hidden = false;
        if (countryChartZoomBtn) countryChartZoomBtn.hidden = true;
        ensureInlineTreemap();
      } else {
        if (treemapPanel) treemapPanel.hidden = true;
        if (countryChartZoomBtn) {
          countryChartZoomBtn.hidden = false;
          countryChartZoomBtn.setAttribute('data-img', chart.src);
          countryChartZoomBtn.setAttribute('data-caption', chart.zoomCaption);
        }
        if (countryChartImg) {
          countryChartImg.src = chart.src;
          countryChartImg.alt = chart.alt;
        }
      }

      if (countryChartCaption) {
        countryChartCaption.innerHTML = chart.captionHtml;
      }
    });
  });

  function openTreemapModal(triggerEl) {
    if (!treemapModal) return;
    lastFocusedTrigger = triggerEl || null;
    treemapModal.hidden = false;
    document.body.classList.add('modal-open');
    window.requestAnimationFrame(function () {
      renderPlotlyTreemap('treemapModalChart', 540);
    });
    if (treemapModalClose) treemapModalClose.focus();
  }

  function closeTreemapModal() {
    if (!treemapModal || treemapModal.hidden) return;
    treemapModal.hidden = true;
    if ((!modal || modal.hidden) && (!lightbox || lightbox.hidden)) {
      document.body.classList.remove('modal-open');
    }
    if (lastFocusedTrigger && typeof lastFocusedTrigger.focus === 'function') {
      lastFocusedTrigger.focus();
    }
  }

  if (treemapExpandBtn) {
    treemapExpandBtn.addEventListener('click', function () {
      openTreemapModal(treemapExpandBtn);
    });
  }
  if (treemapModalClose) {
    treemapModalClose.addEventListener('click', closeTreemapModal);
  }
  if (treemapModal) {
    treemapModal.addEventListener('click', function (event) {
      if (event.target === treemapModal) closeTreemapModal();
    });
  }

  /* =====================================================
     5. MODAL DETAIL STUDI KASUS & LIGHTBOX GAMBAR
     ===================================================== */
  const modal = document.getElementById('projectModal');
  const modalCategory = document.getElementById('modalCategory');
  const modalTitle = document.getElementById('modalTitle');
  const modalProblem = document.getElementById('modalProblem');
  const modalSteps = document.getElementById('modalSteps');
  const modalResults = document.getElementById('modalResults');
  const modalEvidence = document.getElementById('modalEvidence');
  const modalTools = document.getElementById('modalTools');
  const modalCloseBtn = document.getElementById('modalClose');
  const modalDoneBtn = document.getElementById('modalDoneBtn');

  const lightbox = document.getElementById('imageLightbox');
  const lightboxImg = document.getElementById('lightboxImg');
  const lightboxCaption = document.getElementById('lightboxCaption');
  const lightboxCloseBtn = document.getElementById('lightboxClose');

  let lastFocusedTrigger = null;

  function renderListItems(targetEl, items) {
    targetEl.innerHTML = '';
    items.forEach(function (text) {
      const li = document.createElement('li');
      li.textContent = text;
      targetEl.appendChild(li);
    });
  }

  function openProjectModal(projectId, triggerEl) {
    const project = PROJECT_DETAILS[projectId];
    if (!project || !modal) return;

    lastFocusedTrigger = triggerEl || null;
    modalCategory.textContent = project.category;
    modalTitle.textContent = project.title;
    modalProblem.textContent = project.problem;
    renderListItems(modalSteps, project.steps);
    renderListItems(modalResults, project.results);

    modalEvidence.innerHTML = '';
    if (Array.isArray(project.evidence)) {
      project.evidence.forEach(function (ev) {
        const box = document.createElement('div');
        box.className = 'modal-evidence-item';

        const img = document.createElement('img');
        img.src = ev.src;
        img.alt = ev.caption;

        const cap = document.createElement('p');
        cap.textContent = ev.caption;

        box.appendChild(img);
        box.appendChild(cap);
        modalEvidence.appendChild(box);
      });
    }

    modalTools.innerHTML = '';
    project.tools.forEach(function (tool) {
      const span = document.createElement('span');
      span.textContent = tool;
      modalTools.appendChild(span);
    });

    modal.hidden = false;
    document.body.classList.add('modal-open');
    modalCloseBtn.focus();
  }

  function closeProjectModal() {
    if (!modal || modal.hidden) return;
    modal.hidden = true;
    if (!lightbox || lightbox.hidden) {
      document.body.classList.remove('modal-open');
    }
    if (lastFocusedTrigger && typeof lastFocusedTrigger.focus === 'function') {
      lastFocusedTrigger.focus();
    }
  }

  function openLightbox(imgSrc, caption, triggerEl) {
    if (!lightbox || !lightboxImg) return;
    lastFocusedTrigger = triggerEl || null;
    lightboxImg.src = imgSrc;
    lightboxImg.alt = caption || 'Pratinjau bukti kerja';
    if (lightboxCaption) lightboxCaption.textContent = caption || '';
    lightbox.hidden = false;
    document.body.classList.add('modal-open');
    if (lightboxCloseBtn) lightboxCloseBtn.focus();
  }

  function closeLightbox() {
    if (!lightbox || lightbox.hidden) return;
    lightbox.hidden = true;
    if (!modal || modal.hidden) {
      document.body.classList.remove('modal-open');
    }
    if (lastFocusedTrigger && typeof lastFocusedTrigger.focus === 'function') {
      lastFocusedTrigger.focus();
    }
  }

  document.querySelectorAll('.open-project-modal').forEach(function (btn) {
    btn.addEventListener('click', function () {
      openProjectModal(btn.getAttribute('data-project-id'), btn);
    });
  });

  document.querySelectorAll('.evidence-zoom-btn').forEach(function (btn) {
    btn.addEventListener('click', function () {
      openLightbox(
        btn.getAttribute('data-img'),
        btn.getAttribute('data-caption'),
        btn
      );
    });
  });

  if (modalCloseBtn) modalCloseBtn.addEventListener('click', closeProjectModal);
  if (modalDoneBtn) modalDoneBtn.addEventListener('click', closeProjectModal);
  if (lightboxCloseBtn) lightboxCloseBtn.addEventListener('click', closeLightbox);

  if (modal) {
    modal.addEventListener('click', function (event) {
      if (event.target === modal) closeProjectModal();
    });
  }

  if (lightbox) {
    lightbox.addEventListener('click', function (event) {
      if (event.target === lightbox) closeLightbox();
    });
  }

  document.addEventListener('keydown', function (event) {
    if (event.key === 'Escape') {
      if (treemapModal && !treemapModal.hidden) {
        closeTreemapModal();
      } else if (lightbox && !lightbox.hidden) {
        closeLightbox();
      } else {
        closeProjectModal();
      }
    }
  });

  /* =====================================================
     6. GRAFIK INTERAKTIF CHART.JS (+ FALLBACK OFFLINE)
     ===================================================== */
  let activeDatasetKey = 'all';
  let activeModeKey = 'percentage';
  let qualityChartInstance = null;

  const statLabel1 = document.getElementById('statLabel1');
  const statLabel2 = document.getElementById('statLabel2');
  const statLabel3 = document.getElementById('statLabel3');
  const statLabel4 = document.getElementById('statLabel4');
  const statQualityBefore = document.getElementById('statQualityBefore');
  const statQualityAfter = document.getElementById('statQualityAfter');
  const statDuplicatesRemoved = document.getElementById('statDuplicatesRemoved');
  const statFormattedFixed = document.getElementById('statFormattedFixed');
  const statReadyRows = document.getElementById('statReadyRows');
  const vizFootnote = document.getElementById('vizFootnote');
  const chartCanvas = document.getElementById('dataQualityChart');
  const chartFallback = document.getElementById('chartFallback');

  function updateSummaryStats(sim) {
    if (sim.labelsStat) {
      if (statLabel1) statLabel1.textContent = sim.labelsStat[0];
      if (statLabel2) statLabel2.textContent = sim.labelsStat[1];
      if (statLabel3) statLabel3.textContent = sim.labelsStat[2];
      if (statLabel4) statLabel4.textContent = sim.labelsStat[3];
    }
    if (statQualityBefore) statQualityBefore.textContent = sim.beforeQuality;
    if (statQualityAfter) statQualityAfter.textContent = sim.afterQuality;
    if (statDuplicatesRemoved) statDuplicatesRemoved.textContent = sim.duplicatesRemoved;
    if (statFormattedFixed) statFormattedFixed.textContent = sim.formattedFixed;
    if (statReadyRows) statReadyRows.textContent = sim.readyRows;
    if (vizFootnote && sim.footnote) vizFootnote.textContent = sim.footnote;
  }

  function renderFallbackBars(labels, beforeValues, afterValues, isPct, beforeLabel, afterLabel) {
    if (!chartFallback || !chartCanvas) return;
    chartCanvas.style.display = 'none';
    chartFallback.hidden = false;
    chartFallback.innerHTML = '';

    const maxVal = isPct ? 100 : Math.max.apply(null, beforeValues.concat(afterValues)) || 1;

    labels.forEach(function (label, idx) {
      const row = document.createElement('div');
      row.style.marginBottom = '14px';

      const title = document.createElement('div');
      title.style.fontSize = '0.85rem';
      title.style.fontWeight = '700';
      title.style.color = '#0B1F3A';
      title.style.marginBottom = '6px';
      title.textContent =
        label +
        ' — ' +
        beforeLabel +
        ': ' +
        beforeValues[idx].toLocaleString('id-ID') +
        (isPct ? '%' : ' baris') +
        ' | ' +
        afterLabel +
        ': ' +
        afterValues[idx].toLocaleString('id-ID') +
        (isPct ? '%' : ' baris');

      const barBefore = document.createElement('div');
      barBefore.style.height = '10px';
      barBefore.style.width = Math.max(4, (beforeValues[idx] / maxVal) * 100) + '%';
      barBefore.style.background = '#94A3B8';
      barBefore.style.borderRadius = '6px';
      barBefore.style.marginBottom = '4px';

      const barAfter = document.createElement('div');
      barAfter.style.height = '10px';
      barAfter.style.width = Math.max(4, (afterValues[idx] / maxVal) * 100) + '%';
      barAfter.style.background = '#0EA5E9';
      barAfter.style.borderRadius = '6px';

      row.appendChild(title);
      row.appendChild(barBefore);
      row.appendChild(barAfter);
      chartFallback.appendChild(row);
    });
  }

  function renderChart() {
    const sim = SIMULATION_DATASETS[activeDatasetKey];
    if (!sim) return;

    updateSummaryStats(sim);

    const isPct = activeModeKey === 'percentage';
    const isBroadcast = activeDatasetKey === 'broadcast';
    const labels = isPct ? sim.percentageLabels : sim.errorLabels;
    const beforeData = isPct ? sim.beforePct : sim.beforeErrors;
    const afterData = isPct ? sim.afterPct : sim.afterErrors;

    const beforeLabel = isBroadcast
      ? isPct
        ? 'CTR (%)'
        : 'Email Terkirim'
      : 'Sebelum Cleaning';

    const afterLabel = isBroadcast
      ? isPct
        ? 'Open Rate (%)'
        : 'Email Open'
      : 'Sesudah Cleaning & Validasi';

    if (typeof window.Chart === 'undefined' || !chartCanvas) {
      renderFallbackBars(labels, beforeData, afterData, isPct, beforeLabel, afterLabel);
      return;
    }

    chartCanvas.style.display = 'block';
    if (chartFallback) chartFallback.hidden = true;

    const config = {
      type: 'bar',
      data: {
        labels: labels,
        datasets: [
          {
            label: beforeLabel,
            data: beforeData,
            backgroundColor: '#94A3B8',
            borderColor: '#64748B',
            borderWidth: 1,
            borderRadius: 8,
            maxBarThickness: 42,
          },
          {
            label: afterLabel,
            data: afterData,
            backgroundColor: isPct ? '#0EA5E9' : '#0B1F3A',
            borderColor: isPct ? '#0284C7' : '#071426',
            borderWidth: 1,
            borderRadius: 8,
            maxBarThickness: 42,
          },
        ],
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        interaction: {
          mode: 'index',
          intersect: false,
        },
        plugins: {
          legend: {
            position: 'top',
            align: 'end',
            labels: {
              usePointStyle: true,
              boxWidth: 10,
              color: '#0B1F3A',
              font: {
                family: "'Inter', sans-serif",
                weight: '600',
                size: 12,
              },
            },
          },
          tooltip: {
            backgroundColor: '#0B1F3A',
            titleColor: '#FFFFFF',
            bodyColor: '#E0F2FE',
            padding: 12,
            cornerRadius: 10,
            callbacks: {
              label: function (ctx) {
                const value = ctx.parsed.y;
                if (isPct) {
                  return ctx.dataset.label + ': ' + value.toFixed(2).replace('.', ',') + '%';
                }
                return ctx.dataset.label + ': ' + value.toLocaleString('id-ID') + ' baris';
              },
            },
          },
        },
        scales: {
          x: {
            grid: { display: false },
            ticks: {
              color: '#334155',
              font: {
                family: "'Inter', sans-serif",
                weight: '600',
                size: 11,
              },
            },
          },
          y: {
            beginAtZero: true,
            suggestedMax: isPct && !isBroadcast ? 105 : undefined,
            grid: {
              color: '#E2E8F0',
            },
            ticks: {
              color: '#475569',
              callback: function (val) {
                return isPct ? val + '%' : Number(val).toLocaleString('id-ID');
              },
            },
          },
        },
      },
    };

    if (qualityChartInstance) {
      qualityChartInstance.data = config.data;
      qualityChartInstance.options = config.options;
      qualityChartInstance.update();
    } else {
      qualityChartInstance = new window.Chart(chartCanvas, config);
    }
  }

  document.querySelectorAll('.filter-pill').forEach(function (btn) {
    btn.addEventListener('click', function () {
      activeDatasetKey = btn.getAttribute('data-dataset');
      document.querySelectorAll('.filter-pill').forEach(function (el) {
        const active = el === btn;
        el.classList.toggle('active', active);
        el.setAttribute('aria-selected', String(active));
      });
      renderChart();
    });
  });

  document.querySelectorAll('.mode-pill').forEach(function (btn) {
    btn.addEventListener('click', function () {
      activeModeKey = btn.getAttribute('data-mode');
      document.querySelectorAll('.mode-pill').forEach(function (el) {
        const active = el === btn;
        el.classList.toggle('active', active);
        el.setAttribute('aria-selected', String(active));
      });
      renderChart();
    });
  });

  window.addEventListener('DOMContentLoaded', renderChart);
})();
