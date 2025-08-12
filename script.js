// script.js
// Yüklenince Excel'ten veri çeker, filtre uygular, gauge'ları ve iki grafiği (haftalık line, vardiya stacked bar) çizer.

let gaugeUretim = null;
let gaugeHurda = null;
let gaugeDurus = null;
let lineChart = null;
let stackedBarChart = null;
let parsedData = []; // tüm veri
const EXCEL_FILE = "UretimVerisi.xlsx";

// Seçilen filtre değerlerini saklamak için global obje
const selectedFilters = {
    hat: [],
    operasyon: [],
    makine: [],
    vardiya: []
};

// Helper: Excel seri -> Date (UTC)
function excelSerialToDate(serial) {
    const utc_days = Math.floor(serial - 25569);
    const utc_value = utc_days * 86400 * 1000;
    const date_info = new Date(utc_value);
    return new Date(date_info.getFullYear(), date_info.getMonth(), date_info.getDate());
}

// Helper: string dd.mm.yyyy veya d.m.yyyy -> Date
function parseDateFromString(s) {
    if (!s && s !== 0) return null;
    if (s instanceof Date) return s;
    const str = String(s).trim();
    if (!isNaN(Date.parse(str)) && /\d{4}/.test(str)) {
        const d = new Date(str);
        if (!isNaN(d)) return d;
    }
    const parts = str.split(/[.\-/]/).map(p => p.trim()).filter(Boolean);
    if (parts.length >= 3) {
        let day = parseInt(parts[0], 10);
        let month = parseInt(parts[1], 10);
        let year = parseInt(parts[2], 10);
        if (isNaN(day) || isNaN(month) || isNaN(year)) return null;
        if (year < 100) year += 2000;
        return new Date(year, month - 1, day);
    }
    const parsed = Date.parse(str);
    return isNaN(parsed) ? null : new Date(str);
}

function formatDDMM(date) {
    const d = date.getDate().toString().padStart(2, "0");
    const m = (date.getMonth() + 1).toString().padStart(2, "0");
    return `${d}.${m}`;
}

function formatYYYYMMDD(date) {
    return date.toISOString().slice(0, 10);
}

function isSameDay(a, b) {
    return a && b &&
        a.getFullYear() === b.getFullYear() &&
        a.getMonth() === b.getMonth() &&
        a.getDate() === b.getDate();
}

// Renk eşleme: performans yüzdesine göre
function perfColor(percent) {
    if (percent >= 100) return "#2ecc71";
    if (percent >= 80) return "#f1c40f";
    return "#e74c3c";
}

// Gauge oluşturucu
function createGauge(ctx, percentValue, centerLines = [], maxGauge = 100) {
    const val = Math.max(0, Math.min(percentValue, maxGauge));
    const rest = Math.max(0, maxGauge - val);
    const color = perfColor(percentValue);

    // Dark mode için yazı rengi
    const isDark = document.body.classList.contains("dark-mode");
    const textColor = isDark ? "#e0e0e0" : "#333";

    const cfg = {
        type: "doughnut",
        data: {
            datasets: [{
                data: [val, rest],
                backgroundColor: [color, "#eee"],
                borderWidth: 0
            }]
        },
        options: {
            cutout: "70%",
            rotation: -90,
            circumference: 180,
            responsive: true,
            maintainAspectRatio: true,
            plugins: {
                legend: { display: false },
                tooltip: { enabled: false }
            }
        },
        plugins: [{
            id: "centerText",
            afterDraw(chart) {
                const { ctx, chartArea } = chart;
                ctx.save();
                const cx = (chartArea.left + chartArea.right) / 2;
                const cy = (chartArea.top + chartArea.bottom) / 2 + 10;
                ctx.font = "700 20px 'Segoe UI', Arial";
                ctx.fillStyle = color;
                ctx.textAlign = "center";
                ctx.textBaseline = "middle";
                ctx.fillText(Math.round(percentValue) + "%", cx, cy - 8);
                ctx.font = "400 12px 'Segoe UI', Arial";
                ctx.fillStyle = textColor; // <-- Burada değişti!
                if (centerLines && centerLines.length > 0) {
                    ctx.fillText(centerLines[0] || "", cx, cy + 14);
                }
                if (centerLines && centerLines.length > 1) {
                    ctx.fillText(centerLines[1] || "", cx, cy + 30);
                }
                ctx.restore();
            }
        }]
    };
    return new Chart(ctx, cfg);
}

// Veri yükle
async function loadExcelData() {
    try {
        const res = await fetch(EXCEL_FILE);
        if (!res.ok) throw new Error("Excel dosyası alınamadı: " + res.status);
        const arrayBuffer = await res.arrayBuffer();
        const wb = XLSX.read(arrayBuffer, { type: "array" });
        const sheetName = wb.SheetNames[0];
        const raw = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { defval: null });

        parsedData = raw.map(row => {
            const tarihRaw = row["Tarih"];
            const dateObj = (typeof tarihRaw === "number")
                ? excelSerialToDate(tarihRaw)
                : parseDateFromString(tarihRaw);

            const hat = row["Hat"] ?? row["Hat " ] ?? String(row["Hat"] ?? "");
            const operasyon = row["Operasyon"] ?? "";
            const makine = row["Makine"] ?? "";
            const vardiyaRaw = row["Vardiya"];
            const vardiya = vardiyaRaw === null || vardiyaRaw === undefined ? null : String(vardiyaRaw);

            const uretim = row["Üretim"] != null && row["Üretim"] !== "" ? Number(row["Üretim"]) : 0;
            const hedef = row["Hedef"] != null && row["Hedef"] !== "" ? Number(row["Hedef"]) : 0;
            const fire = row["Fire"] != null && row["Fire"] !== "" ? Number(row["Fire"]) : 0;
            const hedefDurus = row["Hedef Duruş"] != null && row["Hedef Duruş"] !== "" ? Number(row["Hedef Duruş"]) : 0;
            let durusRaw = row["Duruş (saat)"];
            if (typeof durusRaw === "string") durusRaw = durusRaw.replace(",", ".");
            const durus = durusRaw != null && durusRaw !== "" ? parseFloat(durusRaw) : 0;

            return {
                _dateObj: dateObj,
                _dateKey: dateObj ? formatYYYYMMDD(dateObj) : null,
                hat,
                operasyon,
                makine,
                vardiya,
                uretim: isNaN(uretim) ? 0 : uretim,
                hedef: isNaN(hedef) ? 0 : hedef,
                fire: isNaN(fire) ? 0 : fire,
                durus: isNaN(durus) ? 0 : durus,
                hedefDurus: isNaN(hedefDurus) ? 0 : hedefDurus
            };
        }).filter(r => r._dateObj !== null);
        
        populateFilterMenu("hatFilter", "hat");
        populateFilterMenu("operasyonFilter", "operasyon");
        populateFilterMenu("makineFilter", "makine");
        populateFilterMenu("vardiyaFilter", "vardiya");

        setDateInputsFromData();
        applyFiltersAndRender();
    } catch (err) {
        console.error(err);
        alert("Veri yükleme hatası: " + err.message);
    }
}

// Filtre menüsünü dinamik olarak doldurma ve olayları yönetme
function populateFilterMenu(filterId, dataKey) {
    const filterBtn = document.getElementById(filterId);
    const filterMenu = filterBtn.nextElementSibling;

    // Filtre menüsünü açma
    filterBtn.addEventListener('click', (e) => {
        e.stopPropagation();
        const isVisible = filterMenu.style.display === 'block';
        document.querySelectorAll('.filter-dropdown-menu').forEach(menu => menu.style.display = 'none');
        if (!isVisible) {
            const rect = filterBtn.getBoundingClientRect();
            filterMenu.style.top = `${rect.bottom + window.scrollY}px`;
            filterMenu.style.left = `${rect.left + window.scrollX}px`;
            filterMenu.style.display = 'block';
            updateFilterOptions(filterId, dataKey); // Menü açıldığında seçenekleri güncelle
        }
    });

    const searchInput = filterMenu.querySelector('.filter-search-input');
    searchInput.addEventListener('input', () => {
        const searchTerm = searchInput.value.toLowerCase();
        filterMenu.querySelectorAll('.filter-options label').forEach(label => {
            const itemText = label.textContent.toLowerCase();
            label.style.display = itemText.includes(searchTerm) ? 'flex' : 'none';
        });
    });

    filterMenu.querySelector('.filter-apply-btn').addEventListener('click', () => {
        const checkedValues = Array.from(filterMenu.querySelectorAll('input:checked:not(.select-all)'))
                                 .map(cb => cb.value);
        selectedFilters[dataKey] = checkedValues;
        filterMenu.style.display = 'none';
        updateFilterButtonText(filterId, checkedValues);
        applyFiltersAndRender();
    });

    document.addEventListener('click', (e) => {
        if (!filterMenu.contains(e.target) && !filterBtn.contains(e.target)) {
            filterMenu.style.display = 'none';
        }
    });
}

function updateFilterOptions(filterId, dataKey) {
    const filterMenu = document.getElementById(filterId).nextElementSibling;
    const filterList = filterMenu.querySelector('.filter-options');
    filterList.innerHTML = '';

    const currentFilteredData = getFilteredData(dataKey);
    const allItems = [...new Set(currentFilteredData.map(r => String(r[dataKey])))].filter(Boolean).sort();
    
    // "Tümü" seçeneği
    const selectAllLabel = document.createElement('label');
    const allChecked = selectedFilters[dataKey].length === 0 || allItems.every(item => selectedFilters[dataKey].includes(item));
    selectAllLabel.innerHTML = `<input type="checkbox" class="select-all" ${allChecked ? 'checked' : ''}> Tümü`;
    filterList.appendChild(selectAllLabel);

    // Diğer seçenekler
    allItems.forEach(item => {
        const label = document.createElement('label');
        const isChecked = selectedFilters[dataKey].length === 0 || selectedFilters[dataKey].includes(item);
        label.innerHTML = `<input type="checkbox" value="${item}" ${isChecked ? 'checked' : ''}> ${item}`;
        filterList.appendChild(label);
    });

    // Olay Dinleyicileri
    const selectAllCheckbox = filterMenu.querySelector('.select-all');
    selectAllCheckbox.addEventListener('change', () => {
        const isChecked = selectAllCheckbox.checked;
        filterList.querySelectorAll('label:not(:first-child) input').forEach(cb => {
            cb.checked = isChecked;
        });
    });

    filterList.querySelectorAll('label:not(:first-child) input').forEach(cb => {
        cb.addEventListener('change', () => {
            const allItemsChecked = Array.from(filterList.querySelectorAll('label:not(:first-child) input')).every(c => c.checked);
            selectAllCheckbox.checked = allItemsChecked;
        });
    });
}


// Filtre butonu metnini seçilen değerlere göre güncelle
function updateFilterButtonText(filterId, values) {
    const filterBtn = document.getElementById(filterId);
    if (values.length === 0) {
        filterBtn.querySelector('span').textContent = 'Tümü';
    } else if (values.length === 1) {
        filterBtn.querySelector('span').textContent = values[0];
    } else {
        filterBtn.querySelector('span').textContent = `${values.length} öğe seçildi`;
    }
}

function getFilteredData(excludeKey = null) {
    const startVal = document.getElementById("startDate").value;
    const endVal = document.getElementById("endDate").value;
    const start = startVal ? new Date(startVal + "T00:00:00") : null;
    const end = endVal ? new Date(endVal + "T23:59:59") : null;

    return parsedData.filter(r => {
        if (!r._dateObj) return false;

        const hatSelected = excludeKey === "hat" || selectedFilters.hat.length === 0 || selectedFilters.hat.includes(String(r.hat));
        const operasyonSelected = excludeKey === "operasyon" || selectedFilters.operasyon.length === 0 || selectedFilters.operasyon.includes(String(r.operasyon));
        const makineSelected = excludeKey === "makine" || selectedFilters.makine.length === 0 || selectedFilters.makine.includes(String(r.makine));
        const vardiyaSelected = excludeKey === "vardiya" || selectedFilters.vardiya.length === 0 || selectedFilters.vardiya.includes(String(r.vardiya));

        if (!hatSelected || !operasyonSelected || !makineSelected || !vardiyaSelected) {
            return false;
        }

        if (start && r._dateObj < start) return false;
        if (end && r._dateObj > end) return false;
        return true;
    });
}

function setDateInputsFromData() {
    if (!parsedData.length) return;

    // Veri setindeki tüm tarihleri al
    const dates = parsedData.map(r => r._dateObj.getTime());

    // Verideki en son (en yeni) tarihi bul
    const maxDate = new Date(Math.max(...dates));

    // Başlangıç tarihi için en son tarihten bir gün öncesini hesapla
    const startDate = new Date(maxDate);
    startDate.setDate(maxDate.getDate());

    // Bitiş tarihi en son tarihin kendisi olacak
    const endDate = maxDate;

    // İlgili input alanlarına formatlanmış tarihleri ata
    document.getElementById("startDate").value = formatYYYYMMDD(startDate);
    document.getElementById("endDate").value = formatYYYYMMDD(endDate);
}

function getMonday(d) {
    const date = new Date(d);
    const day = date.getDay();
    const diff = date.getDate() - day + (day === 0 ? -6 : 1);
    return new Date(date.setDate(diff));
}

function buildWeekDates(refEndDate) {
    const monday = getMonday(refEndDate);
    const dates = [];
    for (let i = 0; i < 7; i++) {
        const dd = new Date(monday.getFullYear(), monday.getMonth(), monday.getDate() + i);
        dates.push(dd);
    }
    return dates;
}

// script.js dosyanızdaki bu fonksiyonu aşağıdakiyle değiştirin

function applyFiltersAndRender() {
    const filtered = getFilteredData();
    updateLastRefresh();
    updateFilterOptions("hatFilter", "hat");
    updateFilterOptions("operasyonFilter", "operasyon");
    updateFilterOptions("makineFilter", "makine");
    updateFilterOptions("vardiyaFilter", "vardiya");

    const chartColors = getChartColors();

    if (filtered.length > 0) {
        // ---- DEĞİŞİKLİK BURADA BAŞLIYOR ----

        // maxTime ve lastDate, haftalık grafiklerin referans alması için kalmalı.
        const maxTime = Math.max(...filtered.map(r => r._dateObj.getTime()));
        const lastDate = new Date(maxTime);
        
        // 'lastDayRows' ile yapılan ara filtreleme kaldırıldı.
        // Artık tüm hesaplamalar, tarih aralığının tamamını içeren 'filtered' dizisi üzerinden yapılacak.
        const sumUretim = filtered.reduce((s, r) => s + (r.uretim || 0), 0);
        const sumHedef = filtered.reduce((s, r) => s + (r.hedef || 0), 0);
        const sumFire = filtered.reduce((s, r) => s + (r.fire || 0), 0);
        // Duruş saat cinsinden olduğu için reduce işlemi aynı kalabilir.
        const sumDurus = filtered.reduce((s, r) => s + (r.durus/60 || 0), 0); 
        const sumHedefDurus = filtered.reduce((s, r) => s + (r.hedefDurus/60 || 0), 0);

        // ---- DEĞİŞİKLİK BURADA BİTİYOR ----

        const productionPerf = sumHedef > 0 ? (sumUretim / sumHedef) * 100 : 0;
        const firePercent = (sumUretim + sumFire) > 0 ? (sumFire / (sumUretim + sumFire)) * 100 : 0; // Fire oranını toplam parça üzerinden hesaplamak daha doğru olabilir
        const targetFirePercent = 10;
        let hurdaPerf = firePercent > 0 ? (targetFirePercent / firePercent) * 100 : 200;
        if (!isFinite(hurdaPerf)) hurdaPerf = 100;
        hurdaPerf = Math.max(0, Math.min(hurdaPerf, 100));       
        
        let durusPerf = sumDurus > 0 ? (sumHedefDurus / sumDurus) * 100 : 200;
        if (!isFinite(durusPerf)) durusPerf = 100;
        durusPerf = Math.max(0, Math.min(durusPerf, 100));

        document.getElementById("uretimGercek").textContent = sumUretim.toLocaleString();
        document.getElementById("uretimHedef").textContent = sumHedef.toLocaleString();
        document.getElementById("hurdaGercek").textContent = firePercent.toFixed(2) + "%";
        document.getElementById("hurdaHedef").textContent = targetFirePercent.toFixed(2);
        document.getElementById("durusGercek").textContent = sumDurus.toFixed(2);
        document.getElementById("durusHedef").textContent = sumHedefDurus.toFixed(2);

        const ctxU = document.getElementById("gaugeUretim").getContext("2d");
        const ctxH = document.getElementById("gaugeHurda").getContext("2d");
        const ctxD = document.getElementById("gaugeDurus").getContext("2d");
        if (gaugeUretim) gaugeUretim.destroy();
        if (gaugeHurda) gaugeHurda.destroy();
        if (gaugeDurus) gaugeDurus.destroy();
        gaugeUretim = createGauge(ctxU, productionPerf, [`Gerçek: ${sumUretim.toLocaleString()}`, `Hedef: ${sumHedef.toLocaleString()}`], 100);
        gaugeHurda = createGauge(ctxH, hurdaPerf, [`Gerç: ${firePercent.toFixed(2)}%`, `Hedef: ${targetFirePercent}%`], 100);
        gaugeDurus = createGauge(ctxD, durusPerf, [`Gerç: ${sumDurus.toFixed(2)} sa`, `Max: ${sumHedefDurus.toFixed(2)} sa`], 100);

        // Haftalık grafikler için referans bitiş tarihi, seçilen son tarih olmaya devam edecek.
        // Bu davranış doğru olduğu için burayı değiştirmiyoruz.
        const endInputVal = document.getElementById("endDate").value;
        const endRef = endInputVal ? new Date(endInputVal + "T00:00:00") : lastDate;
        const weekDates = buildWeekDates(endRef);
        const labels = weekDates.map(d => formatDDMM(d));
        const dailyProduction = weekDates.map(d => {
            const rows = filtered.filter(r => isSameDay(r._dateObj, d));
            return rows.reduce((s, r) => s + (r.uretim || 0), 0);
        });
        const dailyTarget = weekDates.map(d => {
            const rows = filtered.filter(r => isSameDay(r._dateObj, d));
            return rows.reduce((s, r) => s + (r.hedef || 0), 0);
        });
        const vardiya1 = weekDates.map(d => filtered.filter(r => isSameDay(r._dateObj, d) && String(r.vardiya) === "1").reduce((s, r) => s + (r.uretim || 0), 0));
        const vardiya2 = weekDates.map(d => filtered.filter(r => isSameDay(r._dateObj, d) && String(r.vardiya) === "2").reduce((s, r) => s + (r.uretim || 0), 0));
        const vardiya3 = weekDates.map(d => filtered.filter(r => isSameDay(r._dateObj, d) && String(r.vardiya) === "3").reduce((s, r) => s + (r.uretim || 0), 0));

        const ctxLine = document.getElementById("lineChart").getContext("2d");
        if (lineChart) lineChart.destroy();
        lineChart = new Chart(ctxLine, {
            type: "line",
            data: { 
              labels, 
              datasets: [
                { label: "Gerçekleşen", data: dailyProduction, borderColor: chartColors.line, backgroundColor: chartColors.lineBg, tension: 0.3, fill: true, pointRadius: 4 }, 
                { label: "Hedef", data: dailyTarget, borderColor: chartColors.target, backgroundColor: chartColors.targetBg, borderDash: [6, 4], tension: 0.3, fill: false, pointRadius: 0 }
              ] 
            },
            options: { 
              responsive: true, 
              maintainAspectRatio: false, 
              plugins: { legend: { position: "top", labels: { color: chartColors.axis } } }, 
              scales: { 
                x: { title: { display: true, text: "Gün (Pzt-Paz)", color: chartColors.axis }, ticks: { color: chartColors.axis } }, 
                y: { title: { display: true, text: "Adet", color: chartColors.axis }, beginAtZero: true, ticks: { color: chartColors.axis } } 
              } 
            }
        });
        const ctxStack = document.getElementById("stackedBarChart").getContext("2d");
        if (stackedBarChart) stackedBarChart.destroy();
        stackedBarChart = new Chart(ctxStack, {
            type: "bar",
            data: { 
              labels, 
              datasets: [
                { label: "Vardiya 1", data: vardiya1, backgroundColor: chartColors.vardiya1 }, 
                { label: "Vardiya 2", data: vardiya2, backgroundColor: chartColors.vardiya2 }, 
                { label: "Vardiya 3", data: vardiya3, backgroundColor: chartColors.vardiya3 }
              ] 
            },
            options: { 
              responsive: true, 
              maintainAspectRatio: false, 
              plugins: { legend: { position: "top", labels: { color: chartColors.axis } } }, 
              scales: { 
                x: { stacked: true, title: { display: true, text: "Gün", color: chartColors.axis }, ticks: { color: chartColors.axis } }, 
                y: { stacked: true, title: { display: true, text: "Adet", color: chartColors.axis }, beginAtZero: true, ticks: { color: chartColors.axis } } 
              } 
            }
        });
    } else {
        updateKPIsEmpty();
        destroyAllCharts();
    }
}

function updateKPIsEmpty() {
    document.getElementById("uretimGercek").textContent = "-";
    document.getElementById("uretimHedef").textContent = "-";
    document.getElementById("hurdaGercek").textContent = "-";
    document.getElementById("hurdaHedef").textContent = "10";
    document.getElementById("durusGercek").textContent = "-";
    document.getElementById("durusHedef").textContent = "3";
}

function destroyAllCharts() {
    if (gaugeUretim) { gaugeUretim.destroy(); gaugeUretim = null; }
    if (gaugeHurda) { gaugeHurda.destroy(); gaugeHurda = null; }
    if (gaugeDurus) { gaugeDurus.destroy(); gaugeDurus = null; }
    if (lineChart) { lineChart.destroy(); lineChart = null; }
    if (stackedBarChart) { stackedBarChart.destroy(); stackedBarChart = null; }
}

function updateLastRefresh() {
    const now = new Date();
    const day = String(now.getDate()).padStart(2, '0');
    const monthNames = ['Ocak', 'Şubat', 'Mart', 'Nisan', 'Mayıs', 'Haziran', 'Temmuz', 'Ağustos', 'Eylül', 'Ekim', 'Kasım', 'Aralık'];
    const monthName = monthNames[now.getMonth()];
    const year = now.getFullYear();
    const hh = String(now.getHours()).padStart(2, '0');
    const mm = String(now.getMinutes()).padStart(2, '0');
    const ss = String(now.getSeconds()).padStart(2, '0');
    const el = document.getElementById('lastRefresh');
    if (el) el.textContent = `Son Yenileme: ${day} ${monthName} ${year} ${hh}:${mm}:${ss}`;
}

// DİL DESTEK VERİSİ
const LANGS = {
  tr: {
    panelTitle: "Üretim Takip Paneli",
    lastRefresh: "Son güncelleme",
    labelStartDate: "Başlangıç Tarihi",
    labelEndDate: "Bitiş Tarihi",
    labelHat: "Hat",
    labelOperasyon: "Operasyon",
    labelMakine: "Makine",
    labelVardiya: "Vardiya",
    filterAll: "Tümü",
    filterSearch: "Ara...",
    filterApply: "Uygula",
    btnFilter: "Filtrele",
    kpiTitleUretim: "Üretim Performansı",
    kpiTitleHurda: "Hurda Oranı",
    kpiTitleDurus: "Duruş Süresi",
    labelUretimGercek: "Gerçekleşen:",
    labelUretimHedef: "Hedef:",
    labelHurdaGercek: "Gerçekleşen:",
    labelHurdaHedef: "Hedef:",
    labelDurusGercek: "Gerçekleşen:",
    labelDurusHedef: "Max:",
    chartTitleLine: "Haftalık Üretim Takibi",
    chartTitleBar: "Vardiya Üretim Detayı",
    darkMode: "🌙 Dark Mode",
    lightMode: "☀️ Light Mode"
  },
  en: {
    panelTitle: "Production Dashboard",
    lastRefresh: "Last refresh",
    labelStartDate: "Start Date",
    labelEndDate: "End Date",
    labelHat: "Line",
    labelOperasyon: "Operation",
    labelMakine: "Machine",
    labelVardiya: "Shift",
    filterAll: "All",
    filterSearch: "Search...",
    filterApply: "Apply",
    btnFilter: "Filter",
    kpiTitleUretim: "Production Performance",
    kpiTitleHurda: "Scrap Ratio",
    kpiTitleDurus: "Downtime",
    labelUretimGercek: "Actual:",
    labelUretimHedef: "Target:",
    labelHurdaGercek: "Actual:",
    labelHurdaHedef: "Target:",
    labelDurusGercek: "Actual:",
    labelDurusHedef: "Max:",
    chartTitleLine: "Weekly Production",
    chartTitleBar: "Shift Production Detail",
    darkMode: "🌙 Dark Mode",
    lightMode: "☀️ Light Mode"
  }
};

let currentLang = "tr";

// DİLİ UYGULA
function applyLanguage(lang) {
  const t = LANGS[lang];
  document.getElementById("panelTitle").textContent = t.panelTitle;
  document.getElementById("labelStartDate").textContent = t.labelStartDate;
  document.getElementById("labelEndDate").textContent = t.labelEndDate;
  document.getElementById("labelHat").textContent = t.labelHat;
  document.getElementById("labelOperasyon").textContent = t.labelOperasyon;
  document.getElementById("labelMakine").textContent = t.labelMakine;
  document.getElementById("labelVardiya").textContent = t.labelVardiya;
  document.getElementById("applyFilterBtn").textContent = t.btnFilter;
  document.getElementById("kpiTitleUretim").textContent = t.kpiTitleUretim;
  document.getElementById("kpiTitleHurda").textContent = t.kpiTitleHurda;
  document.getElementById("kpiTitleDurus").textContent = t.kpiTitleDurus;
  document.getElementById("labelUretimGercek").childNodes[0].textContent = t.labelUretimGercek + " ";
  document.getElementById("labelUretimHedef").childNodes[0].textContent = t.labelUretimHedef + " ";
  document.getElementById("labelHurdaGercek").childNodes[0].textContent = t.labelHurdaGercek + " ";
  document.getElementById("labelHurdaHedef").childNodes[0].textContent = t.labelHurdaHedef + " ";
  document.getElementById("labelDurusGercek").childNodes[0].textContent = t.labelDurusGercek + " ";
  document.getElementById("labelDurusHedef").childNodes[0].textContent = t.labelDurusHedef + " ";
  document.getElementById("chartTitleLine").textContent = t.chartTitleLine;
  document.getElementById("chartTitleBar").textContent = t.chartTitleBar;

  // Filtre dropdown placeholder ve butonları
  document.querySelectorAll(".filter-search-input").forEach(el => el.placeholder = t.filterSearch);
  document.querySelectorAll(".filter-apply-btn").forEach(el => el.textContent = t.filterApply);
  document.querySelectorAll(".filter-button span").forEach(el => el.textContent = t.filterAll);

  // Dil butonları aktiflik
  document.getElementById("langTrBtn").classList.toggle("active", lang === "tr");
  document.getElementById("langEnBtn").classList.toggle("active", lang === "en");
}

// TEMA DEĞİŞTİR
function toggleTheme() {
  document.body.classList.toggle("dark-mode");
  const icon = document.getElementById("themeIcon");
  if (document.body.classList.contains("dark-mode")) {
    icon.className = "bi bi-sun";
  } else {
    icon.className = "bi bi-moon";
  }
  applyLanguage(currentLang);
  applyFiltersAndRender();
}

document.addEventListener("DOMContentLoaded", () => {
  document.getElementById("langTrBtn").addEventListener("click", () => {
    currentLang = "tr";
    applyLanguage(currentLang);
  });
  document.getElementById("langEnBtn").addEventListener("click", () => {
    currentLang = "en";
    applyLanguage(currentLang);
  });
  document.getElementById("themeToggleBtn").addEventListener("click", toggleTheme);
  applyLanguage(currentLang);
  document.getElementById("themeIcon").className = "bi bi-moon";
});

// Chart.js renklerini dark mode'a göre ayarla
function getChartColors() {
  if (document.body.classList.contains("dark-mode")) {
    return {
      line: "#00bfff",
      lineBg: "rgba(0,191,255,0.15)",
      target: "#2ecc71",
      targetBg: "rgba(46,204,113,0.08)",
      vardiya1: "#2980b9",
      vardiya2: "#f1c40f",
      vardiya3: "#e67e22",
      axis: "#e0e0e0"
    };
  } else {
    return {
      line: "#3498db",
      lineBg: "rgba(52,152,219,0.15)",
      target: "#2ecc71",
      targetBg: "rgba(46,204,113,0.08)",
      vardiya1: "#2980b9",
      vardiya2: "#f1c40f",
      vardiya3: "#e67e22",
      axis: "#222"
    };
  }
}

// Event listeners
document.addEventListener("DOMContentLoaded", async () => {
    document.getElementById("applyFilterBtn").addEventListener("click", () => {
        applyFiltersAndRender();
        updateLastRefresh();
    });
    
    document.getElementById("startDate").addEventListener("change", applyFiltersAndRender);
    document.getElementById("endDate").addEventListener("change", applyFiltersAndRender);

    await loadExcelData();
    updateLastRefresh();
});