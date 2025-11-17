// 🦀 AJET Excel Analyzer - Rust WASM Edition
// Ultra-fast flight data analysis using Rust + WebAssembly

import init, {
    parse_excel,
    analyze_flights,
    get_airports,
    get_date_range,
    get_delay_code_details,
    get_version,
    benchmark_info
} from '../parser/pkg/ajet_excel_parser.js';

import { loadDelayCodes, getDelayDescription } from './delay-codes-loader.js';

// Global state
let parsedData = null;
let chart = null;
let selectedDeparture = '';
let selectedArrival = '';
let currentAnalysisResult = null;
let currentFilters = { startDate: '', endDate: '' };

// Initialize WASM module
async function initWasm() {
    try {
        // Cache buster for WASM updates
        const wasmUrl = '../parser/pkg/ajet_excel_parser_bg.wasm?v=' + Date.now();
        await init(wasmUrl);
        console.log('🦀 ' + get_version());
        console.log(benchmark_info());
    } catch (error) {
        console.error('WASM initialization failed:', error);
        alert('Rust WASM modülü yüklenemedi. Lütfen sayfayı yenileyin.');
    }
}

// Initialize on page load
document.addEventListener('DOMContentLoaded', async () => {
    await initWasm();
    await loadDelayCodes();
    setupEventListeners();
});

function setupEventListeners() {
    // File input
    document.getElementById('fileInput').addEventListener('change', handleFile);

    // Drag and drop
    const uploadArea = document.getElementById('uploadSection');

    uploadArea.addEventListener('dragover', (e) => {
        e.preventDefault();
        uploadArea.classList.add('dragover');
    });

    uploadArea.addEventListener('dragleave', (e) => {
        e.preventDefault();
        uploadArea.classList.remove('dragover');
    });

    uploadArea.addEventListener('drop', (e) => {
        e.preventDefault();
        uploadArea.classList.remove('dragover');

        const files = e.dataTransfer.files;
        if (files.length > 0) {
            const file = files[0];
            if (file.name.endsWith('.xlsx') || file.name.endsWith('.xls')) {
                document.getElementById('fileInput').files = files;
                handleFile({target: {files: [file]}});
            } else {
                alert('Lütfen Excel dosyası (.xlsx veya .xls) seçin.');
            }
        }
    });
}

async function handleFile(e) {
    const file = e.target.files[0];
    if (!file) return;

    const loadingOverlay = document.getElementById('loadingOverlay');
    loadingOverlay.classList.add('active');
    updateLoadingProgress(0, 'Excel Dosyası Okunuyor...', 'Dosya yükleniyor');

    try {
        // Read file as array buffer
        const arrayBuffer = await file.arrayBuffer();
        const bytes = new Uint8Array(arrayBuffer);

        updateLoadingProgress(20, 'Rust WASM ile Parse Ediliyor...', 'Blazing fast! 🚀');

        // Parse using Rust WASM - BLAZING FAST!
        const startTime = performance.now();
        const dataJson = parse_excel(bytes);
        const endTime = performance.now();

        const parseTime = ((endTime - startTime) / 1000).toFixed(2);
        console.log(`🦀 Rust parsing time: ${parseTime}s`);

        parsedData = JSON.parse(dataJson);

        updateLoadingProgress(60, `${parsedData.length.toLocaleString('tr-TR')} satır parse edildi`, `${parseTime}s - Rust WASM`);

        // Get airports
        const airportsJson = get_airports(dataJson);
        const airports = JSON.parse(airportsJson);

        updateLoadingProgress(80, 'Filtreler Hazırlanıyor...', 'Havalimanları yükleniyor');

        populateAirportDropdowns(airports.departures, airports.arrivals);

        // Get date range
        const dateRangeJson = get_date_range(dataJson);
        const dateRange = JSON.parse(dateRangeJson);

        document.getElementById('startDate').value = dateRange.min;
        document.getElementById('endDate').value = dateRange.max;

        updateLoadingProgress(95, 'Tamamlandı!', 'Analiz yapmaya hazır');

        document.getElementById('filtersContainer').style.display = 'block';

        setTimeout(() => {
            loadingOverlay.classList.remove('active');

            // Auto-analyze if both airports are selected
            if (selectedDeparture && selectedArrival) {
                startAnalysis();
            }
        }, 500);

    } catch (error) {
        loadingOverlay.classList.remove('active');
        console.error('Parse error:', error);
        alert('Excel dosyası işlenirken hata oluştu: ' + error);
    }
}

function updateLoadingProgress(percent, text, step) {
    document.getElementById('progressBar').style.width = percent + '%';
    document.getElementById('loadingText').textContent = text;
    document.getElementById('loadingStep').textContent = step;
    document.getElementById('loadingPercent').textContent = percent + '%';
}

function populateAirportDropdowns(departures, arrivals) {
    const depSelect = document.getElementById('departureSelect');
    const arrSelect = document.getElementById('arrivalSelect');

    // Populate departures
    depSelect.innerHTML = '<option value="">Kalkış havalimanı seçin...</option><option value="ALL">Tüm Kalkış Havalimanları</option>';
    const depFragment = document.createDocumentFragment();
    departures.forEach(dep => {
        const option = document.createElement('option');
        option.value = dep;
        option.textContent = dep;
        depFragment.appendChild(option);
    });
    depSelect.appendChild(depFragment);

    // Populate arrivals
    arrSelect.innerHTML = '<option value="">Varış havalimanı seçin...</option><option value="ALL">Tüm Varış Havalimanları</option>';
    const arrFragment = document.createDocumentFragment();
    arrivals.forEach(arr => {
        const option = document.createElement('option');
        option.value = arr;
        option.textContent = arr;
        arrFragment.appendChild(option);
    });
    arrSelect.appendChild(arrFragment);

    // Set defaults
    if (departures.includes('ESB')) {
        depSelect.value = 'ESB';
        selectedDeparture = 'ESB';
    } else if (departures.length > 0) {
        depSelect.value = departures[0];
        selectedDeparture = departures[0];
    }

    if (arrivals.includes('OTP')) {
        arrSelect.value = 'OTP';
        selectedArrival = 'OTP';
    } else if (arrivals.length > 0) {
        arrSelect.value = arrivals[0];
        selectedArrival = arrivals[0];
    }

    // Event listeners
    depSelect.addEventListener('change', function() {
        selectedDeparture = this.value;
    });

    arrSelect.addEventListener('change', function() {
        selectedArrival = this.value;
    });
}

window.startAnalysis = function() {
    const depSelect = document.getElementById('departureSelect');
    const arrSelect = document.getElementById('arrivalSelect');

    selectedDeparture = depSelect.value;
    selectedArrival = arrSelect.value;

    if (!selectedDeparture || !selectedArrival) {
        alert('Lütfen hem kalkış hem de varış havalimanını seçin.');
        return;
    }

    const startDate = document.getElementById('startDate').value;
    const endDate = document.getElementById('endDate').value;

    if (!startDate || !endDate) {
        alert('Lütfen tarih aralığı seçin.');
        return;
    }

    performAnalysis(startDate, endDate);
}

function performAnalysis(startDate, endDate) {
    try {
        const dataJson = JSON.stringify(parsedData);

        // Call Rust WASM analysis function - ULTRA FAST!
        const startTime = performance.now();
        const resultJson = analyze_flights(dataJson, startDate, endDate, selectedDeparture, selectedArrival);
        const endTime = performance.now();

        const analysisTime = ((endTime - startTime) / 1000).toFixed(3);
        console.log(`🦀 Rust analysis time: ${analysisTime}s`);

        const result = JSON.parse(resultJson);

        // Enrich delay codes with descriptions from JSON dictionary
        result.delay_codes = result.delay_codes.map(item => ({
            ...item,
            description: getDelayDescription(item.code)
        }));

        // Store for detail view
        currentAnalysisResult = result;
        currentFilters = { startDate, endDate };

        // Display results
        displayResults(result, startDate, endDate);

    } catch (error) {
        console.error('Analysis error:', error);
        alert('Analiz sırasında hata oluştu: ' + error);
    }
}

function displayResults(result, startDate, endDate) {
    // Show containers
    const statsContainer = document.getElementById('statsContainer');
    const chartContainer = document.getElementById('chartContainer');
    const tableContainer = document.getElementById('tableContainer');

    if (statsContainer) statsContainer.style.display = 'block';
    if (chartContainer) chartContainer.style.display = 'block';
    if (tableContainer) tableContainer.style.display = 'block';

    // Update stats
    const totalFlights = document.getElementById('totalFlights');
    const totalDelayRecords = document.getElementById('totalDelayRecords');
    const totalMinutes = document.getElementById('totalMinutes');
    const avgDelay = document.getElementById('avgDelay');

    if (totalFlights) totalFlights.textContent = result.total_flights.toLocaleString('tr-TR');
    if (totalDelayRecords) totalDelayRecords.textContent = result.delay_records.toLocaleString('tr-TR');
    if (totalMinutes) totalMinutes.textContent = result.total_minutes.toLocaleString('tr-TR');
    if (avgDelay) avgDelay.textContent = parseFloat(result.avg_delay).toFixed(1);

    // OTP stats
    const departureOTP = document.getElementById('departureOTP');
    const departureOTA = document.getElementById('departureOTA');
    const departureAirportOTP = document.getElementById('departureAirportOTP');
    const arrivalOTP = document.getElementById('arrivalOTP');

    if (departureOTP) departureOTP.textContent = result.departure_otp.percentage + '%';
    if (departureOTA) departureOTA.textContent = result.departure_ota.percentage + '%';
    if (departureAirportOTP) departureAirportOTP.textContent = result.departure_airport_otp.percentage + '%';
    if (arrivalOTP) arrivalOTP.textContent = result.arrival_otp.percentage + '%';

    // Update labels
    const depAirport = selectedDeparture === 'ALL' ? 'TÜMÜ' : selectedDeparture;
    const arrAirport = selectedArrival === 'ALL' ? 'TÜMÜ' : selectedArrival;

    const departureOTALabel = document.getElementById('departureOTALabel');
    const departureAirportOTPLabel = document.getElementById('departureAirportOTPLabel');
    const departureOTPLabel = document.getElementById('departureOTPLabel');
    const arrivalOTPLabel = document.getElementById('arrivalOTPLabel');

    if (departureOTALabel) {
        departureOTALabel.textContent = `${depAirport} OTA (${result.departure_ota.on_time}/${result.departure_ota.total})`;
    }
    if (departureAirportOTPLabel) {
        departureAirportOTPLabel.textContent = `${depAirport} OTP (${result.departure_airport_otp.on_time}/${result.departure_airport_otp.total})`;
    }
    if (departureOTPLabel) {
        departureOTPLabel.textContent = `${depAirport}-${arrAirport} OTP (${result.departure_otp.on_time}/${result.departure_otp.total})`;
    }
    if (arrivalOTPLabel) {
        arrivalOTPLabel.textContent = `${depAirport}-${arrAirport} OTA (${result.arrival_otp.on_time}/${result.arrival_otp.total})`;
    }

    // Route and date labels
    const routeLabel = getRouteDisplayName();
    const dateRangeLabel = startDate === endDate
        ? `📅 ${formatDateDisplay(startDate)}`
        : `📅 ${formatDateDisplay(startDate)} - ${formatDateDisplay(endDate)}`;

    const chartTitle = document.getElementById('chartTitle');
    const tableTitle = document.getElementById('tableTitle');

    if (chartTitle) {
        chartTitle.textContent = `📊 ${routeLabel} ${dateRangeLabel} Top 15 Delay Analysis`;
    }
    if (tableTitle) {
        tableTitle.textContent = `📋 ${routeLabel} ${dateRangeLabel} Detailed Analysis`;
    }

    // Create chart and table
    createChart(result.delay_codes);
    createTable(result.delay_codes);
}

function getRouteDisplayName() {
    let routeName = 'AJET';

    if (selectedDeparture === 'ALL' && selectedArrival === 'ALL') {
        routeName += ' Tüm Rotalar';
    } else if (selectedDeparture === 'ALL') {
        routeName += ` Tüm Kalkış → ${selectedArrival}`;
    } else if (selectedArrival === 'ALL') {
        routeName += ` ${selectedDeparture} → Tüm Varış`;
    } else {
        routeName += ` ${selectedDeparture} → ${selectedArrival}`;
    }

    return routeName;
}

function formatDateDisplay(dateString) {
    const date = new Date(dateString);
    return `${date.getDate().toString().padStart(2, '0')}.${(date.getMonth() + 1).toString().padStart(2, '0')}.${date.getFullYear()}`;
}

function createChart(delayData) {
    const ctx = document.getElementById('delayChart').getContext('2d');

    if (chart) {
        chart.destroy();
    }

    const labels = delayData.map(item => item.code);
    const totalMinutesData = delayData.map(item => item.total_minutes);
    const countData = delayData.map(item => item.count);

    chart = new Chart(ctx, {
        type: 'bar',
        data: {
            labels: labels,
            datasets: [
                {
                    type: 'bar',
                    label: 'Toplam Dakika',
                    data: totalMinutesData,
                    backgroundColor: 'rgba(20, 184, 166, 0.85)',
                    borderColor: 'transparent',
                    borderWidth: 0,
                    borderRadius: 6,
                    borderSkipped: false,
                    yAxisID: 'y'
                },
                {
                    type: 'line',
                    label: 'Kod Sayısı',
                    data: countData,
                    borderColor: '#F97316',
                    backgroundColor: 'rgba(249, 115, 22, 0.08)',
                    borderWidth: 2.5,
                    fill: true,
                    tension: 0.3,
                    pointBackgroundColor: '#F97316',
                    pointBorderColor: '#ffffff',
                    pointBorderWidth: 2,
                    pointRadius: 5,
                    pointHoverRadius: 7,
                    yAxisID: 'y1'
                }
            ]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            animation: {
                duration: 400,  // Hızlı animasyon (varsayılan: 1000ms)
                easing: 'easeOutQuart'
            },
            resizeDelay: 100,  // Resize debouncing (performans)
            interaction: {
                mode: 'index',
                intersect: false,
            },
            plugins: {
                legend: {
                    display: true,
                    position: 'top',
                    align: 'start',
                    labels: {
                        usePointStyle: true,
                        pointStyle: 'circle',
                        padding: 16,
                        font: {
                            size: 13,
                            weight: '500',
                            family: 'var(--font-main)'
                        },
                        color: '#6b7280'
                    }
                },
                tooltip: {
                    backgroundColor: '#ffffff',
                    titleColor: '#1f2937',
                    bodyColor: '#4b5563',
                    borderColor: '#e5e7eb',
                    borderWidth: 1,
                    cornerRadius: 8,
                    padding: 12,
                    displayColors: true,
                    boxPadding: 6,
                    usePointStyle: true,
                    titleFont: {
                        size: 13,
                        weight: '600'
                    },
                    bodyFont: {
                        size: 12,
                        weight: '400'
                    },
                    callbacks: {
                        title: function(context) {
                            const index = context[0].dataIndex;
                            return `Gecikme Kodu: ${delayData[index].code}`;
                        },
                        beforeBody: function(context) {
                            const index = context[0].dataIndex;
                            const desc = delayData[index].description;
                            return desc.length > 60 ? desc.substring(0, 60) + '...' : desc;
                        },
                        label: function(context) {
                            const index = context.dataIndex;
                            const item = delayData[index];

                            if (context.dataset.label === 'Toplam Dakika') {
                                return `Toplam: ${item.total_minutes.toLocaleString('tr-TR')} dakika`;
                            } else {
                                return `Adet: ${item.count.toLocaleString('tr-TR')}`;
                            }
                        },
                        afterLabel: function(context) {
                            const index = context.dataIndex;
                            const item = delayData[index];

                            // Sadece ikinci dataset (Adet) için ortalamayı göster ki en altta olsun
                            if (context.datasetIndex === 1) {
                                return `Ortalama: ${parseFloat(item.avg_minutes).toFixed(1)} dakika`;
                            }
                            return null;
                        }
                    }
                }
            },
            scales: {
                x: {
                    grid: {
                        display: false,
                    },
                    border: {
                        display: false
                    },
                    ticks: {
                        color: '#6b7280',
                        font: {
                            size: 12,
                            weight: '500'
                        },
                        padding: 8
                    }
                },
                y: {
                    type: 'linear',
                    display: true,
                    position: 'left',
                    beginAtZero: true,
                    border: {
                        display: false
                    },
                    title: {
                        display: true,
                        text: 'Toplam Dakika',
                        color: '#14B8A6',
                        font: {
                            size: 12,
                            weight: '600'
                        },
                        padding: 12
                    },
                    grid: {
                        color: '#f3f4f6',
                        drawBorder: false
                    },
                    ticks: {
                        color: '#6b7280',
                        font: {
                            size: 11,
                            weight: '500'
                        },
                        padding: 8
                    }
                },
                y1: {
                    type: 'linear',
                    display: true,
                    position: 'right',
                    beginAtZero: true,
                    border: {
                        display: false
                    },
                    title: {
                        display: true,
                        text: 'Adet Sayısı',
                        color: '#F97316',
                        font: {
                            size: 12,
                            weight: '600'
                        },
                        padding: 12
                    },
                    grid: {
                        display: false
                    },
                    ticks: {
                        color: '#6b7280',
                        font: {
                            size: 11,
                            weight: '500'
                        },
                        padding: 8
                    }
                }
            },
            animation: {
                duration: 600,
                easing: 'easeInOutQuart'
            }
        }
    });
}

function createTable(delayData) {
    const tbody = document.querySelector('#resultsTable tbody');
    tbody.innerHTML = '';

    const fragment = document.createDocumentFragment();

    delayData.forEach((item, index) => {
        const row = document.createElement('tr');
        row.innerHTML = `
            <td style="font-weight: 600; color: var(--text-primary);">${index + 1}</td>
            <td><span style="color: var(--primary); font-weight: 600;">${item.code}</span></td>
            <td style="color: var(--text-secondary);">${item.description}</td>
            <td style="font-weight: 600; color: var(--text-primary);">${item.count.toLocaleString('tr-TR')}</td>
            <td style="font-weight: 600; color: #14B8A6;">${item.total_minutes.toLocaleString('tr-TR')}</td>
            <td style="font-weight: 600; color: #F97316;">${parseFloat(item.avg_minutes).toFixed(1)}</td>
        `;

        // Click handler to show details (async for Rust call)
        row.addEventListener('click', async () => {
            await showDelayCodeDetails(item.code);
        });

        row.addEventListener('mouseenter', function() {
            this.style.backgroundColor = 'var(--background-hover)';
        });

        row.addEventListener('mouseleave', function() {
            this.style.backgroundColor = '';
        });

        fragment.appendChild(row);
    });

    tbody.appendChild(fragment);
}

// Show delay code details in modal (now using Rust! 🦀)
async function showDelayCodeDetails(delayCode) {
    if (!parsedData || !currentFilters.startDate || !currentFilters.endDate) {
        return;
    }

    try {
        // Call Rust WASM function - BLAZING FAST! 🚀
        const dataJson = JSON.stringify(parsedData);
        const startTime = performance.now();

        const detailsJson = get_delay_code_details(
            dataJson,
            delayCode,
            currentFilters.startDate,
            currentFilters.endDate,
            selectedDeparture,
            selectedArrival
        );

        const endTime = performance.now();
        console.log(`🦀 Modal filter time: ${((endTime - startTime) / 1000).toFixed(3)}s`);

        const details = JSON.parse(detailsJson);
        const { total_flights, delay_count, total_minutes, avg_minutes, flights } = details;

        // Update modal content
        const description = getDelayDescription(delayCode);
        document.getElementById('modalTitle').textContent = `Gecikme Kodu: ${delayCode}`;

        // Stats (ortalama en altta, 1 decimal) - Data from Rust already formatted!
        const statsHtml = `
            <div class="modal-stat-card">
                <div class="modal-stat-label">Açıklama</div>
                <div class="modal-stat-value" style="font-size: 16px; line-height: 1.4;">${description}</div>
            </div>
            <div class="modal-stat-card">
                <div class="modal-stat-label">Toplam Uçuş</div>
                <div class="modal-stat-value">${total_flights.toLocaleString('tr-TR')}</div>
            </div>
            <div class="modal-stat-card">
                <div class="modal-stat-label">Gecikme Sayısı</div>
                <div class="modal-stat-value">${delay_count.toLocaleString('tr-TR')}</div>
            </div>
            <div class="modal-stat-card">
                <div class="modal-stat-label">Toplam Dakika</div>
                <div class="modal-stat-value" style="color: #14B8A6;">${total_minutes.toLocaleString('tr-TR', { minimumFractionDigits: 1, maximumFractionDigits: 1 })}</div>
            </div>
            <div class="modal-stat-card">
                <div class="modal-stat-label">Ortalama Gecikme</div>
                <div class="modal-stat-value" style="color: #F97316;">${avg_minutes.toLocaleString('tr-TR', { minimumFractionDigits: 1, maximumFractionDigits: 1 })} dk</div>
            </div>
        `;
        document.getElementById('modalStats').innerHTML = statsHtml;

        // Flights table - Date already formatted by Rust! 🦀
        const tbody = document.querySelector('#modalFlightsTable tbody');
        tbody.innerHTML = '';

        const fragment = document.createDocumentFragment();

        flights.forEach((flight, index) => {
            const row = document.createElement('tr');
            row.innerHTML = `
                <td style="font-weight: 600;">${index + 1}</td>
                <td>${flight.date}</td>
                <td style="font-weight: 600; color: var(--primary);">${flight.flight_no}</td>
                <td>${flight.departure} → ${flight.arrival}</td>
                <td style="font-weight: 600; color: ${flight.delay_time > 0 ? '#F97316' : 'var(--text-secondary)'};">
                    ${flight.delay_time > 0 ? flight.delay_time.toLocaleString('tr-TR') : '-'}
                </td>
            `;
            fragment.appendChild(row);
        });

        tbody.appendChild(fragment);

        // Show modal
        document.getElementById('delayDetailsModal').classList.add('active');

    } catch (error) {
        console.error('Modal detail error:', error);
        alert('Detaylar yüklenirken hata oluştu: ' + error);
    }
}

// Close modal
window.closeDelayDetailsModal = function() {
    document.getElementById('delayDetailsModal').classList.remove('active');
};

// Close modal on background click
document.addEventListener('click', function(e) {
    const modal = document.getElementById('delayDetailsModal');
    if (e.target === modal) {
        closeDelayDetailsModal();
    }
});

// Close modal on ESC key
document.addEventListener('keydown', function(e) {
    if (e.key === 'Escape') {
        closeDelayDetailsModal();
    }
});

// Error handling
window.addEventListener('error', function(e) {
    console.error('Global error:', e);
    alert('Beklenmeyen bir hata oluştu. Lütfen konsolu kontrol edin.');
});
