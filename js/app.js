        // Ana veri değişkenleri
        let excelData = [];
        let chart = null;
        let delayCodeDescriptions = {};
        let rawHeaders = [];
        let selectedDeparture = '';
        let selectedArrival = '';
        let filterType = 'ajet-route'; // 'ajet-route' için özel filtre
        let isAjetRoute = true; // AJET rota analizi aktif
        let firstDataRow = 0;
        let rawData = []; // Ham Excel verisi
        let routeMap = {}; // Gerçek rotalar: {departure: [arrival1, arrival2, ...]}
        let reverseRouteMap = {}; // Ters yön: {arrival: [departure1, departure2, ...]}

        // PERFORMANCE: Date parsing cache - 200K satır için kritik!
        const dateParseCache = new Map();
        const dateObjectCache = new Map();
        
        // Olay dinleyicileri
        document.getElementById('fileInput').addEventListener('change', handleFile);
        // Tarih değişikliklerinde otomatik tetikleme YOK - sadece manuel Start Analysis ile
        
        // Sürükle-bırak işlemleri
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
        
        // Hızlı tarih seçimi fonksiyonları
        function setTodayOnly() {
            const today = new Date();
            const todayStr = formatDateForInput(today);
            setDateRange(todayStr, todayStr);
        }
        
        function setYesterdayOnly() {
            const yesterday = new Date();
            yesterday.setDate(yesterday.getDate() - 1);
            const yesterdayStr = formatDateForInput(yesterday);
            setDateRange(yesterdayStr, yesterdayStr);
        }
        
        function setLastWeek() {
            const today = new Date();
            const weekAgo = new Date();
            weekAgo.setDate(today.getDate() - 7);
            setDateRange(formatDateForInput(weekAgo), formatDateForInput(today));
        }
        
        function setLastMonth() {
            const today = new Date();
            const monthAgo = new Date();
            monthAgo.setDate(today.getDate() - 30);
            setDateRange(formatDateForInput(monthAgo), formatDateForInput(today));
        }
        
        function setDateRange(startDate, endDate) {
            document.getElementById('startDate').value = startDate;
            document.getElementById('endDate').value = endDate;
            // Otomatik updateAnalysis kaldırıldı - kullanıcı Start Analysis'e basmalı
        }
        
        
        function toggleCodeDictionary() {
            // Code dictionary UI element olmadığı için bu fonksiyon pasif
            console.log('Code dictionary toggle - element not available');
        }
        
        function startAnalysis() {
            const depSelect = document.getElementById('departureSelect');
            const arrSelect = document.getElementById('arrivalSelect');
            
            selectedDeparture = depSelect.value;
            selectedArrival = arrSelect.value;
            
            if (!selectedDeparture || !selectedArrival) {
                alert('Lütfen hem kalkış hem de varış havalimanını seçin.');
                return;
            }
            
            updateAnalysis();
        }
        
        function detectFirstDataRow(rawData) {
            // İlk veri satırını otomatik tespit et
            for (let i = 1; i < Math.min(10, rawData.length); i++) {
                const row = rawData[i];
                // Boş olmayan ve anlamlı veri içeren ilk satırı bul
                if (row && row.some(cell => 
                    cell && 
                    cell.toString().trim() !== '' && 
                    cell.toString().trim() !== rawHeaders[0] // Header tekrarı değil
                )) {
                    return i;
                }
            }
            return 1; // Varsayılan olarak 2. satır (index 1)
        }
        
        function updateLoadingProgress(percent, text, step) {
            document.getElementById('progressBar').style.width = percent + '%';
            document.getElementById('loadingText').textContent = text;
            document.getElementById('loadingStep').textContent = step;
            document.getElementById('loadingPercent').textContent = percent + '%';
        }

        function handleFile(e) {
            const file = e.target.files[0];
            if (!file) return;

            // PERFORMANCE: Show loading overlay
            const loadingOverlay = document.getElementById('loadingOverlay');
            loadingOverlay.classList.add('active');
            updateLoadingProgress(0, 'Excel Dosyası Okunuyor...', 'Dosya yükleniyor');

            const reader = new FileReader();
            reader.onload = function(e) {
                setTimeout(() => processExcelFile(e.target.result, loadingOverlay), 10);
            };
            reader.readAsArrayBuffer(file);
        }

        function processExcelFile(arrayBuffer, loadingOverlay) {
            try {
                const data = new Uint8Array(arrayBuffer);
                updateLoadingProgress(10, 'Excel Parse Ediliyor...', 'XLSX kütüphanesi çalışıyor');

                // CRITICAL PERFORMANCE: Fast Excel parsing with minimal options
                const workbook = XLSX.read(data, {
                    type: 'array',
                    cellDates: false,
                    cellFormula: false,
                    cellStyles: false,
                    sheetRows: 0
                });

                const sheetName = workbook.SheetNames[0];
                const worksheet = workbook.Sheets[sheetName];

                updateLoadingProgress(30, 'Veri Dönüştürülüyor...', 'JSON formatına çevriliyor');

                // CRITICAL PERFORMANCE: Fastest conversion method
                rawData = XLSX.utils.sheet_to_json(worksheet, {
                    header: 1,
                    defval: '',
                    blankrows: false,
                    raw: true
                });

                if (rawData.length < 2) {
                    loadingOverlay.classList.remove('active');
                    alert('Excel dosyası boş veya geçersiz formatta.');
                    return;
                }

                rawHeaders = rawData[0];
                firstDataRow = detectFirstDataRow(rawData);

                updateLoadingProgress(50, 'Satırlar İşleniyor...', `${rawData.length.toLocaleString('tr-TR')} satır`);

                // PROGRESSIVE: Process data in chunks
                setTimeout(() => processDataChunks(loadingOverlay), 10);

            } catch (error) {
                loadingOverlay.classList.remove('active');
                alert('Excel dosyası işlenirken hata oluştu: ' + error.message);
            }
        }

        function processDataChunks(loadingOverlay) {
            try {
                const dataSlice = rawData.slice(firstDataRow);
                const headerCount = rawHeaders.length;
                excelData = [];
                excelData.length = dataSlice.length;
                let validRows = 0;

                const CHUNK_SIZE = 5000;
                let processed = 0;

                function processChunk() {
                    const end = Math.min(processed + CHUNK_SIZE, dataSlice.length);

                    for (let i = processed; i < end; i++) {
                        const row = dataSlice[i];
                        if (!row || row.length === 0) continue;
                        if (!row[0] && !row[1] && !row[2]) continue;

                        const obj = {};
                        for (let j = 0; j < headerCount; j++) {
                            const header = rawHeaders[j];
                            if (header) {
                                obj[header] = row[j] ?? '';
                            }
                        }

                        const dateValue = obj['Act Gmt Out Year Month Day'] ?? '';
                        const flightNo = obj['Flight No'] ?? '';
                        obj.uniqueFlightId = dateValue + flightNo;
                        obj.rowIndex = i + firstDataRow;

                        excelData[validRows++] = obj;
                    }

                    processed = end;
                    const progress = 50 + Math.floor((processed / dataSlice.length) * 30);
                    updateLoadingProgress(progress, 'Satırlar İşleniyor...', `${processed.toLocaleString('tr-TR')} / ${dataSlice.length.toLocaleString('tr-TR')}`);

                    if (processed < dataSlice.length) {
                        setTimeout(processChunk, 5);
                    } else {
                        excelData.length = validRows;
                        finishLoading(loadingOverlay);
                    }
                }

                processChunk();

            } catch (error) {
                loadingOverlay.classList.remove('active');
                alert('Veri işlenirken hata oluştu: ' + error.message);
            }
        }

        function finishLoading(loadingOverlay) {
            try {
                updateLoadingProgress(85, 'Son Hazırlıklar...', 'Filtreler hazırlanıyor');

                // Gerekli sütunları kontrol et
                if (!validateRequiredColumns()) {
                    excelData = [];
                    loadingOverlay.classList.remove('active');
                    return;
                }

                extractDelayCodeDescriptions();
                updateLoadingProgress(90, 'Son Hazırlıklar...', 'Gecikme kodları çıkarılıyor');

                updateCodeDictionary();
                updateLoadingProgress(95, 'Son Hazırlıklar...', 'Filtreler doldruluyor');

                populateFilters();
                setDefaultDateRange();
                addDropdownListeners();

                document.getElementById('filtersContainer').style.display = 'block';

                updateLoadingProgress(100, 'Tamamlandı!', 'Analiz yapmaya hazır');

                setTimeout(() => {
                    loadingOverlay.classList.remove('active');
                }, 500);

            } catch (error) {
                loadingOverlay.classList.remove('active');
                alert('Son işlemler sırasında hata oluştu: ' + error.message);
            }
        }
        
        function extractDelayCodeDescriptions() {
            delayCodeDescriptions = {};

            // PERFORMANCE: Pre-calculate column indices (much faster than indexOf in loop)
            const codeIndices = [
                rawHeaders.indexOf('Delay Sub Code 1st'),
                rawHeaders.indexOf('Delay Sub Code 2nd'),
                rawHeaders.indexOf('Delay Sub Code 3rd'),
                rawHeaders.indexOf('Delay Sub Code 4th')
            ].filter(idx => idx !== -1);

            // TÜM satırları kontrol et - lazy loading sorunu çözümü
            const maxRows = rawData.length;

            for (let i = 1; i < maxRows; i++) {
                const row = rawData[i];
                if (!row) continue;

                for (let k = 0; k < codeIndices.length; k++) {
                    const codeIdx = codeIndices[k];
                    const code = row[codeIdx];
                    const desc = row[codeIdx + 1];

                    if (!code || !desc || code === 'N/A' || desc === '?') continue;

                    const codeStr = code.toString().trim();
                    const descStr = desc.toString().trim();

                    if (codeStr && codeStr !== 'nan' && descStr && descStr !== 'nan' && descStr.length >= 3) {
                        if (!delayCodeDescriptions[codeStr] || descStr.length > delayCodeDescriptions[codeStr].length) {
                            delayCodeDescriptions[codeStr] = descStr;
                        }
                    }
                }
            }
        }
        
        
        function updateCodeDictionary() {
            // Code dictionary element yok, bu fonksiyon sadece konsola log yazsın
            const codeCount = Object.keys(delayCodeDescriptions).length;
            console.log(`✓ ${codeCount} gecikme kodu açıklaması yüklendi`);
        }
        
        function setDefaultDateRange() {
            // Excel'den minimum ve maksimum tarihleri otomatik çek
            const columns = getColumnMappings();
            let minDate = null;
            let maxDate = null;

            excelData.forEach(row => {
                const dateInfo = parseDate(row[columns.dateColumn]);
                if (!dateInfo || !dateInfo.year) return;

                const date = new Date(dateInfo.year, dateInfo.month - 1, dateInfo.day);

                if (!minDate || date < minDate) {
                    minDate = date;
                }
                if (!maxDate || date > maxDate) {
                    maxDate = date;
                }
            });

            if (minDate && maxDate) {
                document.getElementById('startDate').value = formatDateForInput(minDate);
                document.getElementById('endDate').value = formatDateForInput(maxDate);
            } else {
                // Fallback: Eğer tarih bulunamazsa varsayılan değerleri kullan
                document.getElementById('startDate').value = '2025-04-01';
                document.getElementById('endDate').value = '2025-08-31';
            }
        }
        
        function formatDateForInput(date) {
            return date.getFullYear() + '-' + 
                   String(date.getMonth() + 1).padStart(2, '0') + '-' + 
                   String(date.getDate()).padStart(2, '0');
        }
        
        function populateFilters() {
            // AJET rota analizini varsayılan yap
            filterType = 'ajet-route';
            isAjetRoute = true;
            
            // Havalimanlarını doldur
            populateAirportDropdowns();
        }
        
        function populateAirportDropdowns() {
            // Tüm havayolları için mevcut rotaları Excel'den çıkar
            const columns = getColumnMappings();
            const allFlights = excelData;

            // Rota haritalarını temizle ve yeniden oluştur
            routeMap = {};
            reverseRouteMap = {};
            const routes = new Set();
            const departures = new Set();
            const arrivals = new Set();

            allFlights.forEach(row => {
                const dep = row[columns.departureColumn];
                const arr = row[columns.arrivalColumn];
                if (dep && dep.trim() !== '' && arr && arr.trim() !== '') {
                    routes.add(`${dep}-${arr}`);
                    departures.add(dep);
                    arrivals.add(arr);

                    // Rota haritasını oluştur
                    if (!routeMap[dep]) routeMap[dep] = new Set();
                    routeMap[dep].add(arr);

                    // Ters rota haritasını oluştur
                    if (!reverseRouteMap[arr]) reverseRouteMap[arr] = new Set();
                    reverseRouteMap[arr].add(dep);
                }
            });


            // PERFORMANCE: Kalkış dropdown'unu doldur - DocumentFragment kullan
            const depSelect = document.getElementById('departureSelect');
            depSelect.innerHTML = '<option value="">Kalkış havalimanı seçin...</option><option value="ALL">Tüm Kalkış Havalimanları</option>';

            const depFragment = document.createDocumentFragment();
            const sortedDepartures = Array.from(departures).sort();
            sortedDepartures.forEach(dep => {
                const option = document.createElement('option');
                option.value = dep;
                option.textContent = dep;
                depFragment.appendChild(option);
            });
            depSelect.appendChild(depFragment);

            // PERFORMANCE: Varış dropdown'unu doldur - DocumentFragment kullan
            const arrSelect = document.getElementById('arrivalSelect');
            arrSelect.innerHTML = '<option value="">Varış havalimanı seçin...</option><option value="ALL">Tüm Varış Havalimanları</option>';

            const arrFragment = document.createDocumentFragment();
            const sortedArrivals = Array.from(arrivals).sort();
            sortedArrivals.forEach(arr => {
                const option = document.createElement('option');
                option.value = arr;
                option.textContent = arr;
                arrFragment.appendChild(option);
            });
            arrSelect.appendChild(arrFragment);

            // İlk rotayı varsayılan seç - eğer mevcut ise ESB-OTP, yoksa ilk bulunan rota
            if (departures.has('ESB')) {
                depSelect.value = 'ESB';
                selectedDeparture = 'ESB';
            } else if (departures.size > 0) {
                const firstDep = Array.from(departures).sort()[0];
                depSelect.value = firstDep;
                selectedDeparture = firstDep;
            }

            if (arrivals.has('OTP')) {
                arrSelect.value = 'OTP';
                selectedArrival = 'OTP';
            } else if (arrivals.size > 0) {
                const firstArr = Array.from(arrivals).sort()[0];
                arrSelect.value = firstArr;
                selectedArrival = firstArr;
            }

            // İlk yüklemede otomatik analiz başlat (eğer her iki alan da seçilmişse)
            if (selectedDeparture && selectedArrival) {
                setTimeout(() => updateAnalysis(), 100); // Kısa bir gecikme ile DOM'un hazır olmasını sağla
            }
        }
        
        // Sayfa yüklenince dropdown olay dinleyicilerini ekle
        function addDropdownListeners() {
            const depSelect = document.getElementById('departureSelect');
            const arrSelect = document.getElementById('arrivalSelect');

            if (depSelect) {
                depSelect.addEventListener('change', function() {
                    selectedDeparture = this.value;

                    // Kalkış seçildiğinde varış dropdown'unu filtrele
                    updateArrivalDropdown(selectedDeparture);
                });
            }

            if (arrSelect) {
                arrSelect.addEventListener('change', function() {
                    selectedArrival = this.value;

                    // Varış seçildiğinde kalkış dropdown'unu filtrele
                    updateDepartureDropdown(selectedArrival);
                });
            }
        }

        // PERFORMANCE: Kalkış seçimine göre varış dropdown'unu güncelle
        function updateArrivalDropdown(departure) {
            const arrSelect = document.getElementById('arrivalSelect');
            const currentArrival = selectedArrival;

            // Dropdown'u temizle
            arrSelect.innerHTML = '<option value="">Varış havalimanı seçin...</option><option value="ALL">Tüm Varış Havalimanları</option>';

            const fragment = document.createDocumentFragment();

            if (!departure || departure === '' || departure === 'ALL') {
                // Kalkış seçilmemişse veya "Tümü" seçilmişse, tüm varış havalimanlarını göster
                const allArrivals = new Set();
                Object.values(routeMap).forEach(arrSet => {
                    arrSet.forEach(arr => allArrivals.add(arr));
                });
                Array.from(allArrivals).sort().forEach(arr => {
                    const option = document.createElement('option');
                    option.value = arr;
                    option.textContent = arr;
                    fragment.appendChild(option);
                });
            } else {
                // Seçilen kalkıştan giden varış havalimanlarını göster
                if (routeMap[departure]) {
                    Array.from(routeMap[departure]).sort().forEach(arr => {
                        const option = document.createElement('option');
                        option.value = arr;
                        option.textContent = arr;
                        fragment.appendChild(option);
                    });
                }
            }

            arrSelect.appendChild(fragment);

            // Önceki seçim hala geçerliyse, onu koru
            if (currentArrival && Array.from(arrSelect.options).some(opt => opt.value === currentArrival)) {
                arrSelect.value = currentArrival;
                selectedArrival = currentArrival;
            } else {
                selectedArrival = '';
            }
        }

        // PERFORMANCE: Varış seçimine göre kalkış dropdown'unu güncelle
        function updateDepartureDropdown(arrival) {
            const depSelect = document.getElementById('departureSelect');
            const currentDeparture = selectedDeparture;

            // Dropdown'u temizle
            depSelect.innerHTML = '<option value="">Kalkış havalimanı seçin...</option><option value="ALL">Tüm Kalkış Havalimanları</option>';

            const fragment = document.createDocumentFragment();

            if (!arrival || arrival === '' || arrival === 'ALL') {
                // Varış seçilmemişse veya "Tümü" seçilmişse, tüm kalkış havalimanlarını göster
                const allDepartures = Object.keys(routeMap);
                allDepartures.sort().forEach(dep => {
                    const option = document.createElement('option');
                    option.value = dep;
                    option.textContent = dep;
                    fragment.appendChild(option);
                });
            } else {
                // Seçilen varışa giden kalkış havalimanlarını göster
                if (reverseRouteMap[arrival]) {
                    Array.from(reverseRouteMap[arrival]).sort().forEach(dep => {
                        const option = document.createElement('option');
                        option.value = dep;
                        option.textContent = dep;
                        fragment.appendChild(option);
                    });
                }
            }

            depSelect.appendChild(fragment);

            // Önceki seçim hala geçerliyse, onu koru
            if (currentDeparture && Array.from(depSelect.options).some(opt => opt.value === currentDeparture)) {
                depSelect.value = currentDeparture;
                selectedDeparture = currentDeparture;
            } else {
                selectedDeparture = '';
            }
        }
        

        // Sütun başlıkları - Python ile okunan gerçek isimler
        function getColumnMappings() {
            return {
                dateColumn: 'Sch Gmt Out Year Month Day',
                departureColumn: 'Sch Departure Airport',
                arrivalColumn: 'Sch Arrival Airport',
                fleetColumn: 'Fleet Aircraft Owner',
                delayCode1: 'Delay Sub Code 1st',
                delayCode2: 'Delay Sub Code 2nd',
                delayCode3: 'Delay Sub Code 3rd',
                delayCode4: 'Delay Sub Code 4th',
                delayDesc1: 'Unnamed: 11',
                delayDesc2: 'Unnamed: 13',
                delayDesc3: 'Unnamed: 15',
                delayDesc4: 'Unnamed: 17',
                delayTime1: 'Departure Delay Time 1st (Min.)',
                delayTime2: 'Departure Delay Time 2nd (Min.)',
                delayTime3: 'Departure Delay Time 3rd (Min.)',
                delayTime4: 'Departure Delay Time 4th (Min.)',
                totalDelayTime: 'Departure Delay Time (Min.)',
                departureOTP: 'Cycle On-Time (Departure) (STD+15)',
                arrivalOTP: 'Cycle On-Time (Arrival) (STA+15)'
            };
        }

        // Excel yüklendiğinde kritik sütunları kontrol et
        function validateRequiredColumns() {
            const required = [
                'Sch Gmt Out Year Month Day',
                'Sch Departure Airport',
                'Sch Arrival Airport',
                'Departure Delay Time (Min.)',
                'Cycle (Airborned)'
            ];

            const missing = required.filter(col => !rawHeaders.includes(col));

            if (missing.length > 0) {
                alert(`❌ EXCEL HATASI\n\nGerekli sütunlar eksik:\n\n${missing.map(c => `• ${c}`).join('\n')}\n\nLütfen doğru dosyayı yükleyin.`);
                return false;
            }

            return true;
        }
        
        // PERFORMANCE: Cache'li date parsing - 200K satır için 10x hızlı
        function parseDate(dateString) {
            if (!dateString) return null;

            // Cache'de var mı kontrol et
            if (dateParseCache.has(dateString)) {
                return dateParseCache.get(dateString);
            }

            const str = dateString.toString().trim();
            let result = null;

            if (str.length === 8 && /^\d{8}$/.test(str)) {
                result = {
                    year: parseInt(str.substring(0, 4)),
                    month: parseInt(str.substring(4, 6)),
                    day: parseInt(str.substring(6, 8))
                };
            }

            // Cache'e ekle
            dateParseCache.set(dateString, result);
            return result;
        }
        
        function updateAnalysis() {
            const startDate = document.getElementById('startDate').value;
            const endDate = document.getElementById('endDate').value;
            
            hideResults();
            
            if (!startDate || !endDate || !selectedDeparture || !selectedArrival || excelData.length === 0) {
                return;
            }
            
            const startDateObj = new Date(startDate);
            const endDateObj = new Date(endDate);
            
            // Tarih karşılaştırması düzeltmesi: Aynı gün seçildiğinde de çalışsın
            if (startDateObj > endDateObj) {
                alert('Başlangıç tarihi bitiş tarihinden sonra olamaz!');
                return;
            }
            
            // Tarih karşılaştırması için saat bilgilerini sıfırla
            startDateObj.setHours(0, 0, 0, 0);
            endDateObj.setHours(23, 59, 59, 999);
            
            // AJET analizi için sütun eşlemeleri
            const columns = getColumnMappings();
            
            // AJET ESB-OTP rota analizi için veriyi filtrele
            let totalRows = excelData.length;
            let dateFilteredRows = 0;
            let ajetFilteredRows = 0;
            let airborneFilteredRows = 0;
            let routeFilteredRows = 0;
            let delayFilteredRows = 0;
            
            // Performans: Sütun adlarını önceden al
            const dateColumn = columns.dateColumn;
            const departureColumn = columns.departureColumn;
            const arrivalColumn = columns.arrivalColumn;
            const totalDelayTimeColumn = columns.totalDelayTime;
            const airborneColumn = 'Cycle (Airborned)';

            // Performans: "ALL" kontrolünü dışarı al
            const checkAllDepartures = selectedDeparture === 'ALL';
            const checkAllArrivals = selectedArrival === 'ALL';

            const filteredData = excelData.filter((row) => {
                // Performans: En hızlı filtreleri önce uygula

                // 1. Airborne kontrolü (en hızlı - sadece sayı karşılaştırması)
                const airborne = parseNumberSafely(row[airborneColumn]);
                if (airborne !== 1) return false;
                airborneFilteredRows++;

                // 2. Rota filtresi (string karşılaştırması)
                const departure = row[departureColumn];
                const arrival = row[arrivalColumn];

                if (!checkAllDepartures && departure !== selectedDeparture) return false;
                if (!checkAllArrivals && arrival !== selectedArrival) return false;
                routeFilteredRows++;

                // 3. Delay kontrolü (sayı karşılaştırması)
                const totalDelayTime = parseNumberSafely(row[totalDelayTimeColumn]);
                if (totalDelayTime <= 0) return false;
                delayFilteredRows++;

                // 4. PERFORMANCE: Tarih kontrolü - Cache kullan
                const dateStr = row[dateColumn];
                if (!dateStr) return false;

                let date;
                if (dateObjectCache.has(dateStr)) {
                    date = dateObjectCache.get(dateStr);
                } else {
                    const dateInfo = parseDate(dateStr);
                    if (!dateInfo) return false;
                    date = new Date(dateInfo.year, dateInfo.month - 1, dateInfo.day);
                    date.setHours(0, 0, 0, 0);
                    dateObjectCache.set(dateStr, date);
                }

                if (date < startDateObj || date > endDateObj) return false;
                dateFilteredRows++;

                ajetFilteredRows++;
                return true;
            });
            
            
            if (filteredData.length === 0) {
                showNoData();
                return;
            }
            
            // PERFORMANCE: OTP hesaplamaları için TÜM uçuşları al - Optimized
            const checkAllDep2 = selectedDeparture === 'ALL';
            const checkAllArr2 = selectedArrival === 'ALL';

            const allFlightsForStats = excelData.filter(row => {
                // En hızlı kontroller önce
                const airborne = parseNumberSafely(row['Cycle (Airborned)']);
                if (airborne !== 1) return false;

                const legState = row['Leg State'];
                if (legState !== 'ARR') return false;

                // Rota filtresi
                const departure = row[columns.departureColumn];
                const arrival = row[columns.arrivalColumn];

                if (!checkAllDep2 && departure !== selectedDeparture) return false;
                if (!checkAllArr2 && arrival !== selectedArrival) return false;

                // PERFORMANCE: Cached date check
                const dateStr = row[columns.dateColumn];
                if (!dateStr) return false;

                let date;
                if (dateObjectCache.has(dateStr)) {
                    date = dateObjectCache.get(dateStr);
                } else {
                    const dateInfo = parseDate(dateStr);
                    if (!dateInfo) return false;
                    date = new Date(dateInfo.year, dateInfo.month - 1, dateInfo.day);
                    date.setHours(0, 0, 0, 0);
                    dateObjectCache.set(dateStr, date);
                }

                return date >= startDateObj && date <= endDateObj;
            });
            
            // Tüm gecikme kodlarını analiz et (AJET için top 15)
            const groupedData = groupByDelayCode(filteredData);
            const allDelayCodes = getAllDelayCodes(groupedData);
            const totalFlights = getTotalFlights(allFlightsForStats);

            // Performans: Önceden filtrelenmiş verileri showResults'a gönder
            showResults(allDelayCodes, totalFlights, filteredData.length, startDate, endDate, filteredData, allFlightsForStats, startDateObj, endDateObj);
        }
        
        // AJET analizi için birden fazla gecikme kodunu dahil eden fonksiyon
        function groupByDelayCode(data) {
            const grouped = {};
            const columns = getColumnMappings();
            
            
            data.forEach((row, rowIndex) => {
                // Her satırdaki 4 gecikme kodunu kontrol et - kod ve dakika eşleşmesi
                const delayCodes = [
                    { code: row[columns.delayCode1], time: parseNumberSafely(row[columns.delayTime1]) },
                    { code: row[columns.delayCode2], time: parseNumberSafely(row[columns.delayTime2]) },
                    { code: row[columns.delayCode3], time: parseNumberSafely(row[columns.delayTime3]) },
                    { code: row[columns.delayCode4], time: parseNumberSafely(row[columns.delayTime4]) }
                ];

                // Bu uçuşta hangi kodları gördüğümüzü takip et (unique uçuş sayısı için)
                const seenCodesInThisFlight = new Set();

                delayCodes.forEach((delayInfo, codeIndex) => {
                    const code = delayInfo.code;
                    const minutes = delayInfo.time;

                    // Kod kontrolü: Boş veya N/A olmayan kodları al
                    if (!code || code === 'N/A' || code.toString().trim() === '' || code.toString().trim() === '?') {
                        return; // Boş kodları atla
                    }

                    const codeStr = code.toString().trim();

                    // Geçersiz dakika değerlerini kontrol et - 0 dakika da kabul edilebilir
                    if (minutes === null || minutes === undefined || isNaN(minutes) || minutes < 0) {
                        return;
                    }

                    if (!grouped[codeStr]) {
                        grouped[codeStr] = {
                            code: codeStr,
                            totalCount: 0, // Her satır ayrı sefer
                            totalMinutes: 0,
                            records: []
                        };
                    }

                    // Her satır ayrı sefer - direkt say
                    grouped[codeStr].totalCount += 1;

                    // İlgili dakikayı ekle (kod-dakika eşleşmesi)
                    grouped[codeStr].totalMinutes += minutes;

                    grouped[codeStr].records.push({
                        ...row,
                        delayCodeIndex: codeIndex + 1,
                        delayMinutes: minutes
                    });

                    seenCodesInThisFlight.add(codeStr);
                });

                // Eğer hiç gecikme kodu yoksa ama toplam gecikme süresi varsa, bunu da say
                const totalDelayTime = parseNumberSafely(row[columns.totalDelayTime]);
                const hasAnyCodes = delayCodes.some(d => d.code && d.code !== 'N/A' && d.code.toString().trim() !== '');

                if (!hasAnyCodes && totalDelayTime > 0) {
                    const noCodeKey = 'N/A';
                    if (!grouped[noCodeKey]) {
                        grouped[noCodeKey] = {
                            code: noCodeKey,
                            totalCount: 0,
                            totalMinutes: 0,
                            records: []
                        };
                    }

                    // Bu satırı "Gecikme Kodu Yok" kategorisine ekle
                    grouped[noCodeKey].totalCount += 1;
                    grouped[noCodeKey].totalMinutes += totalDelayTime;

                    grouped[noCodeKey].records.push({
                        ...row,
                        delayCodeIndex: 0,
                        delayMinutes: totalDelayTime
                    });
                }
            });
            
            
            return grouped;
        }
        
        function parseNumberSafely(value) {
            if (value === null || value === undefined || value === '') return 0;
            const num = parseFloat(value);
            return isNaN(num) ? 0 : num;
        }
        
        // OTP (On-Time Performance) hesaplama fonksiyonu
        function calculateOTP(data, otpColumn, routeType = 'departure') {
            if (!data || data.length === 0) {
                return { percentage: 0, onTime: 0, total: 0 };
            }
            
            const columns = getColumnMappings();
            let onTimeCount = 0;
            let totalCount = 0;
            
            // ESB-SAW rotası için filtrele ve Leg State = ARR olanları al
            const filteredData = data.filter(row => {
                const departure = row[columns.departureColumn];
                const arrival = row[columns.arrivalColumn];
                const legState = row['Leg State'];
                
                // ESB-SAW rotası ve ARR durumu kontrolü
                return departure === selectedDeparture && 
                       arrival === selectedArrival && 
                       legState === 'ARR';
            });
            
            filteredData.forEach(row => {
                const otpValue = row[otpColumn];
                if (otpValue !== null && otpValue !== undefined && otpValue !== '') {
                    totalCount++;
                    // Excel'de 1 = zamanında, boş veya 0 = gecikmeli
                    if (otpValue == 1) {
                        onTimeCount++;
                    }
                }
            });
            
            const percentage = totalCount > 0 ? Math.round((onTimeCount / totalCount) * 100) : 0;
            
            return {
                percentage: percentage,
                onTime: onTimeCount,
                total: totalCount
            };
        }
        
        // OTP/OTA hesaplama fonksiyonu
        // OTP = STD+15 dakika içinde kalkan uçuş sayısı / Toplam airborne uçuş sayısı
        // OTA = STA+15 dakika içinde varan uçuş sayısı / Toplam airborne uçuş sayısı
        function calculateOTPSimple(data, otpColumn) {
            if (!data || data.length === 0) {
                return { percentage: 0, onTime: 0, total: 0 };
            }

            let sum = 0;
            let validCount = 0;
            let oneCount = 0;

            data.forEach((row, index) => {
                const otpValue = row[otpColumn];

                // Excel'de: 1=zamanında (STD/STA+15 içinde), boş veya 0=gecikmeli
                if (otpValue === 1 || otpValue === '1') {
                    oneCount++;
                    sum += 1;
                    validCount++;
                } else if (otpValue === null || otpValue === undefined || otpValue === '' || otpValue === 'boş') {
                    // Boş değerler = gecikmeli uçuş (0 olarak say)
                    sum += 0;
                    validCount++;
                } else if (otpValue === 0 || otpValue === '0') {
                    // Açık olarak 0 yazılmış
                    sum += 0;
                    validCount++;
                } else {
                    // Diğer sayısal değerleri dene
                    const numValue = parseFloat(otpValue);
                    if (!isNaN(numValue)) {
                        sum += numValue;
                        validCount++;
                    } else {
                        // Geçersiz değerleri gecikmeli say
                        sum += 0;
                        validCount++;
                    }
                }
            });

            // Ortalama hesapla ve yüzdeye çevir
            const average = validCount > 0 ? sum / validCount : 0;
            const percentage = Math.round(average * 100);
            const onTimeCount = oneCount; // Sadece 1 olanlar zamanında
            
            return {
                percentage: percentage,
                onTime: onTimeCount,
                total: validCount
            };
        }
        
        function getAllDelayCodes(groupedData) {
            return Object.values(groupedData)
                .map(group => ({
                    code: group.code,
                    description: group.code === 'N/A' ?
                        'Gecikme kodu belirtilmemiş ancak gecikme mevcut' :
                        (delayCodeDescriptions[group.code] || `Açıklama bulunamadı (Kod: ${group.code})`),
                    count: group.totalCount,
                    totalMinutes: group.totalMinutes,
                    avgMinutes: group.totalCount > 0 ? parseFloat((group.totalMinutes / group.totalCount).toFixed(1)) : 0
                }))
                .sort((a, b) => b.totalMinutes - a.totalMinutes) // Toplam dakikaya göre sırala
                .slice(0, 15); // Sadece ilk 15'ini al - AJET analizi için
        }
        
        function getTotalFlights(allRouteData) {
            // Cycle (Airborned) toplamını hesapla
            const columns = getColumnMappings();
            let totalAirborned = 0;
            
            allRouteData.forEach(row => {
                const airborned = parseNumberSafely(row['Cycle (Airborned)']);
                totalAirborned += airborned;
            });
            
            return totalAirborned;
        }
        
        function showResults(allDelayData, totalFlights, totalDelayRecords, startDate, endDate, preFilteredData, allFlightsForStats, startDateObj, endDateObj) {
            // NoData mesajını gizle ve stat kartlarını göster
            const noDataMsg = document.getElementById('noDataMessage');
            if (noDataMsg) {
                noDataMsg.style.display = 'none';
            }
            const statsContainer = document.getElementById('statsContainer');
            if (statsContainer) {
                const statCards = statsContainer.querySelectorAll('.stats-grid');
                statCards.forEach(card => card.style.display = '');
            }

            // AJET analizi için tüm gecikme verilerini hesapla
            const columns = getColumnMappings();

            // Performans: Önceden filtrelenmiş veriyi kullan
            const allFilteredData = preFilteredData;
            
            // Gecikme kayıt sayısı = STD 0 olanlar (gecikmeli uçuşlar)
            const delayedFlightsCount = allFilteredData.filter(row => {
                const stdDelay = parseNumberSafely(row[columns.totalDelayTime]);
                return stdDelay > 0;
            }).length;
            
            // Toplam gecikme dakikası = Departure Delay Time (Min.) toplamı
            const totalMinutes = allFilteredData.reduce((sum, row) => {
                return sum + (parseNumberSafely(row[columns.totalDelayTime]) || 0);
            }, 0);
            
            // Ortalama gecikme = Toplam gecikme / Gecikmeli uçuş sayısı
            const avgDelay = delayedFlightsCount > 0 ? (totalMinutes / delayedFlightsCount).toFixed(1) : '0.0';


            // Performans: allFlightsForStats zaten filtreli (tarih, airborne, rota), sadece ARR leg'i al
            const allFlightsForOTP = allFlightsForStats.filter(row => row['Leg State'] === 'ARR');

            // OTA ve Havalimanı bazlı OTP için TÜM rotaları dahil etmemiz gerekiyor
            // Sadece tarih ve airborne filtresi uygula
            const checkAllDep = selectedDeparture === 'ALL';
            const checkAllArr = selectedArrival === 'ALL';

            // PERFORMANCE: Kalkış OTA - Cached date check
            const allFlightsForDepartureOTA = excelData.filter(row => {
                const airborne = parseNumberSafely(row['Cycle (Airborned)']);
                if (airborne !== 1) return false;

                const legState = row['Leg State'];
                if (legState !== 'ARR') return false;

                const dateStr = row[columns.dateColumn];
                if (!dateStr) return false;

                let date;
                if (dateObjectCache.has(dateStr)) {
                    date = dateObjectCache.get(dateStr);
                } else {
                    const dateInfo = parseDate(dateStr);
                    if (!dateInfo) return false;
                    date = new Date(dateInfo.year, dateInfo.month - 1, dateInfo.day);
                    date.setHours(0, 0, 0, 0);
                    dateObjectCache.set(dateStr, date);
                }

                if (date < startDateObj || date > endDateObj) return false;

                const arrival = row[columns.arrivalColumn];
                return checkAllDep || arrival === selectedDeparture;
            });

            // PERFORMANCE: Kalkış meydanı OTP - Cached date check
            const allFlightsForDepartureAirportOTP = excelData.filter(row => {
                const airborne = parseNumberSafely(row['Cycle (Airborned)']);
                if (airborne !== 1) return false;

                const legState = row['Leg State'];
                if (legState !== 'ARR') return false;

                const dateStr = row[columns.dateColumn];
                if (!dateStr) return false;

                let date;
                if (dateObjectCache.has(dateStr)) {
                    date = dateObjectCache.get(dateStr);
                } else {
                    const dateInfo = parseDate(dateStr);
                    if (!dateInfo) return false;
                    date = new Date(dateInfo.year, dateInfo.month - 1, dateInfo.day);
                    date.setHours(0, 0, 0, 0);
                    dateObjectCache.set(dateStr, date);
                }

                if (date < startDateObj || date > endDateObj) return false;

                const departure = row[columns.departureColumn];
                return checkAllDep || departure === selectedDeparture;
            });
            

            
            // OTP hesaplamaları
            const departureOTPData = calculateOTPSimple(allFlightsForOTP, columns.departureOTP);
            const arrivalOTPData = calculateOTPSimple(allFlightsForOTP, columns.arrivalOTP);
            // Kalkış OTA hesaplaması (Kalkış meydanına varan uçuşlar)
            const departureOTAData = calculateOTPSimple(allFlightsForDepartureOTA, columns.arrivalOTP);
            // Kalkış meydanı OTP hesaplaması (Kalkış meydanından kalkan TÜM uçuşlar)
            const departureAirportOTPData = calculateOTPSimple(allFlightsForDepartureAirportOTP, columns.departureOTP);
            
            // Dinamik etiketler oluştur
            const routeLabel = getRouteDisplayName();
            const dateRangeLabel = startDate === endDate 
                ? `📅 ${formatDateDisplay(startDate)}` 
                : `📅 ${formatDateDisplay(startDate)} - ${formatDateDisplay(endDate)}`;
            
            // İstatik kartları güncelle
            document.getElementById('totalFlights').textContent = totalFlights.toLocaleString('tr-TR');
            document.getElementById('totalDelayRecords').textContent = delayedFlightsCount.toLocaleString('tr-TR');
            document.getElementById('totalMinutes').textContent = totalMinutes.toLocaleString('tr-TR');
            document.getElementById('avgDelay').textContent = avgDelay.toLocaleString('tr-TR');
            document.getElementById('departureOTP').textContent = departureOTPData.percentage + '%';
            document.getElementById('departureOTA').textContent = departureOTAData.percentage + '%';
            document.getElementById('departureAirportOTP').textContent = departureAirportOTPData.percentage + '%';
            document.getElementById('arrivalOTP').textContent = arrivalOTPData.percentage + '%';

            // Dinamik etiketleri güncelle - Havalimanı kodlarını kullan
            const depAirport = selectedDeparture === 'ALL' ? 'TÜMÜ' : selectedDeparture;
            const arrAirport = selectedArrival === 'ALL' ? 'TÜMÜ' : selectedArrival;

            // Kalkış OTA - Kalkış meydanına gelen uçaklar (yer hizmet performansı)
            document.getElementById('departureOTALabel').textContent = `${depAirport} OTA (${departureOTAData.onTime}/${departureOTAData.total})`;

            // Kalkış meydanı OTP - Kalkış meydanından kalkan TÜM uçaklar
            document.getElementById('departureAirportOTPLabel').textContent = `${depAirport} OTP (${departureAirportOTPData.onTime}/${departureAirportOTPData.total})`;

            // Rota bazlı Kalkış OTP
            document.getElementById('departureOTPLabel').textContent = `${depAirport}-${arrAirport} OTP (${departureOTPData.onTime}/${departureOTPData.total})`;

            // Rota bazlı Varış OTA
            document.getElementById('arrivalOTPLabel').textContent = `${depAirport}-${arrAirport} OTA (${arrivalOTPData.onTime}/${arrivalOTPData.total})`;
            document.getElementById('totalFlightsLabel').textContent = `Toplam Uçuş`;
            document.getElementById('totalDelayRecordsLabel').textContent = `Gecikme Kaydı`;
            document.getElementById('totalMinutesLabel').textContent = `Toplam Gecikme (dk)`;
            document.getElementById('avgDelayLabel').textContent = `Ortalama Gecikme (dk)`;
            
            // Başlıkları güncelle - AJET analizi için
            const chartTitle = document.getElementById('chartTitle');
            const tableTitle = document.getElementById('tableTitle');

            if (chartTitle) {
                chartTitle.textContent = `📊 ${routeLabel} ${dateRangeLabel} Top 15 Gecikme Analizi`;
            }
            if (tableTitle) {
                tableTitle.textContent = `📋 ${routeLabel} ${dateRangeLabel} Top 15 Detaylı Analizi`;
            }
            
            // UI elementlerini göster
            document.getElementById('statsContainer').style.display = 'grid';
            document.getElementById('chartContainer').style.display = 'block';
            document.getElementById('tableContainer').style.display = 'block';
            
            // Combo grafik oluştur (sadece top 15 için - AJET analizi)
            createComboChart(allDelayData);
            
            // Tablo oluştur (sadece top 15 için - AJET analizi)
            createTable(allDelayData);
        }
        
        function formatDateDisplay(dateString) {
            const date = new Date(dateString);
            return `${date.getDate().toString().padStart(2, '0')}.${(date.getMonth() + 1).toString().padStart(2, '0')}.${date.getFullYear()}`;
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
        
        function hideResults() {
            document.getElementById('statsContainer').style.display = 'none';
            document.getElementById('chartContainer').style.display = 'none';
            document.getElementById('tableContainer').style.display = 'none';
            
            if (chart) {
                chart.destroy();
                chart = null;
            }
        }
        
        function showNoData() {
            // Mesajı göster ama elementleri silme
            const statsContainer = document.getElementById('statsContainer');
            if (!statsContainer) return;

            statsContainer.style.display = 'block';

            // Geçici mesaj göster
            let noDataMsg = document.getElementById('noDataMessage');
            if (!noDataMsg) {
                noDataMsg = document.createElement('div');
                noDataMsg.id = 'noDataMessage';
                noDataMsg.className = 'no-data';
                noDataMsg.style.gridColumn = '1 / -1'; // Tüm sütunları kapla
                noDataMsg.style.textAlign = 'center';
                noDataMsg.style.padding = '32px';
                noDataMsg.style.color = 'var(--text-secondary)';
                statsContainer.insertBefore(noDataMsg, statsContainer.firstChild);
            }
            noDataMsg.textContent = 'Seçilen kriterlere uygun gecikme verisi bulunamadı.';
            noDataMsg.style.display = 'block';

            // Stat kartlarını gizle
            const statCards = statsContainer.querySelectorAll('.stats-grid');
            statCards.forEach(card => card.style.display = 'none');
        }
        
        function createComboChart(data) {
            const ctx = document.getElementById('delayChart').getContext('2d');
            
            if (chart) {
                chart.destroy();
            }
            
            // Verileri hazırla
            const labels = data.map(item => item.code);
            const totalMinutesData = data.map(item => item.totalMinutes);
            const countData = data.map(item => item.count);
            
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
                                    return `Gecikme Kodu: ${data[index].code}`;
                                },
                                beforeBody: function(context) {
                                    const index = context[0].dataIndex;
                                    const desc = data[index].description;
                                    return desc.length > 60 ? desc.substring(0, 60) + '...' : desc;
                                },
                                label: function(context) {
                                    const index = context.dataIndex;
                                    const item = data[index];

                                    if (context.dataset.label === 'Toplam Dakika') {
                                        return `Toplam Dakika: ${item.totalMinutes.toLocaleString('tr-TR')}`;
                                    } else {
                                        return `Adet: ${item.count.toLocaleString('tr-TR')}`;
                                    }
                                },
                                afterLabel: function(context) {
                                    const index = context.dataIndex;
                                    const item = data[index];
                                    return `Ortalama: ${item.avgMinutes.toFixed(1)} dakika`;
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
        
        function createTable(data) {
            const tbody = document.querySelector('#resultsTable tbody');
            tbody.innerHTML = '';

            // PERFORMANCE: DocumentFragment kullan - DOM manipülasyonunu azalt
            const fragment = document.createDocumentFragment();

            data.forEach((item, index) => {
                const row = document.createElement('tr');
                row.innerHTML = `
                    <td style="font-weight: 600; color: var(--text-primary);">${index + 1}</td>
                    <td><span style="color: var(--primary); font-weight: 600;">${item.code}</span></td>
                    <td style="color: var(--text-secondary);">${item.description}</td>
                    <td style="font-weight: 600; color: var(--text-primary);">${item.count.toLocaleString('tr-TR')}</td>
                    <td style="font-weight: 600; color: #14B8A6;">${item.totalMinutes.toLocaleString('tr-TR')}</td>
                    <td style="font-weight: 600; color: #F97316;">${item.avgMinutes.toLocaleString('tr-TR')}</td>
                `;

                row.addEventListener('mouseenter', function() {
                    this.style.backgroundColor = 'var(--background-hover)';
                });

                row.addEventListener('mouseleave', function() {
                    this.style.backgroundColor = '';
                });

                fragment.appendChild(row);
            });

            // PERFORMANCE: Tek seferde DOM'a ekle
            tbody.appendChild(fragment);
        }
        
        document.addEventListener('DOMContentLoaded', function() {
            // AJET Performans Monitörü v4 - OPTIMIZED for 200K+ Rows
            // Ready for high-performance data analysis
        });
        
        window.addEventListener('error', function(e) {
            alert('Beklenmeyen bir hata oluştu. Lütfen dosya formatını kontrol edin.');
        });
