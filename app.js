// ============================================================
// INDEXEDDB UTILITY HELPERS FOR OFFLINE FILE CACHING
// ============================================================
const dbName = "KSDB_Database";
const storeName = "files_store";

function getDB() {
    return new Promise((resolve, reject) => {
        const request = indexedDB.open(dbName, 1);
        request.onupgradeneeded = (e) => {
            const db = e.target.result;
            if (!db.objectStoreNames.contains(storeName)) {
                db.createObjectStore(storeName);
            }
        };
        request.onsuccess = (e) => resolve(e.target.result);
        request.onerror = (e) => reject(e.target.error);
    });
}

async function dbGet(key) {
    const db = await getDB();
    return new Promise((resolve, reject) => {
        const tx = db.transaction(storeName, "readonly");
        const store = tx.objectStore(storeName);
        const request = store.get(key);
        request.onsuccess = () => resolve(request.result);
        request.onerror = () => reject(request.error);
    });
}

async function dbSet(key, value) {
    const db = await getDB();
    return new Promise((resolve, reject) => {
        const tx = db.transaction(storeName, "readwrite");
        const store = tx.objectStore(storeName);
        const request = store.put(value, key);
        request.onsuccess = () => resolve();
        request.onerror = () => reject(request.error);
    });
}

async function dbClear() {
    const db = await getDB();
    return new Promise((resolve, reject) => {
        const tx = db.transaction(storeName, "readwrite");
        const store = tx.objectStore(storeName);
        const request = store.clear();
        request.onsuccess = () => resolve();
        request.onerror = () => reject(request.error);
    });
}

// Application State
const state = {
    fileInventory: null,
    fileCatalog: null,
    inventoryData: [],
    catalogMap: {}, // key: cleaned ItemCode, value: itemObject
    comparedResults: [],
    currentPage: 1,
    rowsPerPage: 25,
    activeFilter: 'all', // 'all', 'mismatch', 'match'
    searchQuery: '',
    selectedRow: null,
    inventoryFileName: "",
    catalogFileName: "",
    hasInventoryData: false,
    hasCatalogData: false,
    currentGuideStep: 1,
    headerFilters: {
        mãSanPham: '',
        tênSảnPhẩm: '',
        nhómSP: [],
        sốLượngTồn: '',
        sốLô: '',
        hạnSửDụng: '',
        lpn: '',
        vịTrí: '',
        khuVựcLưuTrữHiệnTại: '',
        phânLoạiKSDB: [],
        hànhĐộng: [],
        phânChiaKhuVực: []
    }
};

// Storage Compression Maps & Helpers for robust local caching within 5MB limit
const KEY_MAP = {
    mãSanPham: 'm',
    tênSảnPhẩm: 't',
    nhómSP: 'n',
    sốLượngTồn: 's',
    sốLô: 'l',
    hạnSửDụng: 'h',
    khuVựcLưuTrữHiệnTại: 'k',
    khuVựcTheoDanhMục: 'd',
    zone: 'z',
    phânLoạiKSDB: 'p',
    hànhĐộng: 'a',
    phânChiaKhuVực: 'r',
    vịTrí: 'v',
    đãKhớp: 'c',
    lpn: 'x'
};

const REV_KEY_MAP = {
    m: 'mãSanPham',
    t: 'tênSảnPhẩm',
    n: 'nhómSP',
    s: 'sốLượngTồn',
    l: 'sốLô',
    h: 'hạnSửDụng',
    k: 'khuVựcLưuTrữHiệnTại',
    d: 'khuVựcTheoDanhMục',
    z: 'zone',
    p: 'phânLoạiKSDB',
    a: 'hànhĐộng',
    r: 'phânChiaKhuVực',
    v: 'vịTrí',
    c: 'đãKhớp',
    x: 'lpn'
};

function compressResults(results) {
    return results.map(row => {
        const compressed = {};
        for (const key in row) {
            if (KEY_MAP[key] !== undefined) {
                compressed[KEY_MAP[key]] = row[key];
            }
        }
        return compressed;
    });
}

function decompressResults(compressedList) {
    return compressedList.map(row => {
        const decompressed = {};
        for (const key in row) {
            if (REV_KEY_MAP[key] !== undefined) {
                decompressed[REV_KEY_MAP[key]] = row[key];
            }
        }
        return decompressed;
    });
}

// ═══════════════════════════════════════════════════════════════════════════════
// KSDB RULE LOOKUP TABLES
// Mirrors the two VLOOKUP steps in the Excel CHECK ZONE formula:
//   Step 1 → col M:N  (exact location → zone)
//   Step 2 → col H:J  (exact storage area → zone, Vlookup value)
// ═══════════════════════════════════════════════════════════════════════════════

// Step 1: Exact Vị trí (Location) → Zone  [Sheet Rule KSDB, col M → N]
const LOCATION_ZONE_MAP = {
    "Q26-01-2-1": "Thuốc độc",
    "Q26-02-2-1": "Thuốc độc",
    "Q26-03-2-1": "Thuốc độc",
    "Q26-01-2-2": "Thuốc cấm",
    "Q26-02-2-2": "Thuốc cấm",
    "Q26-03-2-2": "Thuốc cấm",
    "Q26-01-3-1": "KSDB - phối hợp",
    "Q26-02-3-1": "KSDB - phối hợp",
    "Q26-03-3-1": "KSDB - phối hợp",
    "QM4-01-1-1": "Không KSDB",
};

// Step 2: Exact KV Lưu trữ (Storage Area) → Zone Vlookup value  [Sheet Rule KSDB, col H → J]
// "ALL (...)" means any product type is accepted in that zone → always TRUE in CHECK ZONE
const _ALL = "ALL (Thuốc độc, Thuốc cấm, KSDB - phối hợp, Không KSDB)";
const STORAGE_AREA_ZONE_MAP = {
    // ── Khu vực ALL (mọi phân loại đều được phép) ───────────────────────────
    "A/C RETURN AFTER DELIVERY AREA (RAD)": _ALL,
    "HÀNG TRẢ VỀ":                          _ALL,
    "KV ĐANG DÁN TEM":                      _ALL,
    "KV HÀNG LẠNH CÁCH LY":                 _ALL,
    "RECEIVING":                             _ALL,
    "SHIPPING":                              _ALL,
    "TRANSFER":                              _ALL,
    "KV HÀNG THIẾU":                         _ALL,
    "KV HÀNG BỊ LOẠI":                       _ALL,
    "KV HÀNG CÁCH LY":                       _ALL,
    "KV HÀNG THU HỒI":                       _ALL,
    "RECEIVING AND SHIPPING DOCK":           _ALL,
    "KV HÀNG BẢO QUẢN PHASE 2":              _ALL,
    "NOTUSE":                                _ALL,

    // ── Thuốc độc ────────────────────────────────────────────────────────────
    "KHU VỰC HÀNG GIÁ TRỊ CAO - THUỐC ĐỘC":       "Thuốc độc",
    "KHU VỰC HÀNG LẠNH GIÁ TRỊ CAO - THUỐC ĐỘC":  "Thuốc độc",
    "KV HÀNG ĐỘC":                                   "Thuốc độc",
    "KV HÀNG ĐỘC LẠNH":                              "Thuốc độc",

    // ── Thuốc cấm ────────────────────────────────────────────────────────────
    "KV BỊ CẤM SỬ DỤNG TRONG MỘT SỐ NGÀNH, LĨNH VỰC": "Thuốc cấm",

    // ── Không KSDB (không kiểm soát đặc biệt) ───────────────────────────────
    "KHU VỰC HÀNG GIÁ TRỊ CAO":   "Không KSDB",
    "KHU VỰC HÀNG LẠNH GIÁ TRỊ CAO": "Không KSDB",
    "KV BAO BÌ":                    "Không KSDB",
    "KV BẢO QUẢN":                  "Không KSDB",
    "KV HÀNG BQDV":                 "Không KSDB",
    "KV HÀNG BQDV-JNJ":             "Không KSDB",
    "KV HÀNG BQDV-UPJOHN":          "Không KSDB",
    "KV HÀNG CHỜ LÀM TEM":          "Không KSDB",
    "KV HÀNG HÃNG DUYỆT BÁN":       "Không KSDB",
    "KV HÀNG KHUYẾN MÃI":           "Không KSDB",
    "KV HÀNG LẠNH":                 "Không KSDB",
    "KV HÀNG NXT PHÍ":              "Không KSDB",
    "KV HÀNG VẮC XIN":              "Không KSDB",
    "KV MỸ PHẨM & THẨM MỸ":        "Không KSDB",
    "KV NHẶT HÀNG KỆ CON LĂN":      "Không KSDB",
    "KV NHẶT HÀNG LẺ":              "Không KSDB",
    "KV NHẶT HÀNG SỈ":              "Không KSDB",
    "KV TEM TOA":                    "Không KSDB",
    "KV THIẾT BỊ Y TẾ":             "Không KSDB",
    "KV THỰC PHẨM CHỨC NĂNG":       "Không KSDB",
    "KV VẬT TƯ TIÊU HAO":           "Không KSDB",
};

// DOM Elements
const elements = {
    dropzoneInventory: document.getElementById('dropzone-inventory'),
    dropzoneCatalog: document.getElementById('dropzone-catalog'),
    fileInputInventory: document.getElementById('file-inventory'),
    fileInputCatalog: document.getElementById('file-catalog'),
    resultsPanel: document.getElementById('results-panel'),
    tableBody: document.getElementById('table-body'),
    btnExport: document.getElementById('btn-export'),
    searchInput: document.getElementById('search-input'),
    paginationInfo: document.getElementById('pagination-info'),
    pagePrev: document.getElementById('page-prev'),
    pageNext: document.getElementById('page-next'),
    pageNumbers: document.getElementById('page-numbers'),
    detailModal: document.getElementById('detail-modal'),
    modalBody: document.getElementById('modal-body'),
    modalClose: document.getElementById('modal-close'),
    changeFilesBtn: document.getElementById('change-files-btn'),
    btnProcess: document.getElementById('btn-process'),
    processContainer: document.getElementById('process-container'),
    
    // User guide elements
    guideBtn: document.getElementById('guide-btn'),
    guideModal: document.getElementById('guide-modal'),
    guideModalClose: document.getElementById('guide-modal-close'),
    guidePrev: document.getElementById('guide-prev'),
    guideNext: document.getElementById('guide-next'),
    guideStepIndicator: document.getElementById('guide-step-indicator'),
    
    // Compact inline stats
    statTotal: document.getElementById('stat-total'),
    statMismatch: document.getElementById('stat-mismatch'),
    statMatch: document.getElementById('stat-match'),
    statRate: document.getElementById('stat-rate')
};

// Register Drag and Drop Events
setupDragAndDrop(elements.dropzoneInventory, elements.fileInputInventory, 'fileInventory');
setupDragAndDrop(elements.dropzoneCatalog, elements.fileInputCatalog, 'fileCatalog');

function setupDragAndDrop(dropzone, fileInput, stateFileKey) {
    dropzone.addEventListener('click', () => fileInput.click());
    
    fileInput.addEventListener('change', (e) => {
        if (e.target.files.length > 0) {
            handleFileSelect(e.target.files[0], dropzone, stateFileKey);
        }
    });
    
    dropzone.addEventListener('dragover', (e) => {
        e.preventDefault();
        dropzone.classList.add('dragover');
    });
    
    dropzone.addEventListener('dragleave', () => {
        dropzone.classList.remove('dragover');
    });
    
    dropzone.addEventListener('drop', (e) => {
        e.preventDefault();
        dropzone.classList.remove('dragover');
        if (e.dataTransfer.files.length > 0) {
            handleFileSelect(e.dataTransfer.files[0], dropzone, stateFileKey);
            fileInput.files = e.dataTransfer.files;
        }
    });
}

function showFileLoaded(dropzone, filename) {
    const fileInfo = dropzone.querySelector('.file-info');
    fileInfo.style.display = 'flex';
    fileInfo.className = 'file-info';
    fileInfo.innerHTML = `✅ Loaded: <strong>${filename}</strong> <span style="font-size: 0.7rem; opacity: 0.7; margin-left: 0.5rem;">(Click/drag & drop new file to replace)</span>`;
}

function updateProcessButtonState() {
    if (state.hasInventoryData && state.hasCatalogData) {
        elements.btnProcess.disabled = false;
    } else {
        elements.btnProcess.disabled = true;
    }
}

function handleFileSelect(file, dropzone, stateFileKey) {
    const fileInfo = dropzone.querySelector('.file-info');
    
    // Check if XLSX file
    if (!file.name.endsWith('.xlsx') && !file.name.endsWith('.xls')) {
        fileInfo.style.display = 'flex';
        fileInfo.className = 'file-info error';
        fileInfo.innerHTML = '⚠️ Invalid format! Only Excel files (.xlsx, .xls) are accepted.';
        return;
    }
    
    // Show parsing status
    fileInfo.style.display = 'flex';
    fileInfo.className = 'file-info';
    fileInfo.innerHTML = `⏳ Reading data: <strong>${file.name}</strong>...`;
    
    const reader = new FileReader();
    reader.onload = async function(e) {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array', cellDates: true });
            
            if (stateFileKey === 'fileInventory') {
                const sheetName = workbook.SheetNames[0];
                const sheet = workbook.Sheets[sheetName];
                const parsedData = findHeaderRowAndParse(sheet);
                
                state.inventoryData = parsedData;
                state.inventoryFileName = file.name;
                state.hasInventoryData = true;
                
                // Save to IndexedDB
                await dbSet('inventory_data', parsedData);
                await dbSet('inventory_filename', file.name);
                
                showFileLoaded(dropzone, file.name);
            } else if (stateFileKey === 'fileCatalog') {
                const tempCatalogMap = {};
                
                workbook.SheetNames.forEach(sheetName => {
                    const sheet = workbook.Sheets[sheetName];
                    const parsedData = findHeaderRowAndParse(sheet);
                    
                    parsedData.forEach(item => {
                        const rawCode = getObjectValueByKeyPart(item, "Mã sản phẩm");
                        if (rawCode) {
                            const cleanedCode = String(rawCode).trim().toUpperCase();
                            tempCatalogMap[cleanedCode] = item;
                        }
                    });
                });
                
                state.catalogMap = tempCatalogMap;
                state.catalogFileName = file.name;
                state.hasCatalogData = true;
                
                // Save to IndexedDB
                await dbSet('catalog_data', tempCatalogMap);
                await dbSet('catalog_filename', file.name);
                
                showFileLoaded(dropzone, file.name);
            }
            
            updateProcessButtonState();
        } catch (err) {
            console.error(err);
            fileInfo.className = 'file-info error';
            fileInfo.innerHTML = `⚠️ Lỗi khi đọc file: ${err.message}`;
        }
    };
    
    reader.readAsArrayBuffer(file);
}

// Global Excel date and cell formatter helpers
function getObjectValueByKeyPart(obj, keyPart) {
    const keys = Object.keys(obj);
    const matchedKey = keys.find(k => k.toLowerCase().includes(keyPart.toLowerCase()));
    return matchedKey ? obj[matchedKey] : undefined;
}

function formatExcelDate(val) {
    if (val === undefined || val === null) return '_';
    
    if (val instanceof Date) {
        return formatDate(val);
    }
    
    if (typeof val === 'number') {
        // Excel serial date representation
        const date = new Date((val - 25569) * 86400 * 1000);
        return formatDate(date);
    }
    
    if (typeof val === 'string') {
        const trimmed = val.trim();
        if (!trimmed || trimmed === '_') return '_';
        
        // Check for specific timestamp formats (e.g. "2099-12-31 11:00:00")
        const parsedDate = new Date(trimmed);
        if (!isNaN(parsedDate.getTime())) {
            return formatDate(parsedDate);
        }
        return trimmed;
    }
    
    return String(val);
}

function formatDate(d) {
    const day = String(d.getDate()).padStart(2, '0');
    const month = String(d.getMonth() + 1).padStart(2, '0');
    const year = d.getFullYear();
    return `${day}/${month}/${year}`;
}

// Robust worksheet header finder and parser
function findHeaderRowAndParse(sheet) {
    const json = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
    let headerRowIndex = 0;
    
    // Try to find row with "Mã sản phẩm" or "Item code"
    for (let i = 0; i < Math.min(15, json.length); i++) {
        const row = json[i];
        if (row && row.some(cell => typeof cell === 'string' && cell.toLowerCase().includes('mã sản phẩm'))) {
            headerRowIndex = i;
            break;
        }
    }
    
    const rawHeaders = json[headerRowIndex] || [];
    const headers = rawHeaders.map(h => String(h || '').trim());
    
    const data = [];
    for (let i = headerRowIndex + 1; i < json.length; i++) {
        const row = json[i];
        if (!row || row.length === 0) continue;
        
        // Skip repeated header rows
        if (row.some(cell => typeof cell === 'string' && cell.toLowerCase().includes('mã sản phẩm'))) {
            continue;
        }
        
        // Check if row is blank
        const isBlank = row.every(cell => cell === '' || cell === null || cell === undefined);
        if (isBlank) continue;
        
        const obj = {};
        headers.forEach((h, idx) => {
            if (h) obj[h] = row[idx];
        });
        
        // Add row index context for debugging
        obj.__rowIndex = i + 1;
        data.push(obj);
    }
    return data;
}

// The Reconcile Engine core logic
function reconcileData() {
    state.comparedResults = [];
    
    state.inventoryData.forEach(row => {
        // Extract raw fields from inventory record
        const itemCodeRaw = getObjectValueByKeyPart(row, "Mã sản phẩm");
        if (!itemCodeRaw) return; // Skip invalid rows without item code
        
        const itemCode = String(itemCodeRaw).normalize('NFC').trim();
        const cleanedCode = itemCode.toUpperCase();
        
        const itemName = String(getObjectValueByKeyPart(row, "Tên Sản phẩm") || '').normalize('NFC').trim();
        const itemGroup = String(getObjectValueByKeyPart(row, "Nhóm SP") || '').normalize('NFC').trim();
        
        const qtyRaw = getObjectValueByKeyPart(row, "Số lượng tồn chi tiết");
        const qty = qtyRaw !== undefined && qtyRaw !== null ? Number(qtyRaw) : 0;
        
        const batchNo = String(getObjectValueByKeyPart(row, "Số Lô") || '').normalize('NFC').trim();
        
        const rawExpiryDate = getObjectValueByKeyPart(row, "Hạn sử dụng");
        const expiryDate = formatExcelDate(rawExpiryDate);
        
        const storageArea = String(getObjectValueByKeyPart(row, "KV Lưu trữ") || '').normalize('NFC').trim();
        const location = String(getObjectValueByKeyPart(row, "Vị trí") || '').normalize('NFC').trim();
        const lpn = String(getObjectValueByKeyPart(row, "Mã Kiểm soát") || '').normalize('NFC').trim();
        
        // Look up item in catalog
        const catalogItem = state.catalogMap[cleanedCode];
        
        // Rule H: Khu vực theo danh mục
        // "các mã không có trong danh mục để 'NA'"
        let catalogArea = "NA";
        if (catalogItem) {
            const area = getObjectValueByKeyPart(catalogItem, "KV Lưu trữ");
            if (area !== undefined && area !== null && String(area).trim() !== "") {
                catalogArea = String(area).normalize('NFC').trim();
            }
        }
        
        // Rule I: Zone calculation
        // Mirrors Excel: =IFERROR(VLOOKUP(Location, M:N, 2, 0), IFERROR(VLOOKUP(StorageArea, H:J, 3, 0), "Không KSDB"))
        const upperLocation = location.toUpperCase().trim();
        let zone;
        
        // Step 1 – exact match on Vị trí (Location) → col M:N
        if (LOCATION_ZONE_MAP[upperLocation]) {
            zone = LOCATION_ZONE_MAP[upperLocation];
        } else {
            // Step 2 – exact match on KV Lưu trữ (Storage Area) → col H:J
            const upperStorageArea = storageArea.toUpperCase().trim();
            zone = STORAGE_AREA_ZONE_MAP[upperStorageArea] || "Không KSDB";
        }
        
        // Rule J: Phân loại KSDB
        let ksdbClass = "Không KSDB";
        if (catalogItem) {
            const rawKsdb = getObjectValueByKeyPart(catalogItem, "kiểm soát đặc biệt") || 
                            getObjectValueByKeyPart(catalogItem, "KSDB") || 
                            getObjectValueByKeyPart(catalogItem, "KSĐB");
            
            if (rawKsdb) {
                const ksdbStr = String(rawKsdb).normalize('NFC').toUpperCase();
                if (ksdbStr.includes("CẤM")) {
                    ksdbClass = "Thuốc cấm";
                } else if (ksdbStr.includes("ĐỘC")) {
                    ksdbClass = "Thuốc độc";
                }
            }
        }
        
        // Rule K: Hành động
        // Mirrors Excel: =IF(V="","-", IFERROR(IF(SEARCH(AB, AA, 1)>0, TRUE, FALSE), "Chuyển sang KV " & AB))
        // SEARCH in Excel = case-insensitive substring → we use .toUpperCase().includes()
        // Special case: zone = "ALL (...)" means ANY ksdbClass is accepted → always Khớp
        let action;
        if (!storageArea.trim()) {
            action = "-";
        } else {
            const zoneUpper = zone.toUpperCase();
            const ksdbUpper = ksdbClass.toUpperCase();
            action = zoneUpper.includes(ksdbUpper) ? "Khớp dữ liệu" : `Chuyển sang khu vực ${ksdbClass}`;
        }
        
        // Rule L: Phân chia khu vực -> Team
        let region = "NA";
        const upperStorageArea = storageArea.toUpperCase().trim();
        if (upperLocation.startsWith("B") && upperStorageArea.includes("GIÁ TRỊ CAO")) {
            region = "Kho Lẻ";
        } else if (upperLocation.startsWith("QC") || upperLocation.startsWith("C")) {
            region = "Kho Lạnh";
        } else if (upperLocation.startsWith("B") || upperLocation.startsWith("Q")) {
            region = "Kho Nhập";
        } else if (upperLocation.startsWith("M") || upperLocation.startsWith("F")) {
            region = "Kho Lẻ";
        } else if (upperLocation.startsWith("T")) {
            region = "ĐGC2";
        }
        
        // Push reconciled record
        state.comparedResults.push({
            mãSanPham: itemCode,
            tênSảnPhẩm: itemName,
            nhómSP: itemGroup,
            sốLượngTồn: qty,
            sốLô: batchNo,
            hạnSửDụng: expiryDate,
            lpn: lpn,
            khuVựcLưuTrữHiệnTại: storageArea,
            khuVựcTheoDanhMục: catalogArea,
            zone: zone,
            phânLoạiKSDB: ksdbClass,
            hànhĐộng: action,
            phânChiaKhuVực: region,
            
            // Raw properties for the modal detail view
            vịTrí: location,
            đãKhớp: action === "Khớp dữ liệu"
        });
    });
    
    // Update dashboard statistics
    updateStatistics();
    
    // Cache to localStorage securely with compression
    try {
        const compressed = compressResults(state.comparedResults);
        localStorage.setItem('ksdb_compared_results', JSON.stringify(compressed));
        localStorage.setItem('ksdb_has_data', 'true');
    } catch (err) {
        console.warn('Could not cache results to localStorage:', err);
    }
    
    // Toggle layout body state to collapse header & expand table!
    document.body.classList.add('has-data');
    
    // Populate header filters options based on comparedResults
    populateHeaderFilterOptions();
    
    // Render first page
    state.currentPage = 1;
    renderTable();
    
    // Smooth scroll to results panel
    elements.resultsPanel.scrollIntoView({ behavior: 'smooth' });
}

// Compute and render stats
function updateStatistics() {
    const total = state.comparedResults.length;
    const mismatches = state.comparedResults.filter(r => !r.đãKhớp).length;
    const matches = total - mismatches;
    const rate = total > 0 ? ((matches / total) * 100).toFixed(1) : 0;
    
    elements.statTotal.textContent = total.toLocaleString('vi-VN');
    elements.statMismatch.textContent = mismatches.toLocaleString('vi-VN');
    elements.statMatch.textContent = matches.toLocaleString('vi-VN');
    elements.statRate.textContent = `${rate}%`;
}

// Reset files and layout (Toggle back to upload screen, keep stored files in cache)
elements.changeFilesBtn.addEventListener('click', () => {
    // Reset column header filters
    resetHeaderFilters();
    
    // Hide results panel and show upload panel
    document.body.classList.remove('has-data');
    
    // Update process button state
    updateProcessButtonState();
});

// Filter and search computation
function getFilteredData() {
    let data = state.comparedResults;
    
    // Apply search query (Item code, name, location, LPN, or group)
    if (state.searchQuery.trim() !== '') {
        const query = state.searchQuery.toLowerCase().trim();
        data = data.filter(r => 
            String(r.mãSanPham).toLowerCase().includes(query) ||
            String(r.tênSảnPhẩm).toLowerCase().includes(query) ||
            String(r.vịTrí).toLowerCase().includes(query) ||
            String(r.lpn).toLowerCase().includes(query) ||
            String(r.nhómSP).toLowerCase().includes(query) ||
            String(r.phânLoạiKSDB).toLowerCase().includes(query)
        );
    }
    
    // Apply column-specific header filters
    if (state.headerFilters) {
        Object.keys(state.headerFilters).forEach(key => {
            const val = state.headerFilters[key];
            if (val !== undefined && val !== null) {
                if (Array.isArray(val)) {
                    if (val.length > 0) {
                        data = data.filter(r => {
                            let cellVal = r[key];
                            if (key === 'phânChiaKhuVực' && (!cellVal || cellVal === 'Empty')) {
                                cellVal = 'NA';
                            }
                            return cellVal !== undefined && cellVal !== null && val.includes(String(cellVal));
                        });
                    }
                } else if (val !== '') {
                    const lowerVal = val.toLowerCase().trim();
                    data = data.filter(r => {
                        const cellVal = r[key];
                        return cellVal !== undefined && cellVal !== null && String(cellVal).toLowerCase().includes(lowerVal);
                    });
                }
            }
        });
    }
    
    return data;
}

// Filter and search computation EXCEPT for a specific column (used for cascading filters)
function getFilteredDataExcept(exceptCol) {
    let data = state.comparedResults;
    
    // Apply search query (Item code, name, location, or group)
    if (state.searchQuery.trim() !== '') {
        const query = state.searchQuery.toLowerCase().trim();
        data = data.filter(r => 
            String(r.mãSanPham).toLowerCase().includes(query) ||
            String(r.tênSảnPhẩm).toLowerCase().includes(query) ||
            String(r.vịTrí).toLowerCase().includes(query) ||
            String(r.lpn).toLowerCase().includes(query) ||
            String(r.nhómSP).toLowerCase().includes(query) ||
            String(r.phânLoạiKSDB).toLowerCase().includes(query)
        );
    }
    
    // Apply column-specific header filters EXCEPT the current column
    if (state.headerFilters) {
        Object.keys(state.headerFilters).forEach(key => {
            if (key === exceptCol) return; // Skip this filter
            
            const val = state.headerFilters[key];
            if (val !== undefined && val !== null) {
                if (Array.isArray(val)) {
                    if (val.length > 0) {
                        data = data.filter(r => {
                            let cellVal = r[key];
                            if (key === 'phânChiaKhuVực' && (!cellVal || cellVal === 'Empty')) {
                                cellVal = 'NA';
                            }
                            return cellVal !== undefined && cellVal !== null && val.includes(String(cellVal));
                        });
                    }
                } else if (val !== '') {
                    const lowerVal = val.toLowerCase().trim();
                    data = data.filter(r => {
                        const cellVal = r[key];
                        return cellVal !== undefined && cellVal !== null && String(cellVal).toLowerCase().includes(lowerVal);
                    });
                }
            }
        });
    }
    
    return data;
}

// Render data table with 12 columns (adds location next to expiry date, removes catalog area)
function renderTable() {
    // Populate header filter options dynamically, excluding the active open dropdown
    populateHeaderFilterOptions(true);

    const filteredData = getFilteredData();
    const totalRecords = filteredData.length;
    const totalPages = Math.ceil(totalRecords / state.rowsPerPage) || 1;
    
    // Page boundaries check
    if (state.currentPage > totalPages) state.currentPage = totalPages;
    if (state.currentPage < 1) state.currentPage = 1;
    
    const startIndex = (state.currentPage - 1) * state.rowsPerPage;
    const endIndex = Math.min(startIndex + state.rowsPerPage, totalRecords);
    
    // Build table rows
    elements.tableBody.innerHTML = '';
    
    if (totalRecords === 0) {
        elements.tableBody.innerHTML = `
            <tr>
                <td colspan="12" style="text-align: center; padding: 3rem; color: var(--text-muted);">
                    🔍 No records found matching the filter criteria.
                </td>
            </tr>
        `;
        elements.paginationInfo.textContent = 'Showing 0 rows';
        updatePaginationButtons(1, 1);
        return;
    }
    
    const pageData = filteredData.slice(startIndex, endIndex);
    
    pageData.forEach((row) => {
        const tr = document.createElement('tr');
        if (!row.đãKhớp) {
            tr.className = 'mismatch-row';
        }
        
        // Format action badge
        let actionBadgeClass = 'badge-success';
        if (!row.đãKhớp) {
            actionBadgeClass = 'badge-danger';
        }
        
        // Location region badge class
        let regionBadgeClass = 'badge-secondary';
        if (row.phânChiaKhuVực === 'Kho Lạnh') regionBadgeClass = 'badge-info';
        else if (row.phânChiaKhuVực === 'Kho Nhập') regionBadgeClass = 'badge-primary';
        else if (row.phânChiaKhuVực === 'Kho Lẻ') regionBadgeClass = 'badge-success';
        else if (row.phânChiaKhuVực === 'ĐGC2') regionBadgeClass = 'badge-warning';

        // Render cell structure (12 Columns, Vị trí right next to Hạn sử dụng, custom classes and div wrap for beautiful text wrap fitting)
        tr.innerHTML = `
            <td class="col-code">${row.mãSanPham}</td>
            <td class="col-name" title="${row.tênSảnPhẩm}"><div class="wrap-text">${row.tênSảnPhẩm}</div></td>
            <td class="col-group">${row.nhómSP || 'Empty'}</td>
            <td class="col-qty">${row.sốLượngTồn.toLocaleString('en-US')}</td>
            <td class="col-batch"><code>${row.sốLô}</code></td>
            <td class="col-expiry">${row.hạnSửDụng}</td>
            <td class="col-lpn">${row.lpn || 'NA'}</td>
            <td class="col-location">${row.vịTrí}</td>
            <td class="col-area-current"><div class="wrap-text">${row.khuVựcLưuTrữHiệnTại}</div></td>
            <td class="col-ksdb">${row.phânLoạiKSDB}</td>
            <td class="col-action" style="color: ${row.đãKhớp ? 'var(--success)' : 'var(--danger)'}; font-weight: 600;">${row.hànhĐộng}</td>
            <td class="col-region">${(!row.phânChiaKhuVực || row.phânChiaKhuVực === 'Empty') ? 'NA' : row.phânChiaKhuVực}</td>
        `;
        
        // Add double-click to inspect detailed modal
        tr.addEventListener('dblclick', () => showRowDetails(row));
        tr.style.cursor = 'pointer';
        
        elements.tableBody.appendChild(tr);
    });
    
    // Update pagination status text
    elements.paginationInfo.innerHTML = `Showing <strong>${startIndex + 1} - ${endIndex}</strong> of <strong>${totalRecords.toLocaleString('en-US')}</strong> rows`;
    
    updatePaginationButtons(state.currentPage, totalPages);
}

// Generate pagination buttons
function updatePaginationButtons(current, total) {
    elements.pagePrev.disabled = current === 1;
    elements.pageNext.disabled = current === total;
    
    elements.pageNumbers.innerHTML = '';
    
    // Limit page numbers displayed (sliding window of 5 pages)
    let startPage = Math.max(1, current - 2);
    let endPage = Math.min(total, startPage + 4);
    
    if (endPage - startPage < 4) {
        startPage = Math.max(1, endPage - 4);
    }
    
    for (let i = startPage; i <= endPage; i++) {
        const btn = document.createElement('button');
        btn.className = `page-btn ${i === current ? 'active' : ''}`;
        btn.textContent = i;
        btn.addEventListener('click', () => {
            state.currentPage = i;
            renderTable();
        });
        elements.pageNumbers.appendChild(btn);
    }
}

// Inspect modal trigger
function showRowDetails(row) {
    state.selectedRow = row;
    
    elements.modalBody.innerHTML = `
        <div class="detail-grid">
            <div class="detail-item">
                <div class="detail-label">Item Code</div>
                <div class="detail-val" style="font-size: 1.1rem; font-weight: 700; color: var(--primary);">${row.mãSanPham}</div>
            </div>
            <div class="detail-item">
                <div class="detail-label">Physical Location</div>
                <div class="detail-val" style="font-size: 1.1rem; font-weight: 700; color: var(--text-primary);">${row.vịTrí}</div>
            </div>
            <div class="detail-item full-width">
                <div class="detail-label">Item Description</div>
                <div class="detail-val">${row.tênSảnPhẩm}</div>
            </div>
            <div class="detail-item">
                <div class="detail-label">Item Group</div>
                <div class="detail-val">${row.nhómSP || 'Empty'}</div>
            </div>
            <div class="detail-item">
                <div class="detail-label">Stock Qty</div>
                <div class="detail-val" style="font-weight: 700;">${row.sốLượngTồn.toLocaleString('en-US')}</div>
            </div>
            <div class="detail-item">
                <div class="detail-label">Batch No.</div>
                <div class="detail-val"><code>${row.sốLô}</code></div>
            </div>
            <div class="detail-item">
                <div class="detail-label">Expiry Date</div>
                <div class="detail-val">${row.hạnSửDụng}</div>
            </div>
            <div class="detail-item">
                <div class="detail-label">LPN</div>
                <div class="detail-val" style="font-weight: 600;">${row.lpn || 'NA'}</div>
            </div>
            
            <div class="detail-compare-box ${row.đãKhớp ? 'match' : ''}">
                <div style="font-weight: 700; font-size: 0.95rem; display: flex; align-items: center; gap: 0.5rem; color: ${row.đãKhớp ? '#059669' : '#dc2626'}">
                    ${row.đãKhớp ? '✅ LOCATION MATCHED' : '⚠️ LOCATION MISMATCHED'}
                </div>
                <hr style="border: 0; border-top: 1px solid var(--border-color); margin: 0.25rem 0;">
                <div class="compare-row">
                    <div class="compare-title">Current Area (Actual):</div>
                    <div style="font-weight: 600;">${row.khuVựcLưuTrữHiệnTại}</div>
                </div>
                <div class="compare-row">
                    <div class="compare-title">Catalog Area (Required):</div>
                    <div style="font-weight: 600;">${row.khuVựcTheoDanhMục}</div>
                </div>
                <div class="compare-row">
                    <div class="compare-title">Resolved Zone:</div>
                    <div class="badge ${row.zone.includes('Không') ? 'badge-secondary' : 'badge-warning'}">${row.zone}</div>
                </div>
                <div class="compare-row">
                    <div class="compare-title">Special Control Type:</div>
                    <div class="badge ${row.phânLoạiKSDB.includes('Không') ? 'badge-secondary' : 'badge-warning'}">${row.phânLoạiKSDB}</div>
                </div>
                <div class="compare-row" style="margin-top: 0.5rem; padding-top: 0.5rem; border-top: 1px dashed rgba(0,0,0,0.1)">
                    <div class="compare-title" style="font-weight: 600;">Required Action:</div>
                    <div class="badge ${row.đãKhớp ? 'badge-success' : 'badge-danger'}" style="font-size: 0.85rem; padding: 0.35rem 0.75rem;">${row.hànhĐộng}</div>
                </div>
                <div class="compare-row">
                    <div class="compare-title">Warehouse Region:</div>
                    <div class="badge badge-info">${(!row.phânChiaKhuVực || row.phânChiaKhuVực === 'Empty') ? 'NA' : row.phânChiaKhuVực}</div>
                </div>
            </div>
        </div>
    `;
    
    elements.detailModal.classList.add('active');
}

// Close Modal Events
elements.modalClose.addEventListener('click', () => {
    elements.detailModal.classList.remove('active');
});

elements.detailModal.addEventListener('click', (e) => {
    if (e.target === elements.detailModal) {
        elements.detailModal.classList.remove('active');
    }
});

// ============================================================
// USER GUIDE CAROUSEL MODAL LOGIC
// ============================================================
function showGuide(step) {
    const totalSteps = 4;
    if (step < 1 || step > totalSteps) return;
    state.currentGuideStep = step;
    
    // Update slides visibility
    const slides = document.querySelectorAll('.guide-slide');
    slides.forEach(slide => {
        const slideStep = parseInt(slide.getAttribute('data-step'));
        if (slideStep === step) {
            slide.classList.add('active');
        } else {
            slide.classList.remove('active');
        }
    });
    
    // Update indicator text
    elements.guideStepIndicator.textContent = `Bước ${step} / ${totalSteps}`;
    
    // Disable/enable controls
    elements.guidePrev.disabled = step === 1;
    elements.guideNext.textContent = step === totalSteps ? 'Hoàn tất' : 'Tiếp theo →';
    
    // Open modal overlay
    elements.guideModal.classList.add('active');
}

function hideGuide() {
    elements.guideModal.classList.remove('active');
}

// Bind Guide button events
elements.guideBtn.addEventListener('click', () => {
    showGuide(1);
});

elements.guideModalClose.addEventListener('click', hideGuide);

elements.guideModal.addEventListener('click', (e) => {
    if (e.target === elements.guideModal) {
        hideGuide();
    }
});

elements.guidePrev.addEventListener('click', () => {
    showGuide(state.currentGuideStep - 1);
});

elements.guideNext.addEventListener('click', () => {
    if (state.currentGuideStep === 4) {
        hideGuide();
    } else {
        showGuide(state.currentGuideStep + 1);
    }
});



// Search event input trigger (with simple debounce)
let searchTimeout;
elements.searchInput.addEventListener('input', (e) => {
    clearTimeout(searchTimeout);
    searchTimeout = setTimeout(() => {
        state.searchQuery = e.target.value;
        state.currentPage = 1;
        renderTable();
    }, 250);
});

// Pagination controls
elements.pagePrev.addEventListener('click', () => {
    if (state.currentPage > 1) {
        state.currentPage--;
        renderTable();
    }
});

elements.pageNext.addEventListener('click', () => {
    const totalRecords = getFilteredData().length;
    const totalPages = Math.ceil(totalRecords / state.rowsPerPage);
    if (state.currentPage < totalPages) {
        state.currentPage++;
        renderTable();
    }
});

// Export compared results to standard Excel workbook (11 columns, removed redundant catalog storage area)
elements.btnExport.addEventListener('click', () => {
    const dataToExport = getFilteredData();
    if (dataToExport.length === 0) return;
    
    // Map data to requested columns
    const excelRows = dataToExport.map(r => ({
        "Item Code": r.mãSanPham,
        "Item Description": r.tênSảnPhẩm,
        "Item Group": r.nhómSP,
        "Stock Qty": r.sốLượngTồn,
        "Batch No.": r.sốLô,
        "Expiry Date": r.hạnSửDụng,
        "LPN": r.lpn || 'NA',
        "Location": r.vịTrí,
        "Current Area": r.khuVựcLưuTrữHiệnTại,
        "KSDB Type": r.phânLoạiKSDB,
        "Action": r.hànhĐộng,
        "Team": (!r.phânChiaKhuVực || r.phânChiaKhuVực === 'Empty') ? 'NA' : r.phânChiaKhuVực
    }));
    
    // Create spreadsheet
    const worksheet = XLSX.utils.json_to_sheet(excelRows);
    
    // Set column widths for excellent readability in Excel
    const wscols = [
        { wch: 15 }, // A: Item Code
        { wch: 35 }, // B: Item Description
        { wch: 22 }, // C: Item Group
        { wch: 20 }, // D: Stock Qty
        { wch: 15 }, // E: Batch No.
        { wch: 22 }, // F: Expiry Date
        { wch: 18 }, // G: LPN
        { wch: 18 }, // H: Location
        { wch: 32 }, // I: Current Area
        { wch: 18 }, // J: KSDB Type
        { wch: 32 }, // K: Action
        { wch: 18 }  // L: Team
    ];
    worksheet['!cols'] = wscols;
    
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Reconciliation Results");
    
    // Generate filename using current date
    const d = new Date();
    const dateStr = `${d.getFullYear()}${String(d.getMonth()+1).padStart(2,'0')}${String(d.getDate()).padStart(2,'0')}`;
    const filename = `KSDB_RECONCILIATION_RESULTS_${dateStr}.xlsx`;
    
    // Save file
    XLSX.writeFile(workbook, filename);
});

// ============================================================
// HEADER COLUMN FILTERS LOGIC (Multi-select Checkbox Dropdowns)
// ============================================================
function updateMultiselectTriggerText(col, container) {
    const triggerTextEl = container.querySelector('.multiselect-selected-text');
    const checkedCheckboxes = container.querySelectorAll('.multiselect-dropdown input[type="checkbox"]:not(.select-all-checkbox):checked');
    const totalCount = container.querySelectorAll('.multiselect-dropdown input[type="checkbox"]:not(.select-all-checkbox)').length;
    
    if (checkedCheckboxes.length === 0 || checkedCheckboxes.length === totalCount) {
        triggerTextEl.textContent = 'All';
    } else if (checkedCheckboxes.length === 1) {
        triggerTextEl.textContent = checkedCheckboxes[0].value;
    } else {
        triggerTextEl.textContent = `Selected (${checkedCheckboxes.length})`;
    }
}

function populateHeaderFilterOptions(excludeActive = false) {
    const colsToPopulate = ['nhómSP', 'phânLoạiKSDB', 'hànhĐộng', 'phânChiaKhuVực'];
    
    // Find active container to exclude if requested
    const activeContainer = document.querySelector('.multiselect-container.active');
    const activeCol = activeContainer ? activeContainer.getAttribute('data-col') : null;
    
    colsToPopulate.forEach(col => {
        if (excludeActive && col === activeCol) {
            return; // Skip rebuilding the currently open dropdown
        }
        
        const filteredSubset = getFilteredDataExcept(col);
        const activeSelections = state.headerFilters[col] || [];
        
        // Collect unique values from filtered subset, but ensure currently checked options are always kept
        const uniqueValues = [...new Set([
            ...activeSelections,
            ...filteredSubset.map(r => {
                let val = r[col];
                if (col === 'phânChiaKhuVực' && (!val || val === 'Empty')) {
                    val = 'NA';
                }
                return val;
            })
        ])]
            .filter(val => val !== undefined && val !== null && String(val).trim() !== '')
            .sort();
            
        let containerId;
        if (col === 'nhómSP') containerId = 'filter-group-container';
        else if (col === 'zone') containerId = 'filter-zone-container';
        else if (col === 'phânLoạiKSDB') containerId = 'filter-ksdb-container';
        else if (col === 'hànhĐộng') containerId = 'filter-action-container';
        else if (col === 'phânChiaKhuVực') containerId = 'filter-region-container';
        
        const container = document.getElementById(containerId);
        if (container) {
            const dropdown = container.querySelector('.multiselect-dropdown');
            dropdown.innerHTML = '';
            
            // Build "Select All" option
            const selectAllDiv = document.createElement('div');
            selectAllDiv.className = 'multiselect-option select-all-option';
            selectAllDiv.innerHTML = `
                <label>
                    <input type="checkbox" class="select-all-checkbox">
                    <span>(Select All)</span>
                </label>
            `;
            dropdown.appendChild(selectAllDiv);
            
            uniqueValues.forEach(val => {
                const optionDiv = document.createElement('div');
                optionDiv.className = 'multiselect-option';
                const isChecked = state.headerFilters[col] && state.headerFilters[col].includes(val);
                optionDiv.innerHTML = `
                    <label>
                        <input type="checkbox" value="${val}" ${isChecked ? 'checked' : ''}>
                        <span>${val}</span>
                    </label>
                `;
                dropdown.appendChild(optionDiv);
            });
            
            // Sync triggers and Select All checkboxes on load/rebuild
            const totalCount = uniqueValues.length;
            const checkedCount = state.headerFilters[col] ? state.headerFilters[col].length : 0;
            const selectAllCb = dropdown.querySelector('.select-all-checkbox');
            if (selectAllCb) {
                selectAllCb.checked = (totalCount > 0 && totalCount === checkedCount);
            }
            
            updateMultiselectTriggerText(col, container);
        }
    });
}

function resetHeaderFilters() {
    state.headerFilters = {
        mãSanPham: '',
        tênSảnPhẩm: '',
        nhómSP: [],
        sốLượngTồn: '',
        sốLô: '',
        hạnSửDụng: '',
        lpn: '',
        vịTrí: '',
        khuVựcLưuTrữHiệnTại: '',
        phânLoạiKSDB: [],
        hànhĐộng: [],
        phânChiaKhuVực: []
    };
    
    document.querySelectorAll('.header-filter-input').forEach(input => {
        input.value = '';
    });
    
    document.querySelectorAll('.multiselect-container').forEach(container => {
        const dropdown = container.querySelector('.multiselect-dropdown');
        if (dropdown) dropdown.innerHTML = '';
        const triggerTextEl = container.querySelector('.multiselect-selected-text');
        if (triggerTextEl) triggerTextEl.textContent = 'All';
        container.classList.remove('active');
    });
}

// Bind header filter events globally
document.querySelectorAll('.header-filter-input').forEach(input => {
    input.addEventListener('input', (e) => {
        const col = e.target.getAttribute('data-col');
        state.headerFilters[col] = e.target.value;
        state.currentPage = 1;
        renderTable();
    });
});

// Event Delegation for custom multi-select checkbox changes
document.addEventListener('change', (e) => {
    const checkbox = e.target;
    if (checkbox.closest('.multiselect-dropdown')) {
        const container = checkbox.closest('.multiselect-container');
        const col = container.getAttribute('data-col');
        const dropdown = container.querySelector('.multiselect-dropdown');
        
        // Handle "Select All" checkbox
        if (checkbox.classList.contains('select-all-checkbox')) {
            const isChecked = checkbox.checked;
            dropdown.querySelectorAll('input[type="checkbox"]:not(.select-all-checkbox)').forEach(cb => {
                cb.checked = isChecked;
            });
        } else {
            // Handle normal checkbox click: check if select-all needs updating
            const selectAllCb = dropdown.querySelector('.select-all-checkbox');
            if (selectAllCb) {
                const totalCount = dropdown.querySelectorAll('input[type="checkbox"]:not(.select-all-checkbox)').length;
                const checkedCount = dropdown.querySelectorAll('input[type="checkbox"]:not(.select-all-checkbox):checked').length;
                selectAllCb.checked = (totalCount === checkedCount);
            }
        }
        
        // Update state.headerFilters
        const checkedValues = Array.from(dropdown.querySelectorAll('input[type="checkbox"]:not(.select-all-checkbox):checked'))
            .map(cb => cb.value);
        
        state.headerFilters[col] = checkedValues;
        
        // Update trigger label
        updateMultiselectTriggerText(col, container);
        
        // Run filter & render
        state.currentPage = 1;
        renderTable();
    }
});

// Toggle custom multi-select dropdown panels
document.addEventListener('click', (e) => {
    const trigger = e.target.closest('.multiselect-trigger');
    if (trigger) {
        const container = trigger.closest('.multiselect-container');
        const isActive = container.classList.contains('active');
        
        // Close all dropdowns first
        document.querySelectorAll('.multiselect-container').forEach(c => c.classList.remove('active'));
        
        if (!isActive) {
            container.classList.add('active');
            populateHeaderFilterOptions(false); // Dynamically update options of the newly opened dropdown
        }
        return;
    }
    
    // If inside dropdown clicked, keep open
    if (e.target.closest('.multiselect-dropdown')) {
        return;
    }
    
    // Clicked outside, close all dropdowns
    document.querySelectorAll('.multiselect-container').forEach(c => c.classList.remove('active'));
});

// ============================================================
// AUTO-RESTORE: Load cached files from IndexedDB and results from localStorage
// on page load. Files are stored persistently until a new file is uploaded.
// ============================================================
document.addEventListener('DOMContentLoaded', async () => {
    // 1. Restore files from IndexedDB
    try {
        const invName = await dbGet('inventory_filename');
        const invData = await dbGet('inventory_data');
        if (invName && invData) {
            state.inventoryData = invData;
            state.inventoryFileName = invName;
            state.hasInventoryData = true;
            showFileLoaded(elements.dropzoneInventory, invName);
        }

        const catName = await dbGet('catalog_filename');
        const catMap = await dbGet('catalog_data');
        if (catName && catMap) {
            state.catalogMap = catMap;
            state.catalogFileName = catName;
            state.hasCatalogData = true;
            showFileLoaded(elements.dropzoneCatalog, catName);
        }

        updateProcessButtonState();
    } catch (err) {
        console.warn('[KSDB] Error restoring files from IndexedDB:', err);
    }

    // 2. Restore compared results from localStorage
    try {
        if (localStorage.getItem('ksdb_has_data') === 'true') {
            const raw = localStorage.getItem('ksdb_compared_results');
            if (raw) {
                const compressed = JSON.parse(raw);
                state.comparedResults = decompressResults(compressed);
                
                // Restore UI state
                updateStatistics();
                document.body.classList.add('has-data');
                
                // Populate header filters options based on comparedResults
                populateHeaderFilterOptions();
                
                state.currentPage = 1;
                renderTable();
                
                console.log(`[KSDB] Restored ${state.comparedResults.length} cached rows from localStorage.`);
            }
        }
    } catch (err) {
        console.warn('[KSDB] Could not restore cached data:', err);
        // Clear corrupted data
        localStorage.removeItem('ksdb_compared_results');
        localStorage.removeItem('ksdb_has_data');
    }
});

// ============================================================
// RUN COMPARISON & BUTTON BINDINGS
// ============================================================
function runComparison() {
    if (state.hasInventoryData && state.hasCatalogData) {
        const btnProcess = elements.btnProcess;
        
        const originalText = btnProcess.textContent;
        btnProcess.disabled = true;
        btnProcess.textContent = "⏳ Reconciling...";
        
        setTimeout(() => {
            try {
                reconcileData();
            } catch (err) {
                alert(`Error during reconciliation: ${err.message}`);
                console.error(err);
            } finally {
                btnProcess.disabled = false;
                btnProcess.textContent = originalText;
            }
        }, 50);
    }
}

// Bind process buttons click events
elements.btnProcess.addEventListener('click', runComparison);
