(function () {
  'use strict';

  var STORAGE_PREFIX = 'barcodeLookup.mapping.v1:';
  var FIELD_KEYS = ['barcode', 'images', 'productName', 'quantity', 'size'];

  var state = {
    workbook: null,
    fileName: '',
    headers: [],
    rows: [],
    mapping: null,
    shipmentInfo: null,
    index: null,
    isDemo: false,
    sheetVersion: 0,
    lastRenderedKey: ''
  };

  var scanTimer = null;
  var selectTimer = null;
  var lastInputTime = 0;
  var fastCharStreak = 0;
  var preloadCancelToken = 0;

  var els = {
    fileInput: document.getElementById('fileInput'),
    fileStatus: document.getElementById('fileStatus'),
    sheetSelect: document.getElementById('sheetSelect'),
    columnsBtn: document.getElementById('columnsBtn'),
    demoBtn: document.getElementById('demoBtn'),
    downloadSampleBtn: document.getElementById('downloadSampleBtn'),
    mappingPanel: document.getElementById('mappingPanel'),
    closeMappingBtn: document.getElementById('closeMappingBtn'),
    scanForm: document.getElementById('scanForm'),
    barcodeInput: document.getElementById('barcodeInput'),
    clearBtn: document.getElementById('clearBtn'),
    emptyState: document.getElementById('emptyState'),
    readyState: document.getElementById('readyState'),
    notFoundState: document.getElementById('notFoundState'),
    notFoundCode: document.getElementById('notFoundCode'),
    resultView: document.getElementById('resultView'),
    shipmentResultView: document.getElementById('shipmentResultView'),
    shipmentHeader: document.getElementById('shipmentHeader'),
    shipmentItemsGrid: document.getElementById('shipmentItemsGrid'),
    imagesGrid: document.getElementById('imagesGrid'),
    resName: document.getElementById('resName'),
    resQty: document.getElementById('resQty'),
    resSize: document.getElementById('resSize'),
    resMeta: document.getElementById('resMeta'),
    dropOverlay: document.getElementById('dropOverlay'),
    mapSelects: {
      barcode: document.getElementById('map-barcode'),
      images: document.getElementById('map-images'),
      productName: document.getElementById('map-productName'),
      quantity: document.getElementById('map-quantity'),
      size: document.getElementById('map-size')
    }
  };

  function showOnly(targetEl) {
    var views = [els.emptyState, els.readyState, els.notFoundState, els.resultView, els.shipmentResultView];
    for (var i = 0; i < views.length; i++) {
      views[i].classList.toggle('hidden', views[i] !== targetEl);
    }
  }

  function focusScannerInput(selectExisting) {
    els.barcodeInput.focus();
    if (selectExisting && els.barcodeInput.value) {
      els.barcodeInput.select();
    }
  }

  function getMappingStorageKey(headers) {
    return STORAGE_PREFIX + headers.join('\u0001');
  }

  function loadSavedMapping(headers) {
    try {
      var raw = localStorage.getItem(getMappingStorageKey(headers));
      if (!raw) return null;
      var parsed = JSON.parse(raw);
      // Verify every mapped header actually exists in this sheet
      for (var i = 0; i < FIELD_KEYS.length; i++) {
        var k = FIELD_KEYS[i];
        if (parsed[k] && headers.indexOf(parsed[k]) === -1) {
          parsed[k] = '';
        }
      }
      return parsed;
    } catch (_) {
      return null;
    }
  }

  function saveMapping(headers, mapping) {
    try {
      localStorage.setItem(getMappingStorageKey(headers), JSON.stringify(mapping));
    } catch (_) {
      // Ignore storage quota / private mode errors
    }
  }

  function populateMappingDropdowns(headers, mapping) {
    for (var i = 0; i < FIELD_KEYS.length; i++) {
      var key = FIELD_KEYS[i];
      var select = els.mapSelects[key];
      select.innerHTML = '';

      var blankOpt = document.createElement('option');
      blankOpt.value = '';
      blankOpt.textContent = '-- Select column --';
      select.appendChild(blankOpt);

      for (var h = 0; h < headers.length; h++) {
        var opt = document.createElement('option');
        opt.value = headers[h];
        opt.textContent = headers[h];
        if (mapping[key] === headers[h]) {
          opt.selected = true;
        }
        select.appendChild(opt);
      }
    }
  }

  function resolveImageSrc(src) {
    var s = String(src || '');
    if (
      typeof window !== 'undefined' &&
      window.location &&
      window.location.protocol === 'https:' &&
      /^http:\/\//i.test(s)
    ) {
      return s.replace(/^http:\/\//i, 'https://');
    }
    return s;
  }

  function scheduleImagePreload(index) {
    preloadCancelToken++;
    var token = preloadCancelToken;
    if (!index || !index.exactMap) return;

    var seen = Object.create(null);
    var urls = [];
    var keys = Object.keys(index.exactMap);
    for (var i = 0; i < keys.length && urls.length < 300; i++) {
      var items = index.exactMap[keys[i]];
      for (var j = 0; j < items.length && urls.length < 300; j++) {
        var imgs = items[j].images || [];
        for (var k = 0; k < imgs.length && urls.length < 300; k++) {
          var src = resolveImageSrc(imgs[k].src);
          if (src && !seen[src]) {
            seen[src] = true;
            urls.push(src);
          }
        }
      }
    }

    if (urls.length === 0) return;

    var cursor = 0;
    var active = 0;
    var MAX_CONCURRENT = 6;

    function pump() {
      if (token !== preloadCancelToken) return;
      while (active < MAX_CONCURRENT && cursor < urls.length) {
        active++;
        var img = new Image();
        img.decoding = 'async';
        img.onload = img.onerror = function () {
          active--;
          if (token === preloadCancelToken && cursor < urls.length) {
            pump();
          }
        };
        img.src = urls[cursor++];
      }
    }

    setTimeout(pump, 20);
  }

  function rebuildIndexAndStatus() {
    state.sheetVersion++;
    state.lastRenderedKey = '';
    if (state.shipmentInfo && state.shipmentInfo.isShipmentSheet) {
      state.index = BarcodeLookup.buildShipmentIndex(state.rows, state.shipmentInfo.cols);
      var a = state.index.analysis;
      els.fileStatus.textContent =
        state.fileName +
        ' · ' +
        a.uniqueAwbs +
        ' AWBs · ' +
        a.totalUnits +
        ' units · ' +
        a.uniqueSkuCount +
        ' SKUs';
      scheduleImagePreload(state.index);
      return;
    }

    state.index = BarcodeLookup.buildLookupIndex(state.rows, state.mapping);
    var count = state.index.totalIndexed;
    els.fileStatus.textContent = state.fileName + ' · ' + count + (count === 1 ? ' barcode' : ' barcodes');
    scheduleImagePreload(state.index);
  }

  function loadWorksheet(sheetName) {
    if (!state.workbook) return;
    var ws = state.workbook.Sheets[sheetName];
    var parsed = BarcodeLookup.parseSheetTable(XLSX, ws);

    state.headers = parsed.headers;
    state.rows = parsed.rows;
    state.shipmentInfo = BarcodeLookup.detectShipmentColumns(state.headers);

    if (state.shipmentInfo.isShipmentSheet) {
      els.columnsBtn.classList.add('hidden');
      els.mappingPanel.classList.add('hidden');
      els.barcodeInput.placeholder = 'Scan AWB barcode...';
    } else {
      els.barcodeInput.placeholder = 'Scan barcode here (auto-updates immediately)...';
      var detected = BarcodeLookup.autoDetectMapping(state.headers);
      var saved = loadSavedMapping(state.headers);
      state.mapping = saved || detected;

      // Fill any unmapped fields from auto-detection
      for (var i = 0; i < FIELD_KEYS.length; i++) {
        var k = FIELD_KEYS[i];
        if (!state.mapping[k] && detected[k]) {
          state.mapping[k] = detected[k];
        }
      }

      populateMappingDropdowns(state.headers, state.mapping);
      els.columnsBtn.classList.toggle('hidden', state.headers.length === 0);

      var complete = BarcodeLookup.isMappingComplete(state.mapping);
      els.mappingPanel.classList.toggle('hidden', complete);
    }

    rebuildIndexAndStatus();
    updateReadyHint();
    showOnly(els.readyState);
    focusScannerInput(false);
  }

  function updateReadyHint() {
    var titleEl = els.readyState.querySelector('.state-title');
    var sub = els.readyState.querySelector('.state-sub');
    if (state.index && state.index.mode === 'shipment') {
      var a = state.index.analysis;
      titleEl.textContent = 'Shipment sheet analysed — scan AWB barcode';
      sub.textContent =
        a.uniqueAwbs +
        ' AWBs · ' +
        a.totalUnits +
        ' total units · ' +
        a.uniqueSkuCount +
        ' unique SKUs · ' +
        a.multiItemShipments +
        ' multi-item shipments.';
      return;
    }

    titleEl.textContent = 'Ready to scan';
    if (state.isDemo) {
      sub.textContent = 'Sample loaded — scan or type 8901001 (1 image) or 8901002 (2 images).';
    } else {
      sub.textContent = 'Scan a barcode with your handheld scanner (no Enter needed).';
    }
  }

  function openWorkbook(workbook, fileName, isDemo) {
    state.workbook = workbook;
    state.fileName = fileName;
    state.isDemo = Boolean(isDemo);

    var names = workbook.SheetNames || [];
    els.sheetSelect.innerHTML = '';
    for (var i = 0; i < names.length; i++) {
      var opt = document.createElement('option');
      opt.value = names[i];
      opt.textContent = names[i];
      els.sheetSelect.appendChild(opt);
    }
    els.sheetSelect.classList.toggle('hidden', names.length <= 1);

    if (names.length > 0) {
      loadWorksheet(names[0]);
    }
  }

  function handleFile(file) {
    if (!file) return;
    var reader = new FileReader();
    reader.onload = function (e) {
      try {
        var data = new Uint8Array(e.target.result);
        var wb = XLSX.read(data, { type: 'array' });
        openWorkbook(wb, file.name, false);
      } catch (err) {
        els.fileStatus.textContent = 'Could not read file: ' + (err && err.message ? err.message : 'Invalid Excel file');
      }
    };
    reader.readAsArrayBuffer(file);
  }

  function createSampleWorkbook() {
    var rows = [
      ['Order ID', 'Order Date', 'Customer', 'Barcode', 'Product Name', 'Quantity Ordered', 'Size', 'Image Links', 'Price', 'Warehouse', 'Status'],
      ['ORD-1041', '2026-12-01', 'Aarav Patel', '8901001', 'Denim Jacket - Black', 1, 'M', 'samples/jacket-black.svg', '$59.00', 'Rack A-12', 'Pending'],
      ['ORD-1042', '2026-12-01', 'Priya Sharma', '8901002', 'Classic Cotton T-Shirt', 2, 'L', 'samples/shirt-front.svg\nsamples/shirt-back.svg', '$38.00', 'Rack B-04', 'Pending'],
      ['ORD-1043', '2026-12-02', 'Rohan Mehta', '8901003', 'Combo Pack (Shirt + Jacket)', 2, 'XL', 'samples/shirt-front.svg, samples/jacket-black.svg', '$79.00', 'Rack A-03', 'Packed'],
      ['ORD-1044', '2026-12-02', 'Neha Verma', '8901004', 'Fleece Hoodie - Grey', 1, 'S', 'samples/hoodie-grey.svg', '$49.00', 'Rack C-09', 'Pending']
    ];
    var ws = XLSX.utils.aoa_to_sheet(rows);
    var wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Orders');
    return wb;
  }

  function renderImages(images) {
    els.imagesGrid.innerHTML = '';
    els.imagesGrid.className = 'images-grid';

    if (!images || images.length === 0) {
      els.imagesGrid.classList.add('count-1');
      var emptySlot = document.createElement('div');
      emptySlot.className = 'image-slot';
      emptySlot.innerHTML = '<div class="image-fallback">No image link found in this row</div>';
      els.imagesGrid.appendChild(emptySlot);
      return;
    }

    if (images.length === 1) {
      els.imagesGrid.classList.add('count-1');
    } else if (images.length === 2) {
      els.imagesGrid.classList.add('count-2');
    } else {
      els.imagesGrid.classList.add('count-many');
    }

    for (var i = 0; i < images.length; i++) {
      (function (imgInfo) {
        var slot = document.createElement('div');
        slot.className = 'image-slot';

        var img = document.createElement('img');
        img.src = resolveImageSrc(imgInfo.src);
        img.alt = 'Product image';
        img.loading = 'eager';

        img.onerror = function () {
          slot.innerHTML = '';
          var fallback = document.createElement('div');
          fallback.className = 'image-fallback';

          var msg = document.createElement('div');
          msg.textContent = 'Image could not load inside preview.';
          fallback.appendChild(msg);

          var link = document.createElement('a');
          link.href = imgInfo.originalUrl;
          link.target = '_blank';
          link.rel = 'noopener noreferrer';
          link.textContent = imgInfo.originalUrl;
          fallback.appendChild(link);

          slot.appendChild(fallback);
        };

        slot.appendChild(img);
        els.imagesGrid.appendChild(slot);
      })(images[i]);
    }
  }

  function buildImageElement(imgInfo) {
    var img = document.createElement('img');
    img.src = resolveImageSrc(imgInfo.src);
    img.alt = 'Product image';
    img.loading = 'eager';
    return img;
  }

  function renderShipmentResult(shipment) {
    var headerLeft = document.createElement('div');
    headerLeft.innerHTML = 'AWB: <strong></strong>';
    headerLeft.querySelector('strong').textContent = shipment.awb;

    var headerRight = document.createElement('div');
    var summaryBits = [
      shipment.lineItems.length + (shipment.lineItems.length === 1 ? ' SKU' : ' SKUs'),
      'Total Qty: ' + shipment.totalQuantity
    ];
    if (shipment.channel) summaryBits.push(shipment.channel);
    if (shipment.status) summaryBits.push(shipment.status);
    headerRight.textContent = summaryBits.join(' · ');

    els.shipmentHeader.innerHTML = '';
    els.shipmentHeader.appendChild(headerLeft);
    els.shipmentHeader.appendChild(headerRight);

    els.shipmentItemsGrid.innerHTML = '';
    els.shipmentItemsGrid.className = 'shipment-grid';
    var count = shipment.lineItems.length;
    if (count <= 1) {
      els.shipmentItemsGrid.classList.add('items-1');
    } else if (count === 2) {
      els.shipmentItemsGrid.classList.add('items-2');
    } else {
      els.shipmentItemsGrid.classList.add('items-many');
    }

    for (var i = 0; i < shipment.lineItems.length; i++) {
      (function (item) {
        var card = document.createElement('div');
        card.className = 'sku-card';

        var imgBox = document.createElement('div');
        imgBox.className = 'sku-card-image';

        if (item.images && item.images.length > 0) {
          var imgInfo = item.images[0];
          var img = buildImageElement(imgInfo);
          img.onerror = function () {
            imgBox.innerHTML = '';
            var fallback = document.createElement('div');
            fallback.className = 'image-fallback';
            fallback.textContent = 'Image unavailable: ';
            var link = document.createElement('a');
            link.href = imgInfo.originalUrl;
            link.target = '_blank';
            link.rel = 'noopener noreferrer';
            link.textContent = imgInfo.originalUrl;
            fallback.appendChild(link);
            imgBox.appendChild(fallback);
          };
          imgBox.appendChild(img);
        } else {
          imgBox.innerHTML = '<div class="image-fallback">No image link</div>';
        }

        var info = document.createElement('div');
        info.className = 'sku-card-info';

        var metrics = document.createElement('div');
        metrics.className = 'sku-card-metrics';

        var pills = [
          { label: 'SKU', value: item.sku || '—' },
          { label: 'Size', value: item.size || '—' },
          { label: 'Qty', value: String(item.quantity || 1) }
        ];

        for (var p = 0; p < pills.length; p++) {
          var pill = document.createElement('div');
          pill.className = 'sku-pill';
          var lbl = document.createElement('span');
          lbl.className = 'sku-pill-label';
          lbl.textContent = pills[p].label;
          var val = document.createElement('span');
          val.className = 'sku-pill-value';
          val.textContent = pills[p].value;
          pill.appendChild(lbl);
          pill.appendChild(val);
          metrics.appendChild(pill);
        }

        info.appendChild(metrics);

        if (item.productName && item.productName !== item.sku) {
          var nameEl = document.createElement('div');
          nameEl.className = 'sku-card-name';
          nameEl.textContent = item.productName;
          info.appendChild(nameEl);
        }

        card.appendChild(imgBox);
        card.appendChild(info);
        els.shipmentItemsGrid.appendChild(card);
      })(shipment.lineItems[i]);
    }
  }

  function performLookup(rawCode, options) {
    var opts = options || {};
    var shouldSelect = opts.selectInput !== false;
    var query = String(rawCode || '').trim();
    if (!query) return;

    if (!state.index) {
      showOnly(els.emptyState);
      focusScannerInput(shouldSelect);
      return;
    }

    var renderKey = state.sheetVersion + ':' + query.toLowerCase();
    if (state.lastRenderedKey === renderKey) {
      focusScannerInput(shouldSelect);
      return;
    }

    var result = BarcodeLookup.findByBarcode(state.index, query);
    if (!result.found) {
      state.lastRenderedKey = '';
      els.notFoundCode.textContent = 'Scanned number: ' + query;
      showOnly(els.notFoundState);
      focusScannerInput(shouldSelect);
      return;
    }

    state.lastRenderedKey = renderKey;
    var primary = result.items[0];
    if (primary.mode === 'shipment') {
      renderShipmentResult(primary);
      showOnly(els.shipmentResultView);
      focusScannerInput(shouldSelect);
      return;
    }

    renderImages(primary.images);

    els.resName.textContent = primary.productName || '—';
    els.resQty.textContent = primary.quantity || '—';
    els.resSize.textContent = primary.size || '—';

    var metaParts = ['Barcode: ' + primary.barcode, 'Row ' + primary.rowNumber];
    if (primary.images.length > 1) {
      metaParts.push(primary.images.length + ' images');
    }
    if (result.items.length > 1) {
      metaParts.push(result.items.length + ' matching rows (showing first)');
    }
    els.resMeta.textContent = metaParts.join(' · ');

    showOnly(els.resultView);
    focusScannerInput(shouldSelect);
  }

  function clearPendingTimers() {
    if (scanTimer) {
      clearTimeout(scanTimer);
      scanTimer = null;
    }
    if (selectTimer) {
      clearTimeout(selectTimer);
      selectTimer = null;
    }
  }

  function handleLiveInput() {
    clearPendingTimers();

    var val = els.barcodeInput.value.trim();
    if (!val) {
      fastCharStreak = 0;
      state.lastRenderedKey = '';
      if (state.index) {
        showOnly(els.readyState);
      } else {
        showOnly(els.emptyState);
      }
      return;
    }

    if (!state.index) {
      showOnly(els.emptyState);
      return;
    }

    var now = Date.now();
    if (lastInputTime && now - lastInputTime < 65) {
      fastCharStreak++;
    } else {
      fastCharStreak = 0;
    }
    lastInputTime = now;

    var result = BarcodeLookup.findByBarcode(state.index, val);
    var longer = BarcodeLookup.hasLongerPrefix(state.index, val);

    if (result.found && !longer) {
      // Exact unique match: display immediately without waiting for Enter
      performLookup(val, { selectInput: false });
      selectTimer = setTimeout(function () {
        focusScannerInput(true);
      }, 70);
      return;
    }

    if (result.found && longer) {
      // Wait briefly in case scanner is still sending remaining digits
      scanTimer = setTimeout(function () {
        performLookup(val, { selectInput: true });
      }, 90);
      return;
    }

    // Not matched yet: fast scanner burst resolves quickly; manual typing waits slightly longer
    var delay = fastCharStreak >= 2 ? 75 : 220;
    scanTimer = setTimeout(function () {
      var selectNow = fastCharStreak >= 2;
      performLookup(val, { selectInput: selectNow });
      if (!selectNow) {
        selectTimer = setTimeout(function () {
          focusScannerInput(true);
        }, 900);
      }
    }, delay);
  }

  // Event listeners
  els.fileInput.addEventListener('change', function (e) {
    if (e.target.files && e.target.files[0]) {
      handleFile(e.target.files[0]);
      e.target.value = '';
    }
  });

  els.sheetSelect.addEventListener('change', function () {
    loadWorksheet(els.sheetSelect.value);
  });

  els.columnsBtn.addEventListener('click', function () {
    els.mappingPanel.classList.toggle('hidden');
  });

  els.closeMappingBtn.addEventListener('click', function () {
    els.mappingPanel.classList.add('hidden');
    focusScannerInput(true);
  });

  for (var i = 0; i < FIELD_KEYS.length; i++) {
    (function (key) {
      els.mapSelects[key].addEventListener('change', function () {
        if (!state.mapping) return;
        state.mapping[key] = els.mapSelects[key].value;
        saveMapping(state.headers, state.mapping);
        rebuildIndexAndStatus();
        if (els.barcodeInput.value.trim()) {
          performLookup(els.barcodeInput.value);
        }
      });
    })(FIELD_KEYS[i]);
  }

  els.demoBtn.addEventListener('click', function () {
    openWorkbook(createSampleWorkbook(), 'sample-orders.xlsx', true);
  });

  els.downloadSampleBtn.addEventListener('click', function () {
    var wb = createSampleWorkbook();
    XLSX.writeFile(wb, 'sample-orders.xlsx');
  });

  els.barcodeInput.addEventListener('input', handleLiveInput);

  els.scanForm.addEventListener('submit', function (e) {
    e.preventDefault();
    clearPendingTimers();
    performLookup(els.barcodeInput.value, { selectInput: true });
  });

  els.clearBtn.addEventListener('click', function () {
    clearPendingTimers();
    fastCharStreak = 0;
    state.lastRenderedKey = '';
    els.barcodeInput.value = '';
    if (state.index) {
      showOnly(els.readyState);
    } else {
      showOnly(els.emptyState);
    }
    focusScannerInput(false);
  });

  // Global keyboard handler so a handheld scanner works even if focus drifted away from the input
  document.addEventListener('keydown', function (e) {
    var active = document.activeElement;
    var tag = active ? active.tagName : '';
    if (tag === 'INPUT' || tag === 'SELECT' || tag === 'TEXTAREA') {
      return;
    }
    if (e.ctrlKey || e.metaKey || e.altKey) {
      return;
    }
    if (e.key === 'Enter') {
      if (els.barcodeInput.value.trim()) {
        e.preventDefault();
        performLookup(els.barcodeInput.value);
      }
      return;
    }
    if (e.key && e.key.length === 1) {
      // If user starts scanning a fresh barcode while old result is shown, replace selected/old value
      if (els.barcodeInput.selectionStart === 0 && els.barcodeInput.selectionEnd === els.barcodeInput.value.length) {
        els.barcodeInput.value = '';
      }
      els.barcodeInput.focus();
    }
  });

  // Drag-and-drop Excel support
  var dragDepth = 0;
  window.addEventListener('dragenter', function (e) {
    e.preventDefault();
    dragDepth++;
    els.dropOverlay.classList.remove('hidden');
  });
  window.addEventListener('dragover', function (e) {
    e.preventDefault();
  });
  window.addEventListener('dragleave', function () {
    dragDepth = Math.max(0, dragDepth - 1);
    if (dragDepth === 0) {
      els.dropOverlay.classList.add('hidden');
    }
  });
  window.addEventListener('drop', function (e) {
    e.preventDefault();
    dragDepth = 0;
    els.dropOverlay.classList.add('hidden');
    if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0]) {
      handleFile(e.dataTransfer.files[0]);
    }
  });

  focusScannerInput(false);
})();
