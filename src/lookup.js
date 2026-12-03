(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.BarcodeLookup = factory();
  }
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  var FIELD_SPECS = [
    {
      key: 'barcode',
      label: 'Barcode',
      patterns: [
        /^bar\s*code$/i,
        /^awb(\s*(no|num|number|code))?$/i,
        /^barcode(\s*(no|num|number|id))?$/i,
        /^ean(\s*\d+)?$/i,
        /^upc(\s*\d+)?$/i,
        /^sku$/i,
        /^(item|product)\s*code$/i,
        /^scan(\s*code)?$/i,
        /\bbarcode\b/i,
        /\bsku\b/i,
        /\bean\b/i,
        /\bupc\b/i,
        /\bcode\b/i
      ]
    },
    {
      key: 'images',
      label: 'Image Link(s)',
      patterns: [
        /^image(\s*(link|links|url|urls))?$/i,
        /^images(\s*(link|links|url|urls))?$/i,
        /^product\s*image(s)?$/i,
        /^img(\s*(link|url))?$/i,
        /^photo(\s*(link|url))?$/i,
        /^picture(\s*(link|url))?$/i,
        /\bimage\b/i,
        /\bimg\b/i,
        /\bphoto\b/i,
        /\bpicture\b/i,
        /\bpic\b/i,
        /\burl\b/i,
        /\blink\b/i
      ]
    },
    {
      key: 'productName',
      label: 'Product Name',
      patterns: [
        /^product\s*name$/i,
        /^item\s*name$/i,
        /^product(\s*title)?$/i,
        /^item$/i,
        /^name$/i,
        /^title$/i,
        /\bproduct\s*name\b/i,
        /\bitem\s*name\b/i,
        /\bproduct\b/i,
        /\bname\b/i,
        /\btitle\b/i,
        /\bdescription\b/i
      ]
    },
    {
      key: 'quantity',
      label: 'Quantity Ordered',
      patterns: [
        /^quantity\s*ordered$/i,
        /^ordered\s*quantity$/i,
        /^qty\s*ordered$/i,
        /^ordered\s*qty$/i,
        /^order\s*(qty|quantity)$/i,
        /^quantity$/i,
        /^qty$/i,
        /\bquantity\b/i,
        /\bqty\b/i,
        /\bordered\b/i,
        /\bunits\b/i,
        /\bcount\b/i
      ]
    },
    {
      key: 'size',
      label: 'Size',
      patterns: [
        /^size$/i,
        /^product\s*size$/i,
        /^item\s*size$/i,
        /^sizes$/i,
        /\bsize\b/i,
        /\bvariant\b/i,
        /\bdimension\b/i
      ]
    }
  ];

  function normalizeImageUrl(rawUrl) {
    var url = String(rawUrl || '').trim();
    if (!url) return '';

    // Convert Google Drive file links to an embeddable thumbnail/image endpoint
    var driveFileMatch = url.match(/https?:\/\/drive\.google\.com\/file\/d\/([a-zA-Z0-9_-]+)/i);
    if (driveFileMatch) {
      return 'https://drive.google.com/thumbnail?id=' + driveFileMatch[1] + '&sz=w1200';
    }

    var driveOpenMatch = url.match(/https?:\/\/drive\.google\.com\/(?:open|uc)\?[^#]*\bid=([a-zA-Z0-9_-]+)/i);
    if (driveOpenMatch) {
      return 'https://drive.google.com/thumbnail?id=' + driveOpenMatch[1] + '&sz=w1200';
    }

    // Convert Dropbox ?dl=0 share links to ?raw=1 so <img> renders the image directly
    if (/https?:\/\/(?:www\.)?dropbox\.com\//i.test(url)) {
      if (/[?&]dl=0\b/i.test(url)) {
        return url.replace(/([?&])dl=0\b/i, '$1raw=1');
      }
      if (!/[?&]raw=1\b/i.test(url)) {
        return url + (url.indexOf('?') === -1 ? '?raw=1' : '&raw=1');
      }
    }

    // Avoid mixed-content blocks when hosted on HTTPS (e.g., GitHub Pages)
    if (
      typeof window !== 'undefined' &&
      window.location &&
      window.location.protocol === 'https:' &&
      /^http:\/\//i.test(url)
    ) {
      return 'https://' + url.slice(7);
    }

    return url;
  }

  function extractImageUrls(cellValue) {
    var text = String(cellValue == null ? '' : cellValue).trim();
    if (!text) return [];

    // Separate concatenated URLs even with no delimiter (e.g. "...&shttps://...")
    // while avoiding splitting query parameters like "?next=https://..."
    var separated = text.replace(/([^=\s])((?:https?:\/\/|samples\/))/gi, '$1 $2');
    var matches = separated.match(/(?:https?:\/\/|samples\/)[^\s"'<>|^~]+/gi) || [];

    var results = [];
    for (var i = 0; i < matches.length; i++) {
      var part = matches[i].replace(/[,;.\])}>]+$/g, '').trim();
      if (part) {
        results.push({
          originalUrl: part,
          src: normalizeImageUrl(part)
        });
      }
    }

    return results;
  }

  function readCellText(cell) {
    if (!cell) return '';
    var text = '';

    if (cell.t === 'n') {
      // Preserve leading zeros if formatted string exists without scientific notation
      if (typeof cell.w === 'string' && !/[eE][+-]?\d+/.test(cell.w)) {
        text = cell.w.trim();
      } else if (cell.v != null) {
        text = String(cell.v).trim();
      }
    } else if (typeof cell.w === 'string' && cell.w.trim() !== '') {
      text = cell.w.trim();
    } else if (cell.v != null) {
      text = String(cell.v).trim();
    }

    // If cell has an Excel hyperlink target not already in text, append it
    if (cell.l && cell.l.Target) {
      var target = String(cell.l.Target).trim();
      if (target && text.indexOf(target) === -1 && /^https?:\/\//i.test(target)) {
        text = text ? text + ' ' + target : target;
      }
    }

    return text;
  }

  function extractSheetRows(XLSX, worksheet) {
    if (!worksheet || !worksheet['!ref']) {
      return [];
    }

    var range = XLSX.utils.decode_range(worksheet['!ref']);
    var colLetters = [];
    for (var c = range.s.c; c <= range.e.c; c++) {
      colLetters.push(XLSX.utils.encode_col(c));
    }

    var rows = [];

    for (var r = range.s.r; r <= range.e.r; r++) {
      var rowNumStr = String(r + 1);
      var row = [];
      var hasValue = false;
      for (var ci = 0; ci < colLetters.length; ci++) {
        var addr = colLetters[ci] + rowNumStr;
        var val = readCellText(worksheet[addr]);
        if (val !== '') hasValue = true;
        row.push(val);
      }
      if (hasValue) {
        rows.push({
          rowNumber: r + 1,
          values: row
        });
      }
    }

    return rows;
  }

  function scoreHeaderRow(values) {
    var score = 0;
    var nonEmpty = 0;
    for (var i = 0; i < values.length; i++) {
      var v = String(values[i] || '').trim();
      if (!v) continue;
      nonEmpty++;
      if (/^https?:\/\//i.test(v)) {
        score -= 3;
        continue;
      }
      for (var s = 0; s < FIELD_SPECS.length; s++) {
        var patterns = FIELD_SPECS[s].patterns;
        for (var p = 0; p < patterns.length; p++) {
          if (patterns[p].test(v)) {
            score += p < 4 ? 5 : 2;
            break;
          }
        }
      }
    }
    return score * 10 + nonEmpty;
  }

  function parseSheetTable(XLSX, worksheet) {
    var rawRows = extractSheetRows(XLSX, worksheet);
    if (rawRows.length === 0) {
      return { headers: [], rows: [] };
    }

    var searchLimit = Math.min(rawRows.length, 10);
    var headerIdx = 0;
    var bestScore = -Infinity;

    for (var i = 0; i < searchLimit; i++) {
      var s = scoreHeaderRow(rawRows[i].values);
      if (s > bestScore) {
        bestScore = s;
        headerIdx = i;
      }
    }

    var headerRow = rawRows[headerIdx].values;
    var colCount = headerRow.length;
    for (var r = headerIdx + 1; r < rawRows.length; r++) {
      if (rawRows[r].values.length > colCount) {
        colCount = rawRows[r].values.length;
      }
    }

    var usedNames = {};
    var headers = [];
    for (var c = 0; c < colCount; c++) {
      var base = String(headerRow[c] || '').trim() || 'Column ' + (c + 1);
      var name = base;
      var suffix = 2;
      while (usedNames[name]) {
        name = base + ' (' + suffix + ')';
        suffix++;
      }
      usedNames[name] = true;
      headers.push(name);
    }

    var dataRows = [];
    for (var d = headerIdx + 1; d < rawRows.length; d++) {
      var values = rawRows[d].values;
      var record = { __rowNumber: rawRows[d].rowNumber };
      for (var k = 0; k < headers.length; k++) {
        record[headers[k]] = values[k] != null ? String(values[k]).trim() : '';
      }
      dataRows.push(record);
    }

    return {
      headers: headers,
      rows: dataRows
    };
  }

  function autoDetectMapping(headers) {
    var mapping = {
      barcode: '',
      images: '',
      productName: '',
      quantity: '',
      size: ''
    };
    var usedHeaders = {};

    // Score every (field, header) pair, preferring earlier/more-specific pattern matches
    var candidates = [];
    for (var s = 0; s < FIELD_SPECS.length; s++) {
      var spec = FIELD_SPECS[s];
      for (var h = 0; h < headers.length; h++) {
        var header = headers[h];
        for (var p = 0; p < spec.patterns.length; p++) {
          if (spec.patterns[p].test(header)) {
            candidates.push({
              key: spec.key,
              header: header,
              score: 100 - p
            });
            break;
          }
        }
      }
    }

    candidates.sort(function (a, b) {
      return b.score - a.score;
    });

    for (var i = 0; i < candidates.length; i++) {
      var cand = candidates[i];
      if (!mapping[cand.key] && !usedHeaders[cand.header]) {
        mapping[cand.key] = cand.header;
        usedHeaders[cand.header] = true;
      }
    }

    return mapping;
  }

  function isMappingComplete(mapping) {
    return Boolean(
      mapping &&
        mapping.barcode &&
        mapping.images &&
        mapping.productName
    );
  }

  function normalizeBarcodeKey(value) {
    return String(value == null ? '' : value).trim().toLowerCase();
  }

  function stripLeadingZeros(value) {
    var stripped = value.replace(/^0+/, '');
    return stripped === '' ? '0' : stripped;
  }

  function buildPrefixSet(exactMap) {
    var prefixSet = Object.create(null);
    var keys = Object.keys(exactMap);
    for (var i = 0; i < keys.length; i++) {
      var key = keys[i];
      for (var len = 1; len < key.length; len++) {
        prefixSet[key.slice(0, len)] = true;
      }
    }
    return prefixSet;
  }

  function buildLookupIndex(rows, mapping) {
    var exactMap = Object.create(null);
    var looseMap = Object.create(null);

    if (!mapping || !mapping.barcode) {
      return { exactMap: exactMap, looseMap: looseMap, prefixSet: Object.create(null), totalIndexed: 0 };
    }

    var totalIndexed = 0;
    for (var i = 0; i < rows.length; i++) {
      var row = rows[i];
      var rawBarcode = String(row[mapping.barcode] || '').trim();
      if (!rawBarcode) continue;

      totalIndexed++;
      var entry = {
        rowNumber: row.__rowNumber || i + 2,
        barcode: rawBarcode,
        images: mapping.images ? extractImageUrls(row[mapping.images]) : [],
        rawImagesValue: mapping.images ? String(row[mapping.images] || '') : '',
        productName: mapping.productName ? String(row[mapping.productName] || '').trim() : '',
        quantity: mapping.quantity ? String(row[mapping.quantity] || '').trim() : '',
        size: mapping.size ? String(row[mapping.size] || '').trim() : ''
      };

      var exactKey = normalizeBarcodeKey(rawBarcode);
      if (!exactMap[exactKey]) exactMap[exactKey] = [];
      exactMap[exactKey].push(entry);

      if (/^\d+$/.test(exactKey)) {
        var looseKey = stripLeadingZeros(exactKey);
        if (!looseMap[looseKey]) looseMap[looseKey] = [];
        looseMap[looseKey].push(entry);
      }
    }

    return {
      exactMap: exactMap,
      looseMap: looseMap,
      prefixSet: buildPrefixSet(exactMap),
      totalIndexed: totalIndexed
    };
  }

  function hasLongerPrefix(index, scannedCode) {
    var query = normalizeBarcodeKey(scannedCode);
    if (!query || !index) return false;
    if (index.prefixSet) {
      return Boolean(index.prefixSet[query]);
    }
    if (!index.exactMap) return false;

    var keys = Object.keys(index.exactMap);
    for (var i = 0; i < keys.length; i++) {
      if (keys[i].length > query.length && keys[i].indexOf(query) === 0) {
        return true;
      }
    }
    return false;
  }

  function extractSizeFromSku(sku) {
    var clean = String(sku || '').trim();
    if (!clean) return '';

    var parts = clean.split(/[-_\s]+/);
    var last = parts[parts.length - 1] || '';
    if (/^(?:XXS|XS|S|M|L|XL|XXL|XXXL|XXXXL|2XL|3XL|4XL|5XL|6XL|FREE|FREESIZE|FS|OS|ONESIZE)$/i.test(last)) {
      return last.toUpperCase();
    }
    if (parts.length > 1 && /^(?:UK|EU|US)?\d{1,2}$/i.test(last)) {
      var numMatch = last.match(/\d+/);
      var num = numMatch ? parseInt(numMatch[0], 10) : 0;
      if (/^(?:UK|EU|US)/i.test(last) || (num >= 20 && num <= 54)) {
        return last.toUpperCase();
      }
    }
    return '';
  }

  function findHeader(headers, patterns) {
    for (var p = 0; p < patterns.length; p++) {
      for (var h = 0; h < headers.length; h++) {
        if (patterns[p].test(headers[h])) {
          return headers[h];
        }
      }
    }
    return '';
  }

  function detectShipmentColumns(headers) {
    var cols = {
      awb: findHeader(headers, [/^awb$/i, /^awb\s*(no|num|number|code)$/i, /\bawb\b/i]),
      channelImages: findHeader(headers, [/^channel\s*product\s*images?$/i, /^product\s*images?$/i]),
      sellerSkus: findHeader(headers, [/^seller\s*skus?$/i]),
      itemTypeSkus: findHeader(headers, [/^item\s*type\s*skus?$/i]),
      products: findHeader(headers, [/^products?$/i]),
      sellerSkuDetails: findHeader(headers, [/^seller\s*sku\s*details$/i]),
      itemIdDetails: findHeader(headers, [/^item\s*id\s*details$/i]),
      skuQty: findHeader(headers, [/^shipment\s*sku\s*quantity$/i]),
      orderItemIds: findHeader(headers, [/^order\s*item\s*ids?$/i]),
      channel: findHeader(headers, [/^channel$/i, /^channelcode$/i]),
      status: findHeader(headers, [/^status$/i])
    };

    var isShipment = Boolean(
      cols.awb && (cols.channelImages || cols.sellerSkus || cols.itemTypeSkus || cols.sellerSkuDetails)
    );

    return {
      isShipmentSheet: isShipment,
      cols: cols
    };
  }

  function parseCaretPairs(rawText, threePartMode) {
    var list = [];
    var byKey = Object.create(null);
    var text = String(rawText || '').trim();
    if (!text) return { list: list, byKey: byKey };

    var entries = text.split('^');
    for (var i = 0; i < entries.length; i++) {
      var entry = entries[i].trim();
      if (!entry) continue;
      var tildeIdx = entry.indexOf('~');
      if (tildeIdx === -1) {
        list.push({ sku: '', value: entry });
        continue;
      }

      var key = '';
      var val = '';
      if (threePartMode) {
        var parts = entry.split('~');
        if (parts.length >= 3) {
          key = parts[1].trim();
          val = parts.slice(2).join('~').trim();
        } else {
          key = parts[0].trim();
          val = parts.slice(1).join('~').trim();
        }
      } else {
        key = entry.slice(0, tildeIdx).trim();
        val = entry.slice(tildeIdx + 1).trim();
      }

      var item = { sku: key, value: val };
      list.push(item);
      if (key) {
        var norm = normalizeBarcodeKey(key);
        if (!byKey[norm]) byKey[norm] = val;
      }
    }

    return { list: list, byKey: byKey };
  }

  function lookupBySkuMap(mapObj, sku) {
    var norm = normalizeBarcodeKey(sku);
    if (!norm) return '';
    if (mapObj[norm]) return mapObj[norm];

    // Fallback when Seller SKU has a prefix (e.g., "PN1-6232-B-2XL" vs "6232-B-2XL")
    var keys = Object.keys(mapObj);
    for (var i = 0; i < keys.length; i++) {
      var k = keys[i];
      if (norm.length > k.length && norm.slice(-k.length - 1) === '-' + k) {
        return mapObj[k];
      }
      if (k.length > norm.length && k.slice(-norm.length - 1) === '-' + norm) {
        return mapObj[k];
      }
    }
    return '';
  }

  function buildShipmentIndex(rows, cols) {
    var exactMap = Object.create(null);
    var looseMap = Object.create(null);
    var totalIndexed = 0;
    var totalUnits = 0;
    var multiItemShipments = 0;
    var skuSet = Object.create(null);
    var missingImagesCount = 0;

    for (var i = 0; i < rows.length; i++) {
      var row = rows[i];
      var awb = cols.awb ? String(row[cols.awb] || '').trim() : '';
      if (!awb) continue;

      totalIndexed++;

      var parsedImages = parseCaretPairs(cols.channelImages ? row[cols.channelImages] : '', false);
      var parsedNames = parseCaretPairs(cols.sellerSkuDetails ? row[cols.sellerSkuDetails] : '', false);
      var parsedItemIdNames = parseCaretPairs(cols.itemIdDetails ? row[cols.itemIdDetails] : '', true);

      // Merge Item Id Details into name map as fallback
      var itemIdKeys = Object.keys(parsedItemIdNames.byKey);
      for (var n = 0; n < itemIdKeys.length; n++) {
        if (!parsedNames.byKey[itemIdKeys[n]]) {
          parsedNames.byKey[itemIdKeys[n]] = parsedItemIdNames.byKey[itemIdKeys[n]];
        }
      }

      var rawSkuStr =
        (cols.sellerSkus && row[cols.sellerSkus]) ||
        (cols.itemTypeSkus && row[cols.itemTypeSkus]) ||
        (cols.products && row[cols.products]) ||
        '';

      var skuTokens = [];
      if (String(rawSkuStr).trim()) {
        var splitSkus = String(rawSkuStr).split(',');
        for (var s = 0; s < splitSkus.length; s++) {
          var tok = splitSkus[s].trim();
          if (tok) skuTokens.push(tok);
        }
      } else if (parsedImages.list.length > 0) {
        for (var pi = 0; pi < parsedImages.list.length; pi++) {
          if (parsedImages.list[pi].sku) skuTokens.push(parsedImages.list[pi].sku);
        }
      }

      // Group repeated SKUs in the same shipment (e.g. "5253-X-L,5253-X-L" -> qty 2)
      var groupedMap = Object.create(null);
      var groupedOrder = [];
      for (var t = 0; t < skuTokens.length; t++) {
        var sku = skuTokens[t];
        var skuKey = normalizeBarcodeKey(sku);
        if (!groupedMap[skuKey]) {
          groupedMap[skuKey] = {
            sku: sku,
            quantity: 0,
            firstIndex: groupedOrder.length
          };
          groupedOrder.push(groupedMap[skuKey]);
        }
        groupedMap[skuKey].quantity++;
        skuSet[skuKey] = true;
      }

      var lineItems = [];
      var shipmentQty = 0;

      for (var g = 0; g < groupedOrder.length; g++) {
        var grp = groupedOrder[g];
        shipmentQty += grp.quantity;

        var imgUrl = lookupBySkuMap(parsedImages.byKey, grp.sku);
        if (!imgUrl && parsedImages.list[g] && parsedImages.list[g].value) {
          imgUrl = parsedImages.list[g].value;
        } else if (!imgUrl && parsedImages.list.length === 1 && parsedImages.list[0].value) {
          imgUrl = parsedImages.list[0].value;
        }

        var itemImages = imgUrl ? extractImageUrls(imgUrl) : [];
        if (itemImages.length === 0) missingImagesCount++;

        var itemName = lookupBySkuMap(parsedNames.byKey, grp.sku);
        if (!itemName && parsedNames.list[g] && parsedNames.list[g].value) {
          itemName = parsedNames.list[g].value;
        } else if (!itemName && parsedNames.list.length === 1 && parsedNames.list[0].value) {
          itemName = parsedNames.list[0].value;
        }

        lineItems.push({
          sku: grp.sku,
          size: extractSizeFromSku(grp.sku),
          quantity: grp.quantity,
          productName: itemName || grp.sku,
          images: itemImages
        });
      }

      // If no SKUs were parsed at all but images exist, emit fallback items
      if (lineItems.length === 0 && parsedImages.list.length > 0) {
        for (var fi = 0; fi < parsedImages.list.length; fi++) {
          var fSku = parsedImages.list[fi].sku || '';
          var fImgs = extractImageUrls(parsedImages.list[fi].value);
          lineItems.push({
            sku: fSku,
            size: extractSizeFromSku(fSku),
            quantity: 1,
            productName: fSku || 'Item ' + (fi + 1),
            images: fImgs
          });
          shipmentQty += 1;
        }
      }

      totalUnits += shipmentQty;
      if (shipmentQty > 1 || lineItems.length > 1) {
        multiItemShipments++;
      }

      var allImages = [];
      for (var li = 0; li < lineItems.length; li++) {
        for (var im = 0; im < lineItems[li].images.length; im++) {
          allImages.push(lineItems[li].images[im]);
        }
      }

      var entry = {
        mode: 'shipment',
        rowNumber: row.__rowNumber || i + 2,
        barcode: awb,
        awb: awb,
        channel: cols.channel ? String(row[cols.channel] || '').trim() : '',
        status: cols.status ? String(row[cols.status] || '').trim() : '',
        totalQuantity: shipmentQty,
        lineItems: lineItems,
        images: allImages,
        sku: lineItems.map(function (x) { return x.sku; }).join(', '),
        size: lineItems.map(function (x) { return x.size; }).filter(Boolean).join(', '),
        productName: lineItems.map(function (x) { return x.productName; }).join(' + '),
        quantity: String(shipmentQty)
      };

      var exactKey = normalizeBarcodeKey(awb);
      if (!exactMap[exactKey]) exactMap[exactKey] = [];
      exactMap[exactKey].push(entry);

      if (/^\d+$/.test(exactKey)) {
        var looseKey = stripLeadingZeros(exactKey);
        if (!looseMap[looseKey]) looseMap[looseKey] = [];
        looseMap[looseKey].push(entry);
      }
    }

    return {
      mode: 'shipment',
      exactMap: exactMap,
      looseMap: looseMap,
      prefixSet: buildPrefixSet(exactMap),
      totalIndexed: totalIndexed,
      analysis: {
        totalShipments: totalIndexed,
        uniqueAwbs: Object.keys(exactMap).length,
        totalUnits: totalUnits,
        uniqueSkuCount: Object.keys(skuSet).length,
        multiItemShipments: multiItemShipments,
        missingImagesCount: missingImagesCount
      }
    };
  }

  function findByBarcode(index, scannedCode) {
    var query = String(scannedCode == null ? '' : scannedCode).trim();
    if (!query) {
      return { found: false, barcode: '', items: [] };
    }

    var exactKey = normalizeBarcodeKey(query);
    var matches = index && index.exactMap ? index.exactMap[exactKey] : null;

    if (!matches && /^\d+$/.test(exactKey) && index && index.looseMap) {
      matches = index.looseMap[stripLeadingZeros(exactKey)] || null;
    }

    if (!matches || matches.length === 0) {
      return { found: false, barcode: query, items: [] };
    }

    return {
      found: true,
      barcode: query,
      items: matches
    };
  }

  return {
    FIELD_SPECS: FIELD_SPECS,
    normalizeImageUrl: normalizeImageUrl,
    extractImageUrls: extractImageUrls,
    parseSheetTable: parseSheetTable,
    autoDetectMapping: autoDetectMapping,
    isMappingComplete: isMappingComplete,
    buildLookupIndex: buildLookupIndex,
    extractSizeFromSku: extractSizeFromSku,
    detectShipmentColumns: detectShipmentColumns,
    buildShipmentIndex: buildShipmentIndex,
    hasLongerPrefix: hasLongerPrefix,
    findByBarcode: findByBarcode
  };
});
