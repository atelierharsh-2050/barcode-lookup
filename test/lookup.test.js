const test = require('node:test');
const assert = require('node:assert/strict');
const XLSX = require('xlsx');
const BarcodeLookup = require('../src/lookup.js');

test('extractImageUrls handles single and multiple links in one cell with various separators', () => {
  assert.deepEqual(
    BarcodeLookup.extractImageUrls('https://example.com/a.jpg').map((x) => x.src),
    ['https://example.com/a.jpg']
  );

  assert.deepEqual(
    BarcodeLookup.extractImageUrls('https://example.com/a.jpg\nhttps://example.com/b.jpg').map((x) => x.src),
    ['https://example.com/a.jpg', 'https://example.com/b.jpg']
  );

  assert.deepEqual(
    BarcodeLookup.extractImageUrls('https://example.com/a.jpg, https://example.com/b.jpg').map((x) => x.src),
    ['https://example.com/a.jpg', 'https://example.com/b.jpg']
  );

  assert.deepEqual(
    BarcodeLookup.extractImageUrls('https://example.com/a.jpg,https://example.com/b.jpg').map((x) => x.src),
    ['https://example.com/a.jpg', 'https://example.com/b.jpg']
  );

  assert.deepEqual(
    BarcodeLookup.extractImageUrls('https://example.com/a.jpg ; https://example.com/b.jpg').map((x) => x.src),
    ['https://example.com/a.jpg', 'https://example.com/b.jpg']
  );

  // Concatenated with no delimiter at all + Cloudinary URL with commas in path
  assert.deepEqual(
    BarcodeLookup.extractImageUrls(
      'https://encrypted-tbn0.gstatic.com/images?q=tbn:ANd9GcTTWzqFHbby7HwhGwX1Kf_Uz195uPKzc23RQ1IliIgirg&shttps://res.cloudinary.com/cloudinary-marketing/images/c_scale,w_auto,dpr_auto/f_auto,q_auto/v1778746802/create_link_for_image_cta/create_link_for_image_cta.png?_i=AA'
    ).map((x) => x.src),
    [
      'https://encrypted-tbn0.gstatic.com/images?q=tbn:ANd9GcTTWzqFHbby7HwhGwX1Kf_Uz195uPKzc23RQ1IliIgirg&s',
      'https://res.cloudinary.com/cloudinary-marketing/images/c_scale,w_auto,dpr_auto/f_auto,q_auto/v1778746802/create_link_for_image_cta/create_link_for_image_cta.png?_i=AA'
    ]
  );
});

test('normalizeImageUrl converts Google Drive and Dropbox share links', () => {
  assert.equal(
    BarcodeLookup.normalizeImageUrl('https://drive.google.com/file/d/1AbCdEfGhIjK/view?usp=sharing'),
    'https://drive.google.com/thumbnail?id=1AbCdEfGhIjK&sz=w1200'
  );

  assert.equal(
    BarcodeLookup.normalizeImageUrl('https://drive.google.com/open?id=9ZyXwVuT'),
    'https://drive.google.com/thumbnail?id=9ZyXwVuT&sz=w1200'
  );

  assert.equal(
    BarcodeLookup.normalizeImageUrl('https://www.dropbox.com/s/abc/photo.jpg?dl=0'),
    'https://www.dropbox.com/s/abc/photo.jpg?raw=1'
  );
});

test('parseSheetTable, autoDetectMapping, and findByBarcode work end-to-end on real XLSX buffer', () => {
  const wb = XLSX.utils.book_new();
  const sheetData = [
    ['Order Export - December'],
    ['Barcode', 'Image Link', 'Product Name', 'Quantity Ordered', 'Size', 'Extra Column'],
    [8901234567890, 'https://cdn.example.com/item1.jpg', 'Blue Linen Shirt', 1, 'M', 'ignored'],
    ['0045123', 'https://cdn.example.com/item2-a.jpg\nhttps://cdn.example.com/item2-b.jpg', 'Summer Dress', 2, 'S', 'ignored'],
    ['SKU-99', 'https://cdn.example.com/item3-1.jpg,https://cdn.example.com/item3-2.jpg', 'Running Shoes', 2, '42', 'ignored']
  ];
  const ws = XLSX.utils.aoa_to_sheet(sheetData);
  // Simulate Excel formatting a 13-digit number as scientific notation in .w
  ws['A3'].w = '8.90E+12';
  XLSX.utils.book_append_sheet(wb, ws, 'Orders');

  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  const parsedWb = XLSX.read(buf, { type: 'buffer' });
  const parsedTable = BarcodeLookup.parseSheetTable(XLSX, parsedWb.Sheets['Orders']);

  assert.deepEqual(parsedTable.headers, [
    'Barcode',
    'Image Link',
    'Product Name',
    'Quantity Ordered',
    'Size',
    'Extra Column'
  ]);

  const mapping = BarcodeLookup.autoDetectMapping(parsedTable.headers);
  assert.equal(BarcodeLookup.isMappingComplete(mapping), true);
  assert.deepEqual(mapping, {
    barcode: 'Barcode',
    images: 'Image Link',
    productName: 'Product Name',
    quantity: 'Quantity Ordered',
    size: 'Size'
  });

  const index = BarcodeLookup.buildLookupIndex(parsedTable.rows, mapping);
  assert.equal(index.totalIndexed, 3);

  // 13-digit numeric barcode lookup
  const res1 = BarcodeLookup.findByBarcode(index, '8901234567890');
  assert.equal(res1.found, true);
  assert.equal(res1.items[0].productName, 'Blue Linen Shirt');
  assert.equal(res1.items[0].quantity, '1');
  assert.equal(res1.items[0].size, 'M');
  assert.equal(res1.items[0].images.length, 1);

  // Leading-zero barcode with 2 newline-separated image links
  const res2 = BarcodeLookup.findByBarcode(index, '0045123');
  assert.equal(res2.found, true);
  assert.equal(res2.items[0].productName, 'Summer Dress');
  assert.equal(res2.items[0].quantity, '2');
  assert.equal(res2.items[0].size, 'S');
  assert.deepEqual(
    res2.items[0].images.map((i) => i.src),
    ['https://cdn.example.com/item2-a.jpg', 'https://cdn.example.com/item2-b.jpg']
  );

  // Alphanumeric barcode (case-insensitive) with 2 comma-separated image links
  const res3 = BarcodeLookup.findByBarcode(index, 'sku-99');
  assert.equal(res3.found, true);
  assert.equal(res3.items[0].images.length, 2);

  // Missing barcode
  const res4 = BarcodeLookup.findByBarcode(index, '999999');
  assert.equal(res4.found, false);
  assert.equal(res4.items.length, 0);
});

test('hasLongerPrefix distinguishes unique barcodes from prefix collisions', () => {
  const rows = [
    { Barcode: '8901', 'Image Link': 'https://ex.com/a.jpg', 'Product Name': 'A', 'Quantity Ordered': '1', Size: 'M' },
    { Barcode: '8901002', 'Image Link': 'https://ex.com/b.jpg', 'Product Name': 'B', 'Quantity Ordered': '2', Size: 'L' }
  ];
  const index = BarcodeLookup.buildLookupIndex(rows, {
    barcode: 'Barcode',
    images: 'Image Link',
    productName: 'Product Name',
    quantity: 'Quantity Ordered',
    size: 'Size'
  });

  assert.equal(BarcodeLookup.hasLongerPrefix(index, '8901'), true);
  assert.equal(BarcodeLookup.hasLongerPrefix(index, '8901002'), false);
  assert.equal(BarcodeLookup.hasLongerPrefix(index, '999'), false);
});

test('parses user CSV with trailing header space, missing quantity column, and concatenated image URLs', () => {
  const csv = [
    'product name,barcode number ,size,image',
    'harsh,12345678,L,https://encrypted-tbn0.gstatic.com/images?q=tbn:ANd9GcTTWzqFHbby7HwhGwX1Kf_Uz195uPKzc23RQ1IliIgirg&s',
    'harsh2,87654321,m,"https://encrypted-tbn0.gstatic.com/images?q=tbn:ANd9GcTTWzqFHbby7HwhGwX1Kf_Uz195uPKzc23RQ1IliIgirg&shttps://res.cloudinary.com/cloudinary-marketing/images/c_scale,w_auto,dpr_auto/f_auto,q_auto/v1778746802/create_link_for_image_cta/create_link_for_image_cta.png?_i=AA"'
  ].join('\n');

  const wb = XLSX.read(csv, { type: 'string' });
  const table = BarcodeLookup.parseSheetTable(XLSX, wb.Sheets[wb.SheetNames[0]]);
  const mapping = BarcodeLookup.autoDetectMapping(table.headers);

  assert.equal(BarcodeLookup.isMappingComplete(mapping), true);
  assert.deepEqual(mapping, {
    barcode: 'barcode number',
    images: 'image',
    productName: 'product name',
    quantity: '',
    size: 'size'
  });

  const index = BarcodeLookup.buildLookupIndex(table.rows, mapping);
  const res1 = BarcodeLookup.findByBarcode(index, '12345678');
  assert.equal(res1.found, true);
  assert.equal(res1.items[0].productName, 'harsh');
  assert.equal(res1.items[0].size, 'L');
  assert.equal(res1.items[0].images.length, 1);

  const res2 = BarcodeLookup.findByBarcode(index, '87654321');
  assert.equal(res2.found, true);
  assert.equal(res2.items[0].productName, 'harsh2');
  assert.equal(res2.items[0].size, 'm');
  assert.equal(res2.items[0].images.length, 2);
});

test('deeply analyses shipment sheet and resolves single, duplicate-SKU, 2-SKU, and 8-SKU AWBs', () => {
  const csvText = [
    'Shipment,Channel Product Images,Products,Channel,Status,Shipment SKU Quantity,Shipment,Item Type SKUs,Seller SKUs,Item Id Details,Seller SKU Details,AWB,Weight,Weight',
    'uuid-1,5253-N-L~http://assets.example.com/1.jpg,5253-N-L,MYNTRAPPMP,READY_TO_SHIP,1,uuid-1,5253-N-L,5253-N-L,101~5253-N-L~Satin Plain Nightsuit,5253-N-L~Satin Plain Nightsuit,AWB0001,1.0,1.0',
    'uuid-2,840A-L~http://assets.example.com/a.jpg^841A-L~http://assets.example.com/b.jpg^850-L~http://assets.example.com/c.jpg^850A-L~http://assets.example.com/d.jpg^851A-L~http://assets.example.com/e.jpg^852A-L~http://assets.example.com/f.jpg^854-L~http://assets.example.com/g.jpg^870-L~http://assets.example.com/h.jpg,840A-L,MYNTRAPPMP,READY_TO_SHIP,8,uuid-2,"840A-L,841A-L,850-L,850A-L,851A-L,852A-L,854-L,870-L","840A-L,841A-L,850-L,850A-L,851A-L,852A-L,854-L,870-L",1~840A-L~Kaftan^2~841A-L~Kaftan^3~850-L~Kaftan^4~850A-L~Kaftan^5~851A-L~Kaftan^6~852A-L~Kaftan^7~854-L~Kaftan^8~870-L~Kaftan,840A-L~Kaftan^841A-L~Kaftan^850-L~Kaftan^850A-L~Kaftan^851A-L~Kaftan^852A-L~Kaftan^854-L~Kaftan^870-L~Kaftan,AWB0002,2.8,2.8',
    'uuid-3,5253-X-L~http://assets.example.com/dup.jpg,5253-X-L,MYNTRAPPMP,READY_TO_SHIP,1,uuid-3,"5253-X-L,5253-X-L","5253-X-L,5253-X-L",201~5253-X-L~Satin Plain Nightsuit,5253-X-L~Satin Plain Nightsuit,AWB0003,2.0,2.0',
    'uuid-4,7495-B-2XL~http://assets.example.com/pink.jpg^PN1-6232-B-2XL~http://assets.example.com/maroon.jpg,6232-B-2XL,MYNTRAPPMP,READY_TO_SHIP,2,uuid-4,"6232-B-2XL,7495-B-2XL","PN1-6232-B-2XL,7495-B-2XL",301~7495-B-2XL~Tropical Nightsuit^302~6232-B-2XL~Heart Tile Nightsuit,7495-B-2XL~Tropical Nightsuit^PN1-6232-B-2XL~Heart Tile Nightsuit,AWB0004,2.0,2.0'
  ].join('\n');
  const wb = XLSX.read(csvText, { type: 'string' });
  const table = BarcodeLookup.parseSheetTable(XLSX, wb.Sheets[wb.SheetNames[0]]);

  const detection = BarcodeLookup.detectShipmentColumns(table.headers);
  assert.equal(detection.isShipmentSheet, true);
  assert.equal(detection.cols.awb, 'AWB');

  const index = BarcodeLookup.buildShipmentIndex(table.rows, detection.cols);
  assert.equal(index.mode, 'shipment');
  assert.equal(index.analysis.uniqueAwbs, 4);
  assert.equal(index.analysis.totalUnits, 13);
  assert.equal(index.analysis.multiItemShipments, 3);

  // Single SKU AWB
  const single = BarcodeLookup.findByBarcode(index, 'AWB0001');
  assert.equal(single.found, true);
  assert.equal(single.items[0].lineItems.length, 1);
  assert.equal(single.items[0].lineItems[0].sku, '5253-N-L');
  assert.equal(single.items[0].lineItems[0].size, 'L');
  assert.equal(single.items[0].lineItems[0].quantity, 1);
  assert.equal(single.items[0].lineItems[0].images[0].src, 'http://assets.example.com/1.jpg');

  // Duplicate SKU in one shipment ("5253-X-L,5253-X-L" -> Qty 2)
  const dup = BarcodeLookup.findByBarcode(index, 'AWB0003');
  assert.equal(dup.found, true);
  assert.equal(dup.items[0].totalQuantity, 2);
  assert.equal(dup.items[0].lineItems.length, 1);
  assert.equal(dup.items[0].lineItems[0].sku, '5253-X-L');
  assert.equal(dup.items[0].lineItems[0].size, 'L');
  assert.equal(dup.items[0].lineItems[0].quantity, 2);

  // Two-SKU shipment where image order differs from Seller SKUs order
  const twoSku = BarcodeLookup.findByBarcode(index, 'AWB0004');
  assert.equal(twoSku.found, true);
  assert.equal(twoSku.items[0].totalQuantity, 2);
  assert.equal(twoSku.items[0].lineItems.length, 2);
  assert.equal(twoSku.items[0].lineItems[0].sku, 'PN1-6232-B-2XL');
  assert.equal(twoSku.items[0].lineItems[0].size, '2XL');
  assert.equal(twoSku.items[0].lineItems[0].images[0].src, 'http://assets.example.com/maroon.jpg');
  assert.equal(twoSku.items[0].lineItems[1].sku, '7495-B-2XL');
  assert.equal(twoSku.items[0].lineItems[1].images[0].src, 'http://assets.example.com/pink.jpg');

  // Eight-SKU shipment
  const eightSku = BarcodeLookup.findByBarcode(index, 'AWB0002');
  assert.equal(eightSku.found, true);
  assert.equal(eightSku.items[0].totalQuantity, 8);
  assert.equal(eightSku.items[0].lineItems.length, 8);
  assert.equal(eightSku.items[0].lineItems[7].sku, '870-L');
  assert.equal(eightSku.items[0].lineItems[7].size, 'L');
  assert.equal(eightSku.items[0].lineItems[7].images[0].src, 'http://assets.example.com/h.jpg');
});
