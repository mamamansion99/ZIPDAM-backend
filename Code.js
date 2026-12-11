/**
 * ZIPDAM Backend - Google Apps Script Web App
 *
 * Canonical customer identity:
 *   customerId === lineUserId (LINE user ID beginning with "U")
 * Same LINE ID is always one customer, even if displayName changes.
 *
 * Endpoints:
 *   GET  ?action=catalog
 *   GET  ?action=health
 *   POST {action:"order", idToken, lineUserId, displayName, store, area, address, phone, cart:[...]}
 *   POST {action:"me", idToken, lineUserId?}
 *   POST {action:"customer_profile|customer_profile_set", ...}
 *   POST {action:"customer_summary", idToken, lineUserId?}
 *   POST {action:"favorites_get|favorites_add|favorites_remove", ...}
 *   POST {action:"templates_get|templates_add|templates_delete", ...}
 *   POST {action:"frequent_get", idToken, lineUserId?, limit}
 *   POST {action:"admin_status", idToken, lineUserId}
 *   POST {action:"admin_customers_search", idToken, lineUserId, query}
 *   POST {action:"admin_directory", idToken, lineUserId}  → ร้านทั้งหมด (แท็บ Store) + ลูกค้าทุกคนพร้อม storeId สำหรับเลือก ซอย → ร้าน → คน
 *   POST {action:"admin_customer_create", idToken, lineUserId, displayName, store, area, phone, address, storeId?}
 *   POST {action:"admin_order", idToken, lineUserId, selectedCustomerId, cart:[...]}
 */

const ZIPDAM_SCHEMA = Object.freeze({
  Product: ['SKU', 'Brand', 'Size', 'Name', 'mm', 'pack', 'price', 'promo_price', 'image_key', 'active', 'Cost'],
  Customer: ['lineUserId', 'customerId', 'name', 'displayName', 'type', 'store', 'storeId', 'area', 'phone', 'defaultAddress', 'createdAt', 'lastSeenAt', 'note', 'status', 'linkedAt', 'loyaltyNote'],
  Orders: ['OrderID', 'CreatedAt', 'lineUserId', 'displayName', 'customerId', 'store', 'itemsTotal', 'shippingFee', 'grandTotal', 'status', 'address', 'phone', 'note', 'createdByLineUserId', 'orderMode', 'loyaltyStatus', 'pointsEarned', 'rewardApplied'],
  OrderItems: ['OrderID', 'SKU', 'Brand', 'Size', 'Name', 'qty', 'unitPrice', 'lineTotal', 'Profit', 'Cost'],
  Favorites: ['lineUserId', 'SKU', 'Brand', 'Size', 'Name', 'createdAt', 'updatedAt'],
  Templates: ['templateId', 'lineUserId', 'templateName', 'itemsJson', 'createdAt', 'updatedAt', 'lastUsedAt', 'note'],
  LoyaltyLedger: ['LedgerID', 'CreatedAt', 'customerId', 'OrderID', 'Type', 'PurchaseAmount', 'Points', 'CreatedByLineUserId', 'Note', 'Status'],
  Rewards: ['RewardID', 'RewardName', 'RequiredSpend', 'RequiredPoints', 'RewardType', 'RewardValue', 'Active', 'StartDate', 'EndDate', 'Note']
});

function getConfig_() {
  const props = PropertiesService.getScriptProperties();
  const adminLineUserIds = parseLineUserIds_([
    props.getProperty('ADMIN_LINE_USER_IDS'),
    props.getProperty('ADMIN_LINE_USER_ID')
  ].filter(Boolean).join(','));

  return {
    SHEET_ID: props.getProperty('SHEET_ID') || '11sUClcToFNjQXafrZUgRaLGZW3NO2-cAfSIxe2IgsoE',
    LINE_LOGIN_CHANNEL_ID: props.getProperty('LINE_LOGIN_CHANNEL_ID') || '2008727011',
    LINE_MESSAGING_TOKEN: props.getProperty('LINE_MESSAGING_TOKEN') || '',
    N8N_WEBHOOK_URL: props.getProperty('N8N_WEBHOOK_URL') || '',
    // Static PromptPay QR sent to customers after their order card.
    // Set the property to an empty string to stop sending it.
    PAYMENT_QR_URL: props.getProperty('PAYMENT_QR_URL') ?? 'https://zipdam-vert.vercel.app/promptpay-qr.png',
    ADMIN_LINE_USER_ID: adminLineUserIds[0] || '',
    ADMIN_LINE_USER_IDS: adminLineUserIds,
    FIXED_SHIPPING: numberProperty_(props, 'FIXED_SHIPPING', 20),
    LOW_ORDER_SHIPPING: numberProperty_(props, 'LOW_ORDER_SHIPPING', 30),
    SHIPPING_THRESHOLD: numberProperty_(props, 'SHIPPING_THRESHOLD', 200),
    ALLOW_GUEST_ORDERS: boolProperty_(props, 'ALLOW_GUEST_ORDERS', false),
    ALLOW_LINE_ID_MISMATCH: boolProperty_(props, 'ALLOW_LINE_ID_MISMATCH', false)
  };
}

function numberProperty_(props, key, fallback) {
  const raw = props.getProperty(key);
  if (raw === null || raw === '') return fallback;
  const value = Number(raw);
  return Number.isFinite(value) ? value : fallback;
}

function boolProperty_(props, key, fallback) {
  const raw = props.getProperty(key);
  if (raw === null || raw === '') return fallback;
  return String(raw).toLowerCase() === 'true';
}

function configureAdminLineUserIds(lineUserIds) {
  const ids = parseLineUserIds_(
    Array.isArray(lineUserIds) ? lineUserIds.join(',') : lineUserIds
  );
  assert_(ids.length > 0, 'At least one valid LINE user ID is required');
  PropertiesService
    .getScriptProperties()
    .setProperty('ADMIN_LINE_USER_IDS', ids.join(','));
  return { ok: true, count: ids.length };
}

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const action = String(e?.parameter?.action || '');
    if (action === 'catalog') {
      return json_({ ok: true, catalog: getCatalog_(), bestSellers: safeBestSellers_() });
    }
    if (action === 'health') return json_(getHealth_());
    return json_({ ok: false, error: 'Unknown GET action. Use catalog or health.' });
  } catch (err) {
    return json_({ ok: false, error: errorMessage_(err) });
  }
}

function doPost(e) {
  try {
    const body = parseJsonBody_(e);
    const action = String(body.action || '');

    switch (action) {
      case 'order': return json_(handleOrder_(body));
      case 'me': return json_(handleMe_(body));
      case 'customer_profile': return json_(handleCustomerProfileGet_(body));
      case 'customer_profile_set': return json_(handleCustomerProfileSet_(body));
      case 'customer_summary': return json_(handleCustomerSummary_(body));
      case 'favorites_get': return json_(handleFavoritesGet_(body));
      case 'favorites_add': return json_(handleFavoritesAdd_(body));
      case 'favorites_remove': return json_(handleFavoritesRemove_(body));
      case 'templates_get': return json_(handleTemplatesGet_(body));
      case 'templates_add': return json_(handleTemplatesAdd_(body));
      case 'templates_delete': return json_(handleTemplatesDelete_(body));
      case 'frequent_get': return json_(handleFrequentGet_(body));
      case 'admin_status': return json_(handleAdminStatus_(body));
      case 'admin_customers_search': return json_(handleAdminCustomersSearch_(body));
      case 'admin_directory': return json_(handleAdminDirectory_(body));
      case 'admin_customer_create': return json_(handleAdminCustomerCreate_(body));
      case 'admin_order': return json_(handleAdminOrder_(body));
      case 'admin_store_prices': return json_(handleAdminStorePrices_(body));
      default: return json_({ ok: false, error: 'Unknown POST action.' });
    }
  } catch (err) {
    return json_({ ok: false, error: errorMessage_(err) });
  }
}

function parseJsonBody_(e) {
  if (!e?.postData?.contents) return {};
  try {
    return JSON.parse(e.postData.contents);
  } catch (_) {
    throw new Error('Invalid JSON body');
  }
}

function errorMessage_(err) {
  return String(err?.message || err || 'Unknown error');
}

function assert_(condition, message) {
  if (!condition) throw new Error(message);
}

function text_(value) {
  return String(value ?? '').trim();
}

function toNumber_(value) {
  const number = Number(value);
  return Number.isFinite(number) ? number : 0;
}

function nowIso_() {
  return new Date().toISOString();
}

function isRealLineUserId_(value) {
  return /^U[0-9a-f]{32}$/i.test(text_(value));
}

function isManualCustomerId_(value) {
  return /^MANUAL-\d+$/i.test(text_(value));
}

function parseLineUserIds_(value) {
  return Array.from(new Set(
    text_(value)
      .split(/[\s,;]+/)
      .map(id => text_(id))
      .filter(isRealLineUserId_)
  ));
}

function formatTHB_(value) {
  return '฿' + Number(value || 0).toLocaleString('th-TH');
}

/* =========================
 * LINE IDENTITY
 * ========================= */

function verifyLineIdToken_(idToken) {
  const { LINE_LOGIN_CHANNEL_ID } = getConfig_();
  assert_(text_(idToken), 'Missing idToken');

  const response = UrlFetchApp.fetch('https://api.line.me/oauth2/v2.1/verify', {
    method: 'post',
    contentType: 'application/x-www-form-urlencoded',
    payload: {
      id_token: idToken,
      client_id: LINE_LOGIN_CHANNEL_ID
    },
    muteHttpExceptions: true
  });

  const status = response.getResponseCode();
  const raw = response.getContentText();
  let data = {};
  try { data = JSON.parse(raw); } catch (_) {}

  if (status !== 200) {
    throw new Error('LINE token verify failed: ' + (data.error_description || data.error || raw));
  }

  assert_(data.sub, 'LINE token is valid but sub is missing');
  return data;
}

function resolveIdentity_(body, options) {
  const settings = Object.assign({
    requireLine: false,
    allowGuest: false
  }, options || {});

  const config = getConfig_();
  const providedLineUserId = text_(body.lineUserId);
  const providedDisplayName = text_(body.displayName);

  const suppliedIdToken = text_(body.idToken);
  const verified = suppliedIdToken ? verifyLineIdToken_(suppliedIdToken) : null;
  const tokenVerified = Boolean(verified);

  const verifiedLineUserId = isRealLineUserId_(verified?.sub) ? text_(verified.sub) : '';
  const bodyLineUserId = isRealLineUserId_(providedLineUserId) ? providedLineUserId : '';

  if (
    verifiedLineUserId &&
    bodyLineUserId &&
    verifiedLineUserId !== bodyLineUserId &&
    !config.ALLOW_LINE_ID_MISMATCH
  ) {
    throw new Error('LINE identity mismatch');
  }

  if (providedLineUserId && !bodyLineUserId) {
    throw new Error('Invalid LINE user ID');
  }

  if (verifiedLineUserId) {
    const resolvedLineUserId =
      bodyLineUserId &&
      bodyLineUserId !== verifiedLineUserId &&
      config.ALLOW_LINE_ID_MISMATCH
        ? bodyLineUserId
        : verifiedLineUserId;
    return {
      lineUserId: resolvedLineUserId,
      customerId: resolvedLineUserId,
      displayName: text_(verified?.name) || providedDisplayName || 'LINE customer',
      tokenVerified,
      tokenError: '',
      isGuest: false
    };
  }

  if (bodyLineUserId) {
    throw new Error('LINE authentication required. Please reopen this page inside LINE and log in again');
  }

  if (settings.requireLine || !settings.allowGuest || !config.ALLOW_GUEST_ORDERS) {
    throw new Error('Please open this page inside LINE and log in again');
  }

  const guestId = 'GUEST-' + Date.now();
  return {
    lineUserId: guestId,
    customerId: '',
    displayName: providedDisplayName || 'Guest',
    tokenVerified,
    tokenError: '',
    isGuest: true
  };
}

function isAdminLineUserId_(lineUserId) {
  return getConfig_().ADMIN_LINE_USER_IDS.includes(text_(lineUserId));
}

function resolveVerifiedActor_(body) {
  const verified = verifyLineIdToken_(body.idToken);
  const lineUserId = text_(verified?.sub);
  const providedLineUserId = text_(body.lineUserId);
  assert_(isRealLineUserId_(lineUserId), 'Invalid verified LINE user ID');
  if (providedLineUserId) {
    assert_(isRealLineUserId_(providedLineUserId), 'Invalid LINE user ID');
    assert_(providedLineUserId === lineUserId, 'LINE identity mismatch');
  }
  return {
    lineUserId,
    customerId: lineUserId,
    displayName: text_(verified?.name) || text_(body.displayName) || 'LINE customer',
    tokenVerified: true,
    tokenError: '',
    isGuest: false
  };
}

function requireAdmin_(body) {
  const identity = resolveVerifiedActor_(body);
  assert_(isAdminLineUserId_(identity.lineUserId), 'Admin access required');
  return identity;
}

/* =========================
 * SHEET HELPERS
 * ========================= */

function openDb_() {
  return SpreadsheetApp.openById(getConfig_().SHEET_ID);
}

function getSheet_(name) {
  const sheet = openDb_().getSheetByName(name);
  if (!sheet) throw new Error('Missing sheet: ' + name);
  return sheet;
}

function getHeaderInfo_(sheet) {
  const lastColumn = sheet.getLastColumn();
  assert_(lastColumn > 0, 'Sheet has no columns: ' + sheet.getName());

  const headers = sheet.getRange(1, 1, 1, lastColumn).getDisplayValues()[0];
  const map = {};
  const duplicates = [];

  headers.forEach((header, index) => {
    const key = text_(header);
    if (!key) return;
    if (map[key]) {
      if (!duplicates.includes(key)) duplicates.push(key);
      return;
    }
    map[key] = index + 1;
  });

  return { map, duplicates };
}

function getHeaderMap_(sheet) {
  return getHeaderInfo_(sheet).map;
}

function assertHeaders_(sheetName, requiredHeaders) {
  const sheet = getSheet_(sheetName);
  const { map, duplicates } = getHeaderInfo_(sheet);
  const missing = requiredHeaders.filter(header => !map[header]);
  if (missing.length) {
    throw new Error(`${sheetName} missing columns: ${missing.join(', ')}`);
  }
  const duplicateRequired = duplicates.filter(header => requiredHeaders.includes(header));
  if (duplicateRequired.length) {
    throw new Error(`${sheetName} has duplicate required columns: ${duplicateRequired.join(', ')}`);
  }
  return { sheet, map };
}

function objectToRow_(sheet, headerMap, data) {
  const row = new Array(sheet.getLastColumn()).fill('');
  Object.keys(data).forEach(key => {
    const column = headerMap[key];
    if (column) row[column - 1] = data[key];
  });
  return row;
}

function appendObjectRow_(sheetName, data, requiredHeaders) {
  const { sheet, map } = assertHeaders_(sheetName, requiredHeaders || []);
  const row = objectToRow_(sheet, map, data);
  sheet.getRange(sheet.getLastRow() + 1, 1, 1, row.length).setValues([row]);
}

function appendObjectRows_(sheetName, dataRows, requiredHeaders) {
  if (!dataRows.length) return;
  const { sheet, map } = assertHeaders_(sheetName, requiredHeaders || []);
  const rows = dataRows.map(data => objectToRow_(sheet, map, data));
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, sheet.getLastColumn()).setValues(rows);
}

function findRowByValue_(sheet, column, value) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;

  const finder = sheet
    .getRange(2, column, lastRow - 1, 1)
    .createTextFinder(String(value))
    .matchEntireCell(true)
    .findNext();

  return finder ? finder.getRow() : 0;
}

function updateObjectRow_(sheet, rowNumber, headerMap, data) {
  Object.keys(data).forEach(key => {
    const column = headerMap[key];
    if (!column) return;
    sheet.getRange(rowNumber, column).setValue(data[key]);
  });
}

function getHealth_() {
  const checks = {};
  Object.keys(ZIPDAM_SCHEMA).forEach(sheetName => {
    try {
      const sheet = getSheet_(sheetName);
      const { map, duplicates } = getHeaderInfo_(sheet);
      const missing = ZIPDAM_SCHEMA[sheetName].filter(header => !map[header]);
      const duplicateRequired = duplicates.filter(header => ZIPDAM_SCHEMA[sheetName].includes(header));
      checks[sheetName] = {
        ok: missing.length === 0 && duplicateRequired.length === 0,
        missing,
        duplicateRequired,
        warnings: duplicates
          .filter(header => !duplicateRequired.includes(header))
          .map(header => `Duplicate non-required header: ${header}`),
        headers: Object.keys(map)
      };
    } catch (err) {
      checks[sheetName] = { ok: false, error: errorMessage_(err) };
    }
  });

  return {
    ok: Object.values(checks).every(check => check.ok),
    customerKey: 'LINE userId',
    checks
  };
}

/* =========================
 * CATALOG
 * ========================= */

function getCatalog_() {
  const { sheet, map } = assertHeaders_('Product', ['SKU', 'Brand', 'Size', 'Name', 'price']);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const rows = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
  return rows
    .map(row => {
      const value = header => map[header] ? row[map[header] - 1] : '';
      const active = map.active ? value('active') : true;
      if (active === false || text_(active).toLowerCase() === 'false') return null;

      const regularPrice = toNumber_(value('price'));
      const promoPrice = toNumber_(value('promo_price'));

      return {
        SKU: text_(value('SKU')),
        Brand: text_(value('Brand')),
        Feature: [],
        Size: text_(value('Size')),
        Name: text_(value('Name')),
        mm: value('mm'),
        pack: value('pack'),
        price: regularPrice,
        promo_price: promoPrice > 0 ? promoPrice : null,
        final_price: promoPrice > 0 ? promoPrice : regularPrice,
        image_key: text_(value('image_key'))
      };
    })
    .filter(product => product && product.Brand && product.Name);
}

function buildProductIndex_() {
  const { sheet, map } = assertHeaders_('Product', ['SKU', 'Brand', 'Size', 'Name', 'price']);
  const lastRow = sheet.getLastRow();
  const bySku = new Map();
  const byKey = new Map();

  if (lastRow < 2) return { bySku, byKey };

  const rows = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();

  rows.forEach(row => {
    const value = header => map[header] ? row[map[header] - 1] : '';
    const active = map.active ? value('active') : true;
    if (active === false || text_(active).toLowerCase() === 'false') return;

    const regularPrice = toNumber_(value('price'));
    const promoPrice = toNumber_(value('promo_price'));
    const product = {
      SKU: text_(value('SKU')),
      Brand: text_(value('Brand')),
      Size: text_(value('Size')),
      Name: text_(value('Name')),
      pack: value('pack'),
      finalPrice: promoPrice > 0 ? promoPrice : regularPrice,
      unitCost: toNumber_(value('Cost'))
    };

    if (!product.Brand || !product.Name) return;
    if (product.SKU) bySku.set(product.SKU, product);
    byKey.set(productKey_(product.Brand, product.Size, product.Name), product);
  });

  return { bySku, byKey };
}

function productKey_(brand, size, name) {
  return [brand, size, name].map(value => text_(value).toLowerCase()).join('||');
}

function resolveProduct_(item, index) {
  const sku = text_(item.SKU || item.id);
  const brand = text_(item.Brand || item.brand);
  const size = text_(item.Size || item.size);
  const name = text_(item.Name || item.name);

  let product = sku ? index.bySku.get(sku) : null;
  if (!product) product = index.byKey.get(productKey_(brand, size, name));

  if (!product && brand && name) {
    for (const candidate of index.bySku.values()) {
      if (
        candidate.Brand.toLowerCase() === brand.toLowerCase() &&
        candidate.Name.toLowerCase() === name.toLowerCase()
      ) {
        product = candidate;
        break;
      }
    }
  }

  assert_(product, `Product not found: ${sku || brand} / ${size} / ${name}`);
  return product;
}

function getShippingFee_(itemsTotal) {
  const config = getConfig_();
  if (itemsTotal <= 0) return 0;
  return itemsTotal < config.SHIPPING_THRESHOLD
    ? config.LOW_ORDER_SHIPPING
    : config.FIXED_SHIPPING;
}

/* =========================
 * ORDERS
 * ========================= */

function handleOrder_(body) {
  const identity = resolveIdentity_(body, { allowGuest: true });
  return createOrder_(body, identity, {
    createdByLineUserId: identity.lineUserId,
    orderMode: 'SELF',
    adminNotificationLineUserId: getConfig_().ADMIN_LINE_USER_ID
  });
}

function createOrder_(body, identity, options) {
  const settings = Object.assign({
    createdByLineUserId: identity.lineUserId,
    orderMode: 'SELF',
    adminNotificationLineUserId: ''
  }, options || {});
  const cart = Array.isArray(body.cart) ? body.cart : [];
  assert_(cart.length > 0, 'Cart is empty');

  const profile = identity.isGuest
    ? emptyProfile_()
    : identity.isManual
      ? getManualCustomerProfile_(identity.customerId)
      : getCustomerProfile_(identity.lineUserId);

  const store = text_(body.store || body.storeName) || profile.store;
  const area = text_(body.area || body.soi) || profile.area;
  const address = text_(body.address || body.defaultAddress) || profile.defaultAddress;
  const phone = normalisePhone_(body.phone) || profile.phone;

  if (identity.isManual) {
    updateManualCustomer_(identity.customerId, {
      displayName: identity.displayName,
      store,
      area,
      phone,
      defaultAddress: address
    });
  } else if (!identity.isGuest) {
    upsertCustomer_({
      lineUserId: identity.lineUserId,
      displayName: identity.displayName,
      store,
      area,
      phone,
      defaultAddress: address
    });
  }

  const productIndex = buildProductIndex_();
  const items = cart.map(item => {
    const quantity = Math.floor(toNumber_(item.qty || item.quantity));
    assert_(quantity > 0, 'qty must be > 0');

    const product = resolveProduct_(item, productIndex);
    // Admin orders (shops/hotels ordering by chat) may carry a negotiated price.
    const overridePrice = settings.orderMode === 'ADMIN' ? toNumber_(item.unitPrice) : 0;
    const unitPrice = overridePrice > 0 ? overridePrice : product.finalPrice;
    assert_(unitPrice > 0, `Product price is unavailable: ${product.SKU || product.Name}`);
    const lineTotal = Math.round(unitPrice * quantity);
    const totalCost = Math.round(product.unitCost * quantity * 100) / 100;
    const profit = Math.round((lineTotal - totalCost) * 100) / 100;

    return {
      SKU: product.SKU,
      Brand: product.Brand,
      Size: product.Size,
      Name: product.Name,
      pack: product.pack,
      qty: quantity,
      unitPrice,
      lineTotal,
      Cost: totalCost,
      Profit: profit
    };
  });

  const itemsTotal = Math.round(items.reduce((sum, item) => sum + item.lineTotal, 0));
  const shippingFee = getShippingFee_(itemsTotal);
  const grandTotal = itemsTotal + shippingFee;
  const orderId = getNextOrderId_();
  const createdAt = nowIso_();
  const orderMode = settings.orderMode === 'ADMIN' ? 'ADMIN' : 'SELF';

  appendOrder_({
    OrderID: orderId,
    CreatedAt: createdAt,
    lineUserId: identity.lineUserId,
    displayName: identity.displayName,
    customerId: identity.customerId,
    store,
    itemsTotal,
    shippingFee,
    grandTotal,
    status: 'CONFIRMED',
    address,
    phone,
    note: text_(body.note),
    createdByLineUserId: settings.createdByLineUserId,
    orderMode,
    loyaltyStatus: identity.isGuest || identity.isManual ? 'EXCLUDED' : 'PENDING',
    pointsEarned: '',
    rewardApplied: ''
  });

  appendOrderItems_(orderId, items);

  const loyalty = identity.isGuest || identity.isManual
    ? { eligible: false, reason: 'Customer is not linked to LINE' }
    : safeApplyLoyaltyAfterOrder_(
        identity.lineUserId,
        orderId,
        settings.createdByLineUserId
      );

  const config = getConfig_();
  const linePush = safePushOrderConfirmation_(
    config.LINE_MESSAGING_TOKEN,
    identity.lineUserId,
    orderId,
    items,
    itemsTotal,
    shippingFee,
    grandTotal,
    identity.displayName,
    address,
    phone,
    loyalty,
    // An admin ordering for themselves gets no separate adminPush, so they
    // receive the owner card here instead of the customer card.
    isAdminLineUserId_(identity.lineUserId)
      ? { audience: 'owner', store }
      : { audience: 'customer', store, paymentQrUrl: config.PAYMENT_QR_URL }
  );

  const adminNotificationLineUserId = text_(settings.adminNotificationLineUserId);
  const adminPush =
    isRealLineUserId_(adminNotificationLineUserId) &&
    adminNotificationLineUserId !== identity.lineUserId
    ? safePushOrderConfirmation_(
        config.LINE_MESSAGING_TOKEN,
        adminNotificationLineUserId,
        orderId,
        items,
        itemsTotal,
        shippingFee,
        grandTotal,
        identity.displayName,
        address,
        phone,
        loyalty,
        { audience: 'owner', store }
      )
    : { attempted: false, ok: false };

  const n8nPush = sendN8NWebhook_(config.N8N_WEBHOOK_URL, {
    orderId,
    createdAt,
    lineUserId: identity.lineUserId,
    customerId: identity.customerId,
    displayName: identity.displayName,
    store,
    area,
    address,
    phone,
    itemsTotal,
    shippingFee,
    grandTotal,
    orderMode,
    createdByLineUserId: settings.createdByLineUserId,
    cart: items,
    loyalty,
    tokenVerified: identity.tokenVerified,
    tokenError: identity.tokenError
  });

  return {
    ok: true,
    orderId,
    lineUserId: identity.lineUserId,
    customerId: identity.customerId,
    displayName: identity.displayName,
    store,
    area,
    address,
    phone,
    itemsTotal,
    shippingFee,
    grandTotal,
    orderMode,
    createdByLineUserId: settings.createdByLineUserId,
    tokenVerified: identity.tokenVerified,
    tokenError: identity.tokenError,
    loyalty,
    linePush,
    adminPush,
    n8nPush
  };
}

/* =========================
 * ADMIN CUSTOMER ORDERS
 * ========================= */

function handleAdminStatus_(body) {
  const identity = resolveVerifiedActor_(body);
  return {
    ok: true,
    isAdmin: isAdminLineUserId_(identity.lineUserId)
  };
}

function handleAdminCustomersSearch_(body) {
  requireAdmin_(body);
  const query = text_(body.query).toLowerCase().slice(0, 100);
  const limit = Math.max(1, Math.min(30, Math.floor(toNumber_(body.limit) || 20)));
  const { sheet, map } = assertHeaders_('Customer', ['lineUserId', 'customerId']);
  if (sheet.getLastRow() < 2) return { ok: true, customers: [] };

  const rows = sheet
    .getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn())
    .getValues();
  const customers = [];

  for (let index = rows.length - 1; index >= 0 && customers.length < limit; index -= 1) {
    const row = rows[index];
    const value = header => map[header] ? row[map[header] - 1] : '';
    const storedLineUserId = text_(value('lineUserId'));
    const customerId = text_(value('customerId')) || storedLineUserId;
    const isLinked = isRealLineUserId_(storedLineUserId);
    const isManual = isManualCustomerId_(customerId);
    if (!isLinked && !isManual) continue;

    const customer = {
      lineUserId: isLinked ? storedLineUserId : '',
      customerId: isLinked ? storedLineUserId : customerId,
      displayName: text_(value('displayName') || value('name')) || (isLinked ? 'LINE customer' : 'Manual customer'),
      store: text_(value('store')),
      area: text_(value('area')),
      phone: normalisePhone_(value('phone')),
      defaultAddress: text_(value('defaultAddress')),
      type: text_(value('type')) || (isLinked ? 'LINE' : 'MANUAL'),
      status: text_(value('status')) || 'ACTIVE'
    };
    const haystack = [
      customer.lineUserId,
      customer.customerId,
      customer.displayName,
      customer.store,
      customer.area,
      customer.phone
    ].join(' ').toLowerCase();

    if (!query || haystack.includes(query)) customers.push(customer);
  }

  return { ok: true, customers };
}

// ชื่อร้านแบบตัดคำว่า "ร้าน" ช่องว่าง และเครื่องหมาย เพื่อเทียบกับคอลัมน์ Aliases (regex) ของแท็บ Store
function normaliseStoreText_(value) {
  return text_(value).toLowerCase().replace(/ร้าน/g, '').replace(/[\s\-_.,'"()]+/g, '');
}

function readStores_() {
  const { sheet, map } = assertHeaders_('Store', ['StoreID', 'Name']);
  if (sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues()
    .map(row => {
      const value = header => map[header] ? row[map[header] - 1] : '';
      let alias = null;
      try { alias = text_(value('Aliases (regex)')) ? new RegExp(text_(value('Aliases (regex)')), 'i') : null; } catch (_) {}
      return { storeId: text_(value('StoreID')), name: text_(value('Name')), zone: text_(value('Zone')), type: text_(value('Type')), hidden: !!text_(value('ซ่อนในแอป')), alias };
    })
    .filter(store => store.storeId && store.name);
}

function matchStoreId_(stores, storeText) {
  const norm = normaliseStoreText_(storeText);
  if (!norm) return '';
  const exact = stores.find(store => normaliseStoreText_(store.name) === norm);
  if (exact) return exact.storeId;
  const byAlias = stores.find(store => store.alias && store.alias.test(norm));
  return byAlias ? byAlias.storeId : '';
}

function handleAdminDirectory_(body) {
  requireAdmin_(body);
  const stores = readStores_();
  const { sheet, map } = assertHeaders_('Customer', ['lineUserId', 'customerId']);
  const rows = sheet.getLastRow() < 2 ? [] :
    sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  const customers = [];
  rows.forEach(row => {
    const value = header => map[header] ? row[map[header] - 1] : '';
    const storedLineUserId = text_(value('lineUserId'));
    const customerId = text_(value('customerId')) || storedLineUserId;
    const isLinked = isRealLineUserId_(storedLineUserId);
    if (!isLinked && !isManualCustomerId_(customerId)) return;
    if (text_(value('status')).toUpperCase() === 'INACTIVE') return;
    const store = text_(value('store'));
    customers.push({
      lineUserId: isLinked ? storedLineUserId : '',
      customerId: isLinked ? storedLineUserId : customerId,
      displayName: text_(value('displayName') || value('name')) || (isLinked ? 'LINE customer' : 'Manual customer'),
      store,
      storeId: text_(value('storeId')) || matchStoreId_(stores, store),
      area: text_(value('area')),
      phone: normalisePhone_(value('phone')),
      defaultAddress: text_(value('defaultAddress')),
      type: text_(value('type')) || (isLinked ? 'LINE' : 'MANUAL'),
      status: text_(value('status')) || 'ACTIVE',
      lastSeenAt: text_(value('lastSeenAt'))
    });
  });
  return {
    ok: true,
    stores: stores.map(({ storeId, name, zone, type, hidden }) => ({ storeId, name, zone, type, hidden })),
    customers
  };
}

function handleAdminCustomerCreate_(body) {
  requireAdmin_(body);

  const displayName = text_(body.customerDisplayName || body.customerName);
  const store = text_(body.store || body.storeName);
  const area = text_(body.area || body.soi);
  const phone = normalisePhone_(body.phone);
  const defaultAddress = text_(body.address || body.defaultAddress);
  const storeId = text_(body.storeId);

  assert_(displayName, 'Customer name is required');
  assert_(store, 'Store is required');
  // Area and phone are optional: shops picked from the Store tab (hotels, pharmacies)
  // may have no zone, and the app marks phone as optional there. The app still
  // asks for both when the admin adds a customer from scratch.

  const customerId = getNextManualCustomerId_();
  const now = nowIso_();
  appendObjectRow_('Customer', {
    lineUserId: '',
    customerId,
    name: displayName,
    displayName,
    type: 'MANUAL',
    store,
    storeId,
    area,
    phone,
    defaultAddress,
    createdAt: now,
    lastSeenAt: now,
    note: '',
    status: 'ACTIVE',
    linkedAt: '',
    loyaltyNote: 'EXCLUDED_UNTIL_LINE_LINKED'
  }, ZIPDAM_SCHEMA.Customer);

  return {
    ok: true,
    customer: {
      lineUserId: '',
      customerId,
      displayName,
      store,
      storeId,
      area,
      phone,
      defaultAddress,
      type: 'MANUAL',
      status: 'ACTIVE'
    }
  };
}

function handleAdminOrder_(body) {
  const adminIdentity = requireAdmin_(body);
  const selectedCustomerId = text_(body.selectedCustomerId);
  assert_(
    isRealLineUserId_(selectedCustomerId) || isManualCustomerId_(selectedCustomerId),
    'Select a valid customer'
  );

  const customerProfile = getAdminCustomerProfile_(selectedCustomerId);
  assert_(customerProfile.customerId === selectedCustomerId, 'Customer not found');
  const isManual = isManualCustomerId_(selectedCustomerId);

  const customerIdentity = {
    lineUserId: isManual ? '' : selectedCustomerId,
    customerId: selectedCustomerId,
    displayName: customerProfile.displayName || (isManual ? 'Manual customer' : 'LINE customer'),
    tokenVerified: true,
    tokenError: '',
    isGuest: false,
    isManual
  };

  return createOrder_(Object.assign({}, body, {
    lineUserId: customerIdentity.lineUserId,
    displayName: customerIdentity.displayName,
    store: text_(body.store) || customerProfile.store,
    area: text_(body.area || body.soi) || customerProfile.area,
    phone: normalisePhone_(body.phone) || customerProfile.phone,
    address: text_(body.address || body.defaultAddress) || customerProfile.defaultAddress
  }), customerIdentity, {
    createdByLineUserId: adminIdentity.lineUserId,
    orderMode: 'ADMIN',
    adminNotificationLineUserId: adminIdentity.lineUserId
  });
}

/**
 * Last unit price each SKU was sold at to this customer or shop, so the admin
 * cart can prefill negotiated prices. Rows are appended in time order, so the
 * last matching OrderItems row per SKU wins.
 */
function handleAdminStorePrices_(body) {
  requireAdmin_(body);
  const customerId = text_(body.selectedCustomerId);
  const storeNorm = normaliseStoreText_(body.store);
  if (!customerId && !storeNorm) return { ok: true, prices: {} };

  const orders = assertHeaders_('Orders', ['OrderID', 'customerId', 'store', 'status']);
  const orderRows = orders.sheet.getLastRow() < 2 ? [] :
    orders.sheet.getRange(2, 1, orders.sheet.getLastRow() - 1, orders.sheet.getLastColumn()).getValues();
  const orderIds = {};
  orderRows.forEach(row => {
    const value = header => row[orders.map[header] - 1];
    if (isCancelledStatus_(value('status'))) return;
    const sameCustomer = customerId && text_(value('customerId')) === customerId;
    const sameStore = storeNorm && normaliseStoreText_(value('store')) === storeNorm;
    if (sameCustomer || sameStore) orderIds[text_(value('OrderID'))] = true;
  });

  const prices = {};
  if (!Object.keys(orderIds).length) return { ok: true, prices };
  const items = assertHeaders_('OrderItems', ['OrderID', 'SKU', 'unitPrice']);
  const itemRows = items.sheet.getLastRow() < 2 ? [] :
    items.sheet.getRange(2, 1, items.sheet.getLastRow() - 1, items.sheet.getLastColumn()).getValues();
  itemRows.forEach(row => {
    const orderId = text_(row[items.map.OrderID - 1]);
    if (!orderIds[orderId]) return;
    const sku = text_(row[items.map.SKU - 1]);
    const unitPrice = toNumber_(row[items.map.unitPrice - 1]);
    if (sku && unitPrice > 0) prices[sku] = { unitPrice, orderId };
  });
  return { ok: true, prices };
}

function appendOrder_(order) {
  appendObjectRow_('Orders', order, ZIPDAM_SCHEMA.Orders);
}

function appendOrderItems_(orderId, items) {
  const rows = items.map(item => ({
    OrderID: orderId,
    SKU: item.SKU,
    Brand: item.Brand,
    Size: item.Size,
    Name: item.Name,
    qty: item.qty,
    unitPrice: item.unitPrice,
    lineTotal: item.lineTotal,
    Profit: item.Profit,
    Cost: item.Cost
  }));

  appendObjectRows_('OrderItems', rows, ZIPDAM_SCHEMA.OrderItems);
}

function getNextOrderId_() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const props = PropertiesService.getScriptProperties();
    let last = toNumber_(props.getProperty('LAST_ORDER_NO'));
    if (last <= 0) last = scanMaxOrderNo_();

    const next = last + 1;
    props.setProperty('LAST_ORDER_NO', String(next));
    return 'OD' + String(next).padStart(4, '0');
  } finally {
    lock.releaseLock();
  }
}

function scanMaxOrderNo_() {
  const { sheet, map } = assertHeaders_('Orders', ['OrderID']);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;

  const values = sheet.getRange(2, map.OrderID, lastRow - 1, 1).getDisplayValues().flat();
  return values.reduce((max, value) => {
    const match = text_(value).match(/^OD0*(\d+)$/i);
    return match ? Math.max(max, Number(match[1])) : max;
  }, 0);
}

/* =========================
 * CUSTOMER
 * ========================= */

function getNextManualCustomerId_() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const props = PropertiesService.getScriptProperties();
    let last = toNumber_(props.getProperty('LAST_MANUAL_CUSTOMER_NO'));
    last = Math.max(last, scanMaxManualCustomerNo_());

    const next = last + 1;
    props.setProperty('LAST_MANUAL_CUSTOMER_NO', String(next));
    return 'MANUAL-' + String(next).padStart(4, '0');
  } finally {
    lock.releaseLock();
  }
}

function scanMaxManualCustomerNo_() {
  const { sheet, map } = assertHeaders_('Customer', ['customerId']);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;

  const values = sheet
    .getRange(2, map.customerId, lastRow - 1, 1)
    .getDisplayValues()
    .flat();
  return values.reduce((max, value) => {
    const match = text_(value).match(/^MANUAL-0*(\d+)$/i);
    return match ? Math.max(max, Number(match[1])) : max;
  }, 0);
}

function upsertCustomer_(profile) {
  assert_(isRealLineUserId_(profile.lineUserId), 'Invalid LINE user ID');

  const { sheet, map } = assertHeaders_('Customer', ['lineUserId', 'customerId']);
  const rowNumber = findRowByValue_(sheet, map.lineUserId, profile.lineUserId);
  const now = nowIso_();

  const data = {
    lineUserId: profile.lineUserId,
    customerId: profile.lineUserId,
    name: profile.displayName,
    displayName: profile.displayName,
    lastSeenAt: now,
    status: 'ACTIVE'
  };

  if (rowNumber) {
    const contactUpdates = {
      store: text_(profile.store),
      area: text_(profile.area),
      phone: normalisePhone_(profile.phone),
      defaultAddress: text_(profile.defaultAddress)
    };
    Object.keys(contactUpdates).forEach(key => {
      if (contactUpdates[key]) data[key] = contactUpdates[key];
    });
    updateObjectRow_(sheet, rowNumber, map, data);
    return rowNumber;
  }

  data.store = text_(profile.store);
  data.area = text_(profile.area);
  data.phone = normalisePhone_(profile.phone);
  data.defaultAddress = text_(profile.defaultAddress);
  data.createdAt = now;
  data.linkedAt = now;
  const row = objectToRow_(sheet, map, data);
  sheet.getRange(sheet.getLastRow() + 1, 1, 1, row.length).setValues([row]);
  return sheet.getLastRow();
}

function getCustomerProfile_(lineUserId) {
  if (!isRealLineUserId_(lineUserId)) return emptyProfile_();

  const { sheet, map } = assertHeaders_('Customer', ['lineUserId']);
  const rowNumber = findRowByValue_(sheet, map.lineUserId, lineUserId);
  if (!rowNumber) return emptyProfile_();

  const row = sheet.getRange(rowNumber, 1, 1, sheet.getLastColumn()).getValues()[0];
  const value = header => map[header] ? row[map[header] - 1] : '';

  return {
    lineUserId,
    customerId: text_(value('customerId')) || lineUserId,
    displayName: text_(value('displayName') || value('name')),
    store: text_(value('store')),
    area: text_(value('area')),
    phone: normalisePhone_(value('phone')),
    defaultAddress: text_(value('defaultAddress')),
    address: text_(value('defaultAddress'))
  };
}

function getManualCustomerProfile_(customerId) {
  if (!isManualCustomerId_(customerId)) return emptyProfile_();

  const { sheet, map } = assertHeaders_('Customer', ['lineUserId', 'customerId']);
  const rowNumber = findRowByValue_(sheet, map.customerId, customerId);
  if (!rowNumber) return emptyProfile_();

  const row = sheet.getRange(rowNumber, 1, 1, sheet.getLastColumn()).getValues()[0];
  const value = header => map[header] ? row[map[header] - 1] : '';
  if (isRealLineUserId_(value('lineUserId'))) return emptyProfile_();

  return {
    lineUserId: '',
    customerId,
    displayName: text_(value('displayName') || value('name')),
    store: text_(value('store')),
    area: text_(value('area')),
    phone: normalisePhone_(value('phone')),
    defaultAddress: text_(value('defaultAddress')),
    address: text_(value('defaultAddress')),
    type: text_(value('type')) || 'MANUAL',
    status: text_(value('status')) || 'ACTIVE'
  };
}

function getAdminCustomerProfile_(customerId) {
  return isRealLineUserId_(customerId)
    ? getCustomerProfile_(customerId)
    : getManualCustomerProfile_(customerId);
}

function updateManualCustomer_(customerId, profile) {
  assert_(isManualCustomerId_(customerId), 'Invalid manual customer ID');

  const { sheet, map } = assertHeaders_('Customer', ['lineUserId', 'customerId']);
  const rowNumber = findRowByValue_(sheet, map.customerId, customerId);
  assert_(rowNumber, 'Customer not found');

  const storedLineUserId = text_(sheet.getRange(rowNumber, map.lineUserId).getValue());
  assert_(!isRealLineUserId_(storedLineUserId), 'Customer is already linked to LINE');

  const data = {
    customerId,
    type: 'MANUAL',
    lastSeenAt: nowIso_(),
    status: 'ACTIVE',
    loyaltyNote: 'EXCLUDED_UNTIL_LINE_LINKED'
  };
  const contactUpdates = {
    name: text_(profile.displayName),
    displayName: text_(profile.displayName),
    store: text_(profile.store),
    area: text_(profile.area),
    phone: normalisePhone_(profile.phone),
    defaultAddress: text_(profile.defaultAddress)
  };
  Object.keys(contactUpdates).forEach(key => {
    if (contactUpdates[key]) data[key] = contactUpdates[key];
  });
  updateObjectRow_(sheet, rowNumber, map, data);
  return rowNumber;
}

function emptyProfile_() {
  return {
    lineUserId: '',
    customerId: '',
    displayName: '',
    store: '',
    area: '',
    phone: '',
    defaultAddress: '',
    address: ''
  };
}

function normalisePhone_(value) {
  const raw = text_(value);
  if (!raw) return '';

  const digits = raw.replace(/\D/g, '');
  if (digits.length === 9 && !digits.startsWith('0')) return '0' + digits;
  return digits || raw;
}

function handleMe_(body) {
  const identity = resolveIdentity_(body, { requireLine: true });

  upsertCustomer_({
    lineUserId: identity.lineUserId,
    displayName: identity.displayName,
    store: '',
    area: '',
    phone: '',
    defaultAddress: ''
  });

  return {
    ok: true,
    lineUserId: identity.lineUserId,
    customerId: identity.lineUserId,
    displayName: identity.displayName,
    profile: getCustomerProfile_(identity.lineUserId)
  };
}

function handleCustomerProfileGet_(body) {
  const identity = resolveIdentity_(body, { requireLine: true });
  return {
    ok: true,
    lineUserId: identity.lineUserId,
    profile: getCustomerProfile_(identity.lineUserId)
  };
}

function handleCustomerProfileSet_(body) {
  const identity = resolveIdentity_(body, { requireLine: true });

  upsertCustomer_({
    lineUserId: identity.lineUserId,
    displayName: text_(body.displayName) || identity.displayName,
    store: text_(body.store || body.storeName),
    area: text_(body.area || body.soi),
    phone: normalisePhone_(body.phone),
    defaultAddress: text_(body.address || body.defaultAddress)
  });

  return {
    ok: true,
    lineUserId: identity.lineUserId,
    customerId: identity.lineUserId,
    profile: getCustomerProfile_(identity.lineUserId)
  };
}

function handleCustomerSummary_(body) {
  const identity = resolveIdentity_(body, { requireLine: true });
  const summary = calculateCustomerSummary_(identity.lineUserId);
  return { ok: true, summary };
}

function calculateCustomerSummary_(lineUserId) {
  const { sheet, map } = assertHeaders_('Orders', [
    'OrderID',
    'lineUserId',
    'itemsTotal',
    'shippingFee',
    'grandTotal',
    'status'
  ]);

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return {
      customerId: lineUserId,
      orderCount: 0,
      productTotal: 0,
      shippingTotal: 0,
      lifetimeSpend: 0,
      rewards: []
    };
  }

  const rows = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
  let orderCount = 0;
  let productTotal = 0;
  let shippingTotal = 0;
  let lifetimeSpend = 0;

  rows.forEach(row => {
    if (text_(row[map.lineUserId - 1]) !== lineUserId) return;

    const status = text_(row[map.status - 1]).toUpperCase();
    if (['CANCELLED', 'CANCELED', 'VOID'].includes(status)) return;

    orderCount += 1;
    productTotal += toNumber_(row[map.itemsTotal - 1]);
    shippingTotal += toNumber_(row[map.shippingFee - 1]);
    lifetimeSpend += toNumber_(row[map.grandTotal - 1]);
  });

  return {
    customerId: lineUserId,
    orderCount,
    productTotal,
    shippingTotal,
    lifetimeSpend,
    rewards: getEligibleRewards_(productTotal),
    loyalty: safeLoyaltyProgress_(lineUserId)
  };
}

/**
 * Same progress figures the order Flex card shows, but read-only: it never
 * grants a cycle, so the app can display progress at any time.
 */
function safeLoyaltyProgress_(lineUserId) {
  try {
    const reward = getActiveSpendReward_();
    if (!reward) return { eligible: false, reason: 'No active spend reward' };

    const totalSpend = calculateEligibleProductSpend_(lineUserId);
    const achievedCycles = Math.floor(totalSpend / reward.requiredSpend);
    const cycleSpend = totalSpend % reward.requiredSpend;

    return {
      eligible: true,
      rewardId: reward.rewardId,
      rewardName: reward.rewardName,
      rewardValue: reward.rewardValue,
      totalSpend,
      targetSpend: reward.requiredSpend,
      cycleSpend,
      remainingSpend: Math.max(0, reward.requiredSpend - cycleSpend),
      progressPercent: Math.min(
        100,
        Math.round((cycleSpend / reward.requiredSpend) * 100)
      ),
      achievedCycles,
      nextCycle: achievedCycles + 1
    };
  } catch (err) {
    return { eligible: false, error: errorMessage_(err) };
  }
}

function getEligibleRewards_(lifetimeSpend) {
  const sheet = openDb_().getSheetByName('Rewards');
  if (!sheet || sheet.getLastRow() < 2) return [];

  const map = getHeaderMap_(sheet);
  if (!map.RewardID || !map.RewardName) return [];

  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  const now = new Date();

  return rows
    .map(row => {
      const value = header => map[header] ? row[map[header] - 1] : '';
      const active = value('Active');
      const startDate = value('StartDate');
      const endDate = value('EndDate');
      const requiredSpend = toNumber_(value('RequiredSpend'));

      if (!(active === true || text_(active).toLowerCase() === 'true')) return null;
      if (startDate && new Date(startDate) > now) return null;
      if (endDate && new Date(endDate) < now) return null;
      if (requiredSpend > lifetimeSpend) return null;

      return {
        rewardId: text_(value('RewardID')),
        rewardName: text_(value('RewardName')),
        requiredSpend,
        rewardType: text_(value('RewardType')),
        rewardValue: value('RewardValue'),
        note: text_(value('Note'))
      };
    })
    .filter(Boolean);
}

function safeApplyLoyaltyAfterOrder_(lineUserId, orderId, createdByLineUserId) {
  if (!isRealLineUserId_(lineUserId)) {
    return { eligible: false, reason: 'Customer is not linked to LINE' };
  }

  try {
    const reward = getActiveSpendReward_();
    if (!reward) return { eligible: false, reason: 'No active spend reward' };

    const totalSpend = calculateEligibleProductSpend_(lineUserId);
    const achievedCycles = Math.floor(totalSpend / reward.requiredSpend);
    const earnedCycles = ensureLoyaltyRewardCycles_(
      lineUserId,
      orderId,
      createdByLineUserId,
      reward,
      achievedCycles,
      totalSpend
    );
    if (earnedCycles.length) {
      updateOrderRewardApplied_(
        orderId,
        earnedCycles
          .map(cycle => `${reward.rewardId}#${cycle}`)
          .join(',')
      );
    }

    const latestEarnedCycle = earnedCycles.length
      ? earnedCycles[earnedCycles.length - 1]
      : 0;
    const cycleSpend = latestEarnedCycle
      ? reward.requiredSpend
      : totalSpend % reward.requiredSpend;
    const remainingSpend = latestEarnedCycle
      ? 0
      : Math.max(0, reward.requiredSpend - cycleSpend);

    return {
      eligible: true,
      rewardId: reward.rewardId,
      rewardName: reward.rewardName,
      rewardValue: reward.rewardValue,
      totalSpend,
      targetSpend: reward.requiredSpend,
      cycleSpend,
      remainingSpend,
      progressPercent: Math.min(
        100,
        Math.round((cycleSpend / reward.requiredSpend) * 100)
      ),
      rewardEarned: earnedCycles.length > 0,
      earnedCycles,
      nextCycle: latestEarnedCycle || achievedCycles + 1
    };
  } catch (err) {
    return {
      eligible: false,
      error: errorMessage_(err)
    };
  }
}

function getActiveSpendReward_() {
  const { sheet, map } = assertHeaders_('Rewards', [
    'RewardID',
    'RewardName',
    'RequiredSpend',
    'RewardType',
    'RewardValue',
    'Active',
    'StartDate',
    'EndDate'
  ]);
  if (sheet.getLastRow() < 2) return null;

  const rows = sheet
    .getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn())
    .getValues();
  const now = new Date();
  const rewards = rows.map(row => {
    const value = header => map[header] ? row[map[header] - 1] : '';
    const active = value('Active');
    const startDate = value('StartDate');
    const endDate = value('EndDate');
    const requiredSpend = toNumber_(value('RequiredSpend'));

    if (!(active === true || text_(active).toLowerCase() === 'true')) return null;
    if (!text_(value('RewardID')) || requiredSpend <= 0) return null;
    if (startDate && new Date(startDate) > now) return null;
    if (endDate && new Date(endDate) < now) return null;

    return {
      rewardId: text_(value('RewardID')),
      rewardName: text_(value('RewardName')) || 'ของแถมยอดสะสม',
      requiredSpend,
      rewardType: text_(value('RewardType')) || 'GIFT',
      rewardValue: text_(value('RewardValue')) || 'ของแถม 1 รายการ'
    };
  }).filter(Boolean);

  rewards.sort((left, right) => left.requiredSpend - right.requiredSpend);
  return rewards[0] || null;
}

function calculateEligibleProductSpend_(lineUserId) {
  const { sheet, map } = assertHeaders_('Orders', [
    'lineUserId',
    'itemsTotal',
    'status'
  ]);
  if (sheet.getLastRow() < 2) return 0;

  const rows = sheet
    .getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn())
    .getValues();
  return Math.round(rows.reduce((total, row) => {
    if (text_(row[map.lineUserId - 1]) !== lineUserId) return total;
    const status = text_(row[map.status - 1]).toUpperCase();
    if (['CANCELLED', 'CANCELED', 'VOID'].includes(status)) return total;
    return total + toNumber_(row[map.itemsTotal - 1]);
  }, 0));
}

function ensureLoyaltyRewardCycles_(
  lineUserId,
  orderId,
  createdByLineUserId,
  reward,
  achievedCycles,
  totalSpend
) {
  if (achievedCycles <= 0) return [];

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const existingCycles = getExistingRewardCycles_(lineUserId, reward.rewardId);
    const earnedCycles = [];

    for (let cycle = 1; cycle <= achievedCycles; cycle += 1) {
      if (existingCycles.has(cycle)) continue;
      appendObjectRow_('LoyaltyLedger', {
        LedgerID: 'LG-' + Utilities.getUuid(),
        CreatedAt: nowIso_(),
        customerId: lineUserId,
        OrderID: orderId,
        Type: 'EARN',
        PurchaseAmount: Math.min(totalSpend, reward.requiredSpend * cycle),
        Points: '',
        CreatedByLineUserId: createdByLineUserId,
        Note: rewardCycleNote_(reward.rewardId, cycle),
        Status: 'ACTIVE'
      }, ZIPDAM_SCHEMA.LoyaltyLedger);
      earnedCycles.push(cycle);
    }

    return earnedCycles;
  } finally {
    lock.releaseLock();
  }
}

function getExistingRewardCycles_(lineUserId, rewardId) {
  const { sheet, map } = assertHeaders_('LoyaltyLedger', [
    'customerId',
    'Type',
    'Note',
    'Status'
  ]);
  if (sheet.getLastRow() < 2) return new Set();

  const rows = sheet
    .getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn())
    .getValues();
  const prefix = rewardCycleNote_(rewardId, '');
  const cycles = new Set();

  rows.forEach(row => {
    if (text_(row[map.customerId - 1]) !== lineUserId) return;
    if (text_(row[map.Type - 1]).toUpperCase() !== 'EARN') return;
    if (text_(row[map.Status - 1]).toUpperCase() !== 'ACTIVE') return;

    const note = text_(row[map.Note - 1]);
    if (!note.startsWith(prefix)) return;
    const cycle = Math.floor(toNumber_(note.slice(prefix.length)));
    if (cycle > 0) cycles.add(cycle);
  });

  return cycles;
}

function rewardCycleNote_(rewardId, cycle) {
  return `REWARD:${text_(rewardId)}:CYCLE:${cycle}`;
}

function updateOrderRewardApplied_(orderId, rewardApplied) {
  const { sheet, map } = assertHeaders_('Orders', ['OrderID', 'rewardApplied']);
  const rowNumber = findRowByValue_(sheet, map.OrderID, orderId);
  if (!rowNumber) return false;
  updateObjectRow_(sheet, rowNumber, map, { rewardApplied });
  return true;
}

/* =========================
 * FAVORITES
 * ========================= */

function handleFavoritesGet_(body) {
  const identity = resolveIdentity_(body, { requireLine: true });
  const { sheet, map } = assertHeaders_('Favorites', ['lineUserId', 'Brand', 'Name']);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { ok: true, favorites: [] };

  const rows = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
  const favorites = rows
    .filter(row => text_(row[map.lineUserId - 1]) === identity.lineUserId)
    .map(row => ({
      SKU: map.SKU ? text_(row[map.SKU - 1]) : '',
      Brand: text_(row[map.Brand - 1]),
      Size: map.Size ? text_(row[map.Size - 1]) : '',
      Name: text_(row[map.Name - 1])
    }));

  return { ok: true, favorites };
}

function handleFavoritesAdd_(body) {
  const identity = resolveIdentity_(body, { requireLine: true });
  const item = body.item || {};
  const brand = text_(item.Brand || item.brand);
  const size = text_(item.Size || item.size);
  const name = text_(item.Name || item.name);
  assert_(brand && name, 'Invalid favorite item');

  const { sheet, map } = assertHeaders_('Favorites', ['lineUserId', 'Brand', 'Name']);
  const lastRow = sheet.getLastRow();

  if (lastRow >= 2) {
    const rows = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
    for (let index = 0; index < rows.length; index += 1) {
      const row = rows[index];
      if (
        text_(row[map.lineUserId - 1]) === identity.lineUserId &&
        text_(row[map.Brand - 1]) === brand &&
        (!map.Size || text_(row[map.Size - 1]) === size) &&
        text_(row[map.Name - 1]) === name
      ) {
        if (map.updatedAt) sheet.getRange(index + 2, map.updatedAt).setValue(nowIso_());
        return { ok: true, duplicate: true };
      }
    }
  }

  const now = nowIso_();
  appendObjectRow_('Favorites', {
    lineUserId: identity.lineUserId,
    SKU: text_(item.SKU || item.id),
    Brand: brand,
    Size: size,
    Name: name,
    createdAt: now,
    updatedAt: now
  }, ZIPDAM_SCHEMA.Favorites);

  return { ok: true };
}

function handleFavoritesRemove_(body) {
  const identity = resolveIdentity_(body, { requireLine: true });
  const item = body.item || {};
  const brand = text_(item.Brand || item.brand);
  const size = text_(item.Size || item.size);
  const name = text_(item.Name || item.name);
  assert_(brand && name, 'Invalid favorite item');

  const { sheet, map } = assertHeaders_('Favorites', ['lineUserId', 'Brand', 'Name']);
  if (sheet.getLastRow() < 2) return { ok: true, removed: 0 };

  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  let removed = 0;

  for (let index = rows.length - 1; index >= 0; index -= 1) {
    const row = rows[index];
    if (
      text_(row[map.lineUserId - 1]) === identity.lineUserId &&
      text_(row[map.Brand - 1]) === brand &&
      (!map.Size || text_(row[map.Size - 1]) === size) &&
      text_(row[map.Name - 1]) === name
    ) {
      sheet.deleteRow(index + 2);
      removed += 1;
    }
  }

  return { ok: true, removed };
}

/* =========================
 * TEMPLATES
 * ========================= */

function handleTemplatesGet_(body) {
  const identity = resolveIdentity_(body, { requireLine: true });
  const { sheet, map } = assertHeaders_('Templates', ['templateId', 'lineUserId', 'templateName', 'itemsJson']);
  if (sheet.getLastRow() < 2) return { ok: true, templates: [] };

  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  const templates = rows
    .filter(row => text_(row[map.lineUserId - 1]) === identity.lineUserId)
    .map(row => {
      let items = [];
      try { items = JSON.parse(text_(row[map.itemsJson - 1]) || '[]'); } catch (_) {}

      return {
        templateId: text_(row[map.templateId - 1]),
        templateName: text_(row[map.templateName - 1]),
        items,
        lastUsedAt: map.lastUsedAt ? row[map.lastUsedAt - 1] : ''
      };
    });

  return { ok: true, templates };
}

function handleTemplatesAdd_(body) {
  const identity = resolveIdentity_(body, { requireLine: true });
  const templateName = text_(body.templateName);
  const items = Array.isArray(body.items) ? body.items : [];
  assert_(templateName, 'templateName required');
  assert_(items.length > 0, 'items required');

  const now = nowIso_();
  const templateId = generateSequentialId_('LAST_TEMPLATE_NO', 'TMP', 4);

  appendObjectRow_('Templates', {
    templateId,
    lineUserId: identity.lineUserId,
    templateName,
    itemsJson: JSON.stringify(items),
    createdAt: now,
    updatedAt: now,
    lastUsedAt: '',
    note: text_(body.note)
  }, ZIPDAM_SCHEMA.Templates);

  return { ok: true, templateId };
}

function handleTemplatesDelete_(body) {
  const identity = resolveIdentity_(body, { requireLine: true });
  const templateId = text_(body.templateId);
  assert_(templateId, 'templateId required');

  const { sheet, map } = assertHeaders_('Templates', ['templateId', 'lineUserId']);
  if (sheet.getLastRow() < 2) return { ok: true, removed: 0 };

  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  let removed = 0;

  for (let index = rows.length - 1; index >= 0; index -= 1) {
    const row = rows[index];
    if (
      text_(row[map.lineUserId - 1]) === identity.lineUserId &&
      text_(row[map.templateId - 1]) === templateId
    ) {
      sheet.deleteRow(index + 2);
      removed += 1;
    }
  }

  return { ok: true, removed };
}

function generateSequentialId_(propertyKey, prefix, width) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const props = PropertiesService.getScriptProperties();
    const next = toNumber_(props.getProperty(propertyKey)) + 1;
    props.setProperty(propertyKey, String(next));
    return prefix + String(next).padStart(width, '0');
  } finally {
    lock.releaseLock();
  }
}

/* =========================
 * FREQUENT ITEMS
 * ========================= */

function handleFrequentGet_(body) {
  const identity = resolveIdentity_(body, { requireLine: true });
  const limit = Math.max(1, Math.min(20, Math.floor(toNumber_(body.limit) || 6)));
  const empty = { ok: true, frequent: [], lastOrder: null };

  const { sheet: ordersSheet, map: ordersMap } = assertHeaders_('Orders', ['OrderID', 'lineUserId']);
  if (ordersSheet.getLastRow() < 2) return empty;

  const orderRows = ordersSheet
    .getRange(2, 1, ordersSheet.getLastRow() - 1, ordersSheet.getLastColumn())
    .getValues();

  const customerOrders = orderRows
    .filter(row => text_(row[ordersMap.lineUserId - 1]) === identity.lineUserId)
    .filter(row => !ordersMap.status || !isCancelledStatus_(row[ordersMap.status - 1]));
  const orderIds = new Set(
    customerOrders
      .map(row => text_(row[ordersMap.OrderID - 1]))
      .filter(Boolean)
  );

  if (!orderIds.size) return empty;

  const lastOrderRow = findLastOrderRow_(customerOrders, ordersMap);
  const lastOrderId = lastOrderRow ? text_(lastOrderRow[ordersMap.OrderID - 1]) : '';
  const lastOrderItems = [];

  const { sheet: itemsSheet, map: itemsMap } = assertHeaders_(
    'OrderItems',
    ['OrderID', 'Brand', 'Name', 'qty']
  );

  if (itemsSheet.getLastRow() < 2) return empty;

  const rows = itemsSheet
    .getRange(2, 1, itemsSheet.getLastRow() - 1, itemsSheet.getLastColumn())
    .getValues();

  const counter = new Map();

  rows.forEach(row => {
    const orderId = text_(row[itemsMap.OrderID - 1]);
    if (!orderIds.has(orderId)) return;

    // Size is Big/Small/Gel here but millimetres in the storefront, so the
    // SKU is what lets the app match these rows back to a product.
    const sku = itemsMap.SKU ? text_(row[itemsMap.SKU - 1]) : '';
    const brand = text_(row[itemsMap.Brand - 1]);
    const size = itemsMap.Size ? text_(row[itemsMap.Size - 1]) : '';
    const name = text_(row[itemsMap.Name - 1]);
    const quantity = toNumber_(row[itemsMap.qty - 1]);
    const key = productKey_(brand, size, name);

    const current = counter.get(key) || { SKU: sku, Brand: brand, Size: size, Name: name, count: 0 };
    if (!current.SKU && sku) current.SKU = sku;
    current.count += quantity;
    counter.set(key, current);

    if (orderId === lastOrderId && quantity > 0) {
      lastOrderItems.push({ SKU: sku, Brand: brand, Size: size, Name: name, qty: quantity });
    }
  });

  const frequent = Array.from(counter.values())
    .sort((a, b) => b.count - a.count)
    .slice(0, limit);

  const lastOrder = lastOrderItems.length
    ? {
      orderId: lastOrderId,
      createdAt: ordersMap.CreatedAt
        ? isoDate_(lastOrderRow[ordersMap.CreatedAt - 1])
        : '',
      items: lastOrderItems
    }
    : null;

  return { ok: true, frequent, lastOrder };
}

/**
 * The customer's newest order that was not cancelled. Rows are appended in
 * time order, so a later row wins whenever CreatedAt cannot be read.
 */
function findLastOrderRow_(rows, map) {
  let latest = null;
  let latestTime = -Infinity;

  rows.forEach(row => {
    if (map.status && isCancelledStatus_(row[map.status - 1])) return;
    const time = map.CreatedAt ? dateValue_(row[map.CreatedAt - 1]) : NaN;
    const comparable = Number.isFinite(time) ? time : latestTime;
    if (comparable >= latestTime) {
      latest = row;
      latestTime = comparable;
    }
  });

  return latest;
}

function isCancelledStatus_(value) {
  return ['CANCELLED', 'CANCELED', 'VOID'].includes(text_(value).toUpperCase());
}

function dateValue_(value) {
  if (Object.prototype.toString.call(value) === '[object Date]') return value.getTime();
  const text = text_(value);
  return text ? new Date(text).getTime() : NaN;
}

function isoDate_(value) {
  const time = dateValue_(value);
  return Number.isFinite(time) ? new Date(time).toISOString() : text_(value);
}

/* =========================
 * BEST SELLERS
 * ========================= */

const BEST_SELLER_DAYS = 30;
const BEST_SELLER_LIMIT = 5;
const BEST_SELLER_CACHE_KEY = 'bestSellers:v1';
const BEST_SELLER_CACHE_SECONDS = 6 * 60 * 60;

/**
 * SKUs that sold the most units over the last 30 days, best first. Only SKUs
 * leave the server, never quantities. Cached because the catalog is public and
 * would otherwise read the whole Orders and OrderItems sheets on every miss.
 */
function safeBestSellers_() {
  try {
    const cache = CacheService.getScriptCache();
    const cached = cache.get(BEST_SELLER_CACHE_KEY);
    if (cached) return JSON.parse(cached);

    const skus = calculateBestSellers_(new Date(), BEST_SELLER_DAYS, BEST_SELLER_LIMIT);
    cache.put(BEST_SELLER_CACHE_KEY, JSON.stringify(skus), BEST_SELLER_CACHE_SECONDS);
    return skus;
  } catch (err) {
    console.error('bestSellers failed: ' + errorMessage_(err));
    return [];
  }
}

function calculateBestSellers_(now, days, limit) {
  const since = now.getTime() - days * 24 * 60 * 60 * 1000;

  const { sheet: ordersSheet, map: ordersMap } = assertHeaders_('Orders', ['OrderID', 'CreatedAt']);
  if (ordersSheet.getLastRow() < 2) return [];

  const recentOrderIds = new Set();
  ordersSheet
    .getRange(2, 1, ordersSheet.getLastRow() - 1, ordersSheet.getLastColumn())
    .getValues()
    .forEach(row => {
      if (ordersMap.status && isCancelledStatus_(row[ordersMap.status - 1])) return;
      if (!(dateValue_(row[ordersMap.CreatedAt - 1]) >= since)) return;
      recentOrderIds.add(text_(row[ordersMap.OrderID - 1]));
    });

  if (!recentOrderIds.size) return [];

  const { sheet: itemsSheet, map: itemsMap } = assertHeaders_(
    'OrderItems',
    ['OrderID', 'Brand', 'Name', 'qty']
  );
  if (itemsSheet.getLastRow() < 2) return [];

  const index = buildProductIndex_();
  const units = new Map();

  itemsSheet
    .getRange(2, 1, itemsSheet.getLastRow() - 1, itemsSheet.getLastColumn())
    .getValues()
    .forEach(row => {
      if (!recentOrderIds.has(text_(row[itemsMap.OrderID - 1]))) return;
      const sku = findProductSku_({
        SKU: itemsMap.SKU ? row[itemsMap.SKU - 1] : '',
        Brand: row[itemsMap.Brand - 1],
        Size: itemsMap.Size ? row[itemsMap.Size - 1] : '',
        Name: row[itemsMap.Name - 1]
      }, index);
      if (!sku) return;
      units.set(sku, (units.get(sku) || 0) + toNumber_(row[itemsMap.qty - 1]));
    });

  return Array.from(units.entries())
    .filter(([, quantity]) => quantity > 0)
    .sort((a, b) => b[1] - a[1])
    .slice(0, limit)
    .map(([sku]) => sku);
}

/** Inactive or deleted products are not in the index and simply drop out. */
function findProductSku_(item, index) {
  try {
    return resolveProduct_(item, index).SKU || '';
  } catch (_) {
    return '';
  }
}

/* =========================
 * NOTIFICATIONS
 * ========================= */

function safePushOrderConfirmation_(
  token,
  lineUserId,
  orderId,
  items,
  itemsTotal,
  shippingFee,
  grandTotal,
  displayName,
  address,
  phone,
  loyalty,
  options
) {
  if (!token) return { attempted: false, ok: false, error: 'LINE_MESSAGING_TOKEN is not configured' };
  if (!isRealLineUserId_(lineUserId)) return { attempted: false, ok: false, error: 'Invalid LINE user ID' };

  const settings = Object.assign(
    { audience: 'customer', store: '', paymentQrUrl: '' },
    options || {}
  );

  try {
    const order = {
      orderId,
      items,
      itemsTotal,
      shippingFee,
      grandTotal,
      displayName,
      store: settings.store,
      address,
      phone,
      loyalty
    };

    const messages = settings.audience === 'owner'
      ? [buildOwnerOrderFlex_(order)]
      : buildCustomerOrderMessages_(order, settings.paymentQrUrl);

    const response = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + token },
      payload: JSON.stringify({
        to: lineUserId,
        messages
      }),
      muteHttpExceptions: true
    });

    const status = response.getResponseCode();
    return {
      attempted: true,
      ok: status >= 200 && status < 300,
      status,
      body: response.getContentText()
    };
  } catch (err) {
    return { attempted: true, ok: false, error: errorMessage_(err) };
  }
}

function buildCustomerOrderMessages_(order, paymentQrUrl) {
  const qrUrl = text_(paymentQrUrl);
  const messages = [buildOrderConfirmationFlex_(order, { showPayment: Boolean(qrUrl) })];
  if (qrUrl) {
    messages.push({
      type: 'image',
      originalContentUrl: qrUrl,
      previewImageUrl: qrUrl
    });
  }
  return messages;
}

// LINE rejects clipboard actions whose text is longer than this.
const CLIPBOARD_TEXT_LIMIT = 1000;

function buildOrderClipboardText_(order) {
  const full = buildOrderSummaryText_(order);
  if (full.length <= CLIPBOARD_TEXT_LIMIT) return full;
  const compact = buildOrderSummaryText_(order, { compact: true });
  if (compact.length <= CLIPBOARD_TEXT_LIMIT) return compact;
  return compact.slice(0, CLIPBOARD_TEXT_LIMIT - 1) + '…';
}

function buildOrderSummaryText_(order, options) {
  const compact = Boolean(options && options.compact);
  const items = Array.isArray(order.items) ? order.items : [];
  const itemTitle = item =>
    `${text_(item.Name)}${item.Size ? ' ' + text_(item.Size) : ''}${item.pack ? ` (${item.pack}ชิ้น)` : ''}`;
  const itemText = compact
    ? items.map((item, index) =>
        `${index + 1}) ${itemTitle(item)} × ${toNumber_(item.qty)} = ${formatTHB_(item.lineTotal)}`
      ).join('\n')
    : items.map((item, index) => [
        `${index + 1}) ${itemTitle(item)}`,
        `   จำนวน ${toNumber_(item.qty)} กล่อง`,
        `   ราคากล่องละ ${formatTHB_(item.unitPrice)}`,
        `   รวม ${formatTHB_(item.lineTotal)}`
      ].join('\n')).join('\n\n');

  return [
    '🧾 ยืนยันคำสั่งซื้อ ZIPDAM',
    `Order: ${text_(order.orderId)}`,
    `ลูกค้า: ${text_(order.displayName) || '-'}`,
    `ที่อยู่: ${text_(order.address) || '-'}`,
    `โทร: ${text_(order.phone) || '-'}`,
    '────────────',
    itemText,
    '────────────',
    `ค่าสินค้า: ${formatTHB_(order.itemsTotal)}`,
    `ค่าส่ง: ${formatTHB_(order.shippingFee)}`,
    `ยอดรวมสุทธิ: ${formatTHB_(order.grandTotal)}`,
    '🙏 ขอบคุณที่สั่งซื้อกับเรา'
  ].join('\n');
}

function buildOrderConfirmationFlex_(order, options) {
  const showPayment = Boolean(options && options.showPayment);
  const colors = {
    green: '#138A55',
    paleGreen: '#EAF7F0',
    deepGreen: '#0B6B40',
    text: '#111827',
    muted: '#6B7280',
    border: '#E5E7EB',
    track: '#E7EEE9',
    white: '#FFFFFF'
  };
  const visibleItems = order.items.slice(0, 7);
  const itemContents = visibleItems.map(item => ({
    type: 'box',
    layout: 'horizontal',
    margin: 'md',
    alignItems: 'center',
    contents: [
      {
        type: 'box',
        layout: 'vertical',
        flex: 4,
        contents: [
          {
            type: 'text',
            text: text_(item.Name) || 'สินค้า',
            size: 'sm',
            color: colors.text,
            wrap: true
          },
          {
            type: 'text',
            text: [
              text_(item.Size),
              `${toNumber_(item.qty)} กล่อง`
            ].filter(Boolean).join('  •  '),
            size: 'xs',
            color: colors.muted,
            margin: 'xs'
          }
        ]
      },
      {
        type: 'text',
        text: formatTHB_(item.lineTotal),
        size: 'sm',
        weight: 'bold',
        color: colors.text,
        align: 'end',
        flex: 2
      }
    ]
  }));

  if (order.items.length > visibleItems.length) {
    itemContents.push({
      type: 'text',
      text: `และอีก ${order.items.length - visibleItems.length} รายการ`,
      size: 'xs',
      color: colors.muted,
      margin: 'md',
      align: 'center'
    });
  }

  const bodyContents = [
    {
      type: 'box',
      layout: 'horizontal',
      contents: [
        {
          type: 'text',
          text: 'คำสั่งซื้อสำเร็จ',
          size: 'xl',
          weight: 'bold',
          color: colors.text,
          flex: 3
        },
        {
          type: 'text',
          text: text_(order.orderId),
          size: 'xs',
          color: colors.green,
          weight: 'bold',
          align: 'end',
          gravity: 'center',
          flex: 2
        }
      ]
    },
    {
      type: 'text',
      text: text_(order.displayName) || 'ลูกค้า ZIPDAM',
      size: 'sm',
      color: colors.muted,
      margin: 'sm',
      wrap: true
    },
    {
      type: 'separator',
      margin: 'xl',
      color: colors.border
    },
    {
      type: 'text',
      text: 'รายการสินค้า',
      size: 'xs',
      weight: 'bold',
      color: colors.green,
      margin: 'xl'
    }
  ].concat(itemContents, [
    {
      type: 'separator',
      margin: 'xl',
      color: colors.border
    },
    summaryFlexRow_('ยอดสินค้า', order.itemsTotal, colors, 'md', false),
    summaryFlexRow_('ค่าจัดส่ง', order.shippingFee, colors, 'sm', false),
    summaryFlexRow_('ยอดสุทธิ', order.grandTotal, colors, 'md', true)
  ]);

  if (showPayment) {
    bodyContents.push({
      type: 'box',
      layout: 'vertical',
      margin: 'lg',
      paddingAll: 'md',
      backgroundColor: colors.paleGreen,
      cornerRadius: 'lg',
      contents: [
        {
          type: 'text',
          text: `ชำระเงิน ${formatTHB_(order.grandTotal)} ผ่านพร้อมเพย์`,
          size: 'sm',
          weight: 'bold',
          color: colors.deepGreen,
          align: 'center',
          wrap: true
        },
        {
          type: 'text',
          text: 'สแกน QR ในข้อความถัดไป แล้วส่งสลิปในแชทนี้',
          size: 'xs',
          color: colors.muted,
          align: 'center',
          margin: 'xs',
          wrap: true
        }
      ]
    });
  }

  if (text_(order.address) || text_(order.phone)) {
    bodyContents.push(
      {
        type: 'separator',
        margin: 'xl',
        color: colors.border
      },
      {
        type: 'text',
        text: 'ข้อมูลจัดส่ง',
        size: 'xs',
        weight: 'bold',
        color: colors.green,
        margin: 'xl'
      }
    );
    if (text_(order.address)) {
      bodyContents.push({
        type: 'text',
        text: text_(order.address).slice(0, 180),
        size: 'xs',
        color: colors.muted,
        margin: 'sm',
        wrap: true
      });
    }
    if (text_(order.phone)) {
      bodyContents.push({
        type: 'text',
        text: `โทร ${text_(order.phone)}`,
        size: 'xs',
        color: colors.muted,
        margin: 'xs'
      });
    }
  }

  if (order.loyalty?.eligible) {
    bodyContents.push(...buildLoyaltyFlexContents_(order.loyalty, colors));
  }

  bodyContents.push({
    type: 'text',
    text: 'ขอบคุณที่ไว้วางใจ ZIPDAM',
    size: 'xs',
    color: colors.muted,
    align: 'center',
    margin: 'xl'
  });

  return {
    type: 'flex',
    altText: `ZIPDAM ${text_(order.orderId)} ยอดสุทธิ ${formatTHB_(order.grandTotal)}`,
    contents: {
      type: 'bubble',
      size: 'mega',
      styles: {
        header: {
          backgroundColor: colors.paleGreen
        },
        body: {
          backgroundColor: colors.white
        }
      },
      header: {
        type: 'box',
        layout: 'vertical',
        paddingAll: 'lg',
        contents: [
          {
            type: 'text',
            text: 'ZIPDAM',
            size: 'sm',
            weight: 'bold',
            color: colors.deepGreen,
            align: 'center'
          }
        ]
      },
      body: {
        type: 'box',
        layout: 'vertical',
        paddingAll: 'xl',
        contents: bodyContents
      }
    }
  };
}

function buildOwnerOrderFlex_(order) {
  const colors = {
    green: '#138A55',
    amber: '#FEF3C7',
    deepAmber: '#92400E',
    text: '#111827',
    muted: '#6B7280',
    border: '#E5E7EB',
    white: '#FFFFFF'
  };
  const items = Array.isArray(order.items) ? order.items : [];
  const visibleItems = items.slice(0, 15);
  const displayName = text_(order.displayName) || 'ลูกค้า';
  const store = text_(order.store);
  const phone = text_(order.phone);
  const address = text_(order.address);

  const bodyContents = [
    {
      type: 'text',
      text: displayName,
      size: 'lg',
      weight: 'bold',
      color: colors.text,
      wrap: true
    }
  ];
  if (store && store !== displayName) {
    bodyContents.push({ type: 'text', text: store, size: 'sm', color: colors.muted, wrap: true });
  }
  if (phone) {
    bodyContents.push({ type: 'text', text: `โทร ${phone}`, size: 'sm', color: colors.muted, margin: 'xs' });
  }
  if (address) {
    bodyContents.push({
      type: 'text',
      text: address.slice(0, 180),
      size: 'xs',
      color: colors.muted,
      margin: 'xs',
      wrap: true
    });
  }

  bodyContents.push({ type: 'separator', margin: 'lg', color: colors.border });
  visibleItems.forEach(item => {
    bodyContents.push({
      type: 'box',
      layout: 'horizontal',
      margin: 'md',
      contents: [
        {
          type: 'text',
          text: `${text_(item.Name) || 'สินค้า'}${item.Size ? ' ' + text_(item.Size) : ''} × ${toNumber_(item.qty)}`,
          size: 'sm',
          color: colors.text,
          wrap: true,
          flex: 4
        },
        {
          type: 'text',
          text: formatTHB_(item.lineTotal),
          size: 'sm',
          color: colors.text,
          align: 'end',
          flex: 2
        }
      ]
    });
  });
  if (items.length > visibleItems.length) {
    bodyContents.push({
      type: 'text',
      text: `และอีก ${items.length - visibleItems.length} รายการ`,
      size: 'xs',
      color: colors.muted,
      margin: 'md'
    });
  }

  bodyContents.push(
    { type: 'separator', margin: 'lg', color: colors.border },
    {
      type: 'text',
      text: `สินค้า ${formatTHB_(order.itemsTotal)} + ส่ง ${formatTHB_(order.shippingFee)}`,
      size: 'xs',
      color: colors.muted,
      margin: 'lg'
    },
    {
      type: 'box',
      layout: 'horizontal',
      margin: 'sm',
      contents: [
        { type: 'text', text: 'ยอดสุทธิ', size: 'md', weight: 'bold', color: colors.text, flex: 3 },
        {
          type: 'text',
          text: formatTHB_(order.grandTotal),
          size: 'lg',
          weight: 'bold',
          color: colors.green,
          align: 'end',
          flex: 2
        }
      ]
    }
  );

  if (order.loyalty?.eligible) {
    const loyalty = order.loyalty;
    bodyContents.push({
      type: 'text',
      text: loyalty.rewardEarned
        ? `ยอดสะสม ${formatTHB_(loyalty.totalSpend)} · ครบยอด ได้ของแถม`
        : `ยอดสะสม ${formatTHB_(loyalty.totalSpend)} · อีก ${formatTHB_(loyalty.remainingSpend)} ได้ของแถม`,
      size: 'xs',
      color: colors.muted,
      margin: 'md',
      wrap: true
    });
  }

  const footerContents = [
    {
      type: 'button',
      style: 'primary',
      color: colors.green,
      height: 'sm',
      action: {
        type: 'clipboard',
        label: 'คัดลอกข้อความ',
        clipboardText: buildOrderClipboardText_(order)
      }
    }
  ];
  const telDigits = phone.replace(/\D/g, '');
  if (telDigits) {
    footerContents.push({
      type: 'button',
      style: 'secondary',
      height: 'sm',
      action: { type: 'uri', label: 'โทรหาลูกค้า', uri: `tel:${telDigits}` }
    });
  }

  return {
    type: 'flex',
    altText: `ออเดอร์ใหม่ ${text_(order.orderId)} ${displayName} ${formatTHB_(order.grandTotal)}`.slice(0, 400),
    contents: {
      type: 'bubble',
      size: 'mega',
      styles: {
        header: { backgroundColor: colors.amber },
        body: { backgroundColor: colors.white },
        footer: { backgroundColor: colors.white }
      },
      header: {
        type: 'box',
        layout: 'vertical',
        paddingAll: 'lg',
        contents: [
          {
            type: 'text',
            text: `ออเดอร์ใหม่ · ${text_(order.orderId)}`,
            size: 'sm',
            weight: 'bold',
            color: colors.deepAmber,
            align: 'center'
          }
        ]
      },
      body: {
        type: 'box',
        layout: 'vertical',
        paddingAll: 'xl',
        contents: bodyContents
      },
      footer: {
        type: 'box',
        layout: 'vertical',
        spacing: 'sm',
        paddingAll: 'lg',
        contents: footerContents
      }
    }
  };
}

function summaryFlexRow_(label, amount, colors, margin, emphasize) {
  return {
    type: 'box',
    layout: 'horizontal',
    margin,
    contents: [
      {
        type: 'text',
        text: label,
        size: emphasize ? 'md' : 'sm',
        weight: emphasize ? 'bold' : 'regular',
        color: emphasize ? colors.text : colors.muted,
        flex: 3
      },
      {
        type: 'text',
        text: formatTHB_(amount),
        size: emphasize ? 'lg' : 'sm',
        weight: 'bold',
        color: emphasize ? colors.green : colors.text,
        align: 'end',
        flex: 2
      }
    ]
  };
}

function buildLoyaltyFlexContents_(loyalty, colors) {
  const progressPercent = Math.max(
    1,
    Math.min(100, Math.round(toNumber_(loyalty.progressPercent)))
  );
  const rewardText = loyalty.rewardEarned
    ? `ครบยอดแล้ว รับ ${text_(loyalty.rewardValue) || 'ของแถม 1 รายการ'}`
    : `อีก ${formatTHB_(loyalty.remainingSpend)} รับ ${text_(loyalty.rewardValue) || 'ของแถม 1 รายการ'}`;

  return [
    {
      type: 'separator',
      margin: 'xl',
      color: colors.border
    },
    {
      type: 'text',
      text: 'ยอดสั่งซื้อสะสม',
      size: 'sm',
      weight: 'bold',
      color: colors.green,
      margin: 'xl'
    },
    {
      type: 'text',
      text: formatTHB_(loyalty.totalSpend),
      size: 'xxl',
      weight: 'bold',
      color: colors.text,
      margin: 'sm'
    },
    {
      type: 'box',
      layout: 'horizontal',
      margin: 'sm',
      contents: [
        {
          type: 'text',
          text: `รอบที่ ${toNumber_(loyalty.nextCycle)}  •  ${formatTHB_(loyalty.cycleSpend)} / ${formatTHB_(loyalty.targetSpend)}`,
          size: 'xs',
          color: colors.muted,
          flex: 4
        },
        {
          type: 'text',
          text: `${toNumber_(loyalty.progressPercent)}%`,
          size: 'xs',
          color: colors.green,
          weight: 'bold',
          align: 'end',
          flex: 1
        }
      ]
    },
    {
      type: 'box',
      layout: 'horizontal',
      height: '8px',
      margin: 'md',
      backgroundColor: colors.track,
      cornerRadius: '4px',
      contents: [
        {
          type: 'box',
          layout: 'vertical',
          width: `${progressPercent}%`,
          height: '8px',
          backgroundColor: colors.green,
          cornerRadius: '4px',
          contents: [{ type: 'filler' }]
        }
      ]
    },
    {
      type: 'box',
      layout: 'vertical',
      margin: 'lg',
      paddingAll: 'md',
      backgroundColor: colors.paleGreen,
      cornerRadius: 'lg',
      contents: [
        {
          type: 'text',
          text: rewardText,
          size: 'sm',
          weight: 'bold',
          color: colors.deepGreen,
          align: 'center',
          wrap: true
        }
      ]
    },
    {
      type: 'text',
      text: 'ยอดสะสมนับเฉพาะค่าสินค้า ไม่รวมค่าจัดส่ง',
      size: 'xxs',
      color: colors.muted,
      align: 'center',
      margin: 'sm',
      wrap: true
    }
  ];
}

function sendN8NWebhook_(url, payload) {
  if (!url) return { attempted: false, ok: false, error: 'N8N_WEBHOOK_URL is not configured' };

  try {
    const response = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });

    const status = response.getResponseCode();
    return {
      attempted: true,
      ok: status >= 200 && status < 300,
      status,
      body: response.getContentText()
    };
  } catch (err) {
    return { attempted: true, ok: false, error: errorMessage_(err) };
  }
}
