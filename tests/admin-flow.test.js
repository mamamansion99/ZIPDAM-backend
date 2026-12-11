const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const source = fs.readFileSync(path.join(__dirname, "..", "Code.js"), "utf8");
const context = vm.createContext({ console });
vm.runInContext(source, context, { filename: "Code.js" });

const ADMIN_ID = `U${"a".repeat(32)}`;
const CUSTOMER_ID = `U${"b".repeat(32)}`;
const OTHER_ID = `U${"c".repeat(32)}`;
const MANUAL_ID = "MANUAL-0001";

context.getConfig_ = () => ({
  ADMIN_LINE_USER_ID: ADMIN_ID,
  ADMIN_LINE_USER_IDS: [ADMIN_ID],
  ALLOW_LINE_ID_MISMATCH: false,
  ALLOW_GUEST_ORDERS: false,
  FIXED_SHIPPING: 20,
  LOW_ORDER_SHIPPING: 30,
  SHIPPING_THRESHOLD: 200,
  LINE_MESSAGING_TOKEN: "",
  N8N_WEBHOOK_URL: "",
  PAYMENT_QR_URL: "https://example.test/promptpay-qr.png",
});
context.verifyLineIdToken_ = (token) => {
  if (token === "admin-token") return { sub: ADMIN_ID, name: "Admin" };
  if (token === "other-token") return { sub: OTHER_ID, name: "Other" };
  throw new Error("bad token");
};

assert.equal(
  context.handleAdminStatus_({
    idToken: "admin-token",
    lineUserId: ADMIN_ID,
  }).isAdmin,
  true,
);
assert.equal(
  context.handleAdminStatus_({
    idToken: "other-token",
    lineUserId: OTHER_ID,
  }).isAdmin,
  false,
);
assert.throws(
  () =>
    context.requireAdmin_({
      idToken: "admin-token",
      lineUserId: OTHER_ID,
    }),
  /LINE identity mismatch/,
);
assert.throws(
  () =>
    context.requireAdmin_({
      idToken: "other-token",
      lineUserId: OTHER_ID,
    }),
  /Admin access required/,
);

const originalCreateOrder = context.createOrder_;
let capturedCreate = null;
context.createOrder_ = (body, identity, options) => {
  capturedCreate = { body, identity, options };
  return { ok: true, orderId: "ODTEST" };
};
context.getAdminCustomerProfile_ = (customerId) =>
  customerId === CUSTOMER_ID
    ? {
        lineUserId: CUSTOMER_ID,
        customerId: CUSTOMER_ID,
        displayName: "Customer",
        store: "Store",
        area: "Area",
        phone: "0812345678",
        defaultAddress: "Address",
      }
    : {
        lineUserId: "",
      };

context.handleAdminOrder_({
  idToken: "admin-token",
  lineUserId: ADMIN_ID,
  selectedCustomerId: CUSTOMER_ID,
  cart: [{ SKU: "SKU-1", qty: 1 }],
});
assert.equal(capturedCreate.identity.lineUserId, CUSTOMER_ID);
assert.equal(capturedCreate.identity.customerId, CUSTOMER_ID);
assert.equal(capturedCreate.options.createdByLineUserId, ADMIN_ID);
assert.equal(capturedCreate.options.orderMode, "ADMIN");

context.getAdminCustomerProfile_ = (customerId) =>
  customerId === MANUAL_ID
    ? {
        lineUserId: "",
        customerId: MANUAL_ID,
        displayName: "Walk-in customer",
        store: "Manual store",
        area: "Manual area",
        phone: "0899999999",
        defaultAddress: "Manual address",
      }
    : { customerId: "" };
context.handleAdminOrder_({
  idToken: "admin-token",
  lineUserId: ADMIN_ID,
  selectedCustomerId: MANUAL_ID,
  cart: [{ SKU: "SKU-1", qty: 1 }],
});
assert.equal(capturedCreate.identity.lineUserId, "");
assert.equal(capturedCreate.identity.customerId, MANUAL_ID);
assert.equal(capturedCreate.identity.isManual, true);

let createdCustomer = null;
context.getNextManualCustomerId_ = () => MANUAL_ID;
context.nowIso_ = () => "2026-07-29T00:00:00.000Z";
context.appendObjectRow_ = (sheetName, customer) => {
  assert.equal(sheetName, "Customer");
  createdCustomer = customer;
};
const created = context.handleAdminCustomerCreate_({
  idToken: "admin-token",
  lineUserId: ADMIN_ID,
  customerDisplayName: "New customer",
  store: "New store",
  area: "New area",
  phone: "081-234-5678",
  address: "New address",
});
assert.equal(created.customer.customerId, MANUAL_ID);
assert.equal(created.customer.lineUserId, "");
assert.equal(createdCustomer.type, "MANUAL");
assert.equal(createdCustomer.loyaltyNote, "EXCLUDED_UNTIL_LINE_LINKED");
assert.throws(
  () =>
    context.handleAdminCustomerCreate_({
      idToken: "admin-token",
      lineUserId: ADMIN_ID,
      customerDisplayName: "",
      store: "Store",
      area: "Area",
      phone: "0812345678",
    }),
  /Customer name is required/,
);

context.resolveIdentity_ = () => ({
  lineUserId: OTHER_ID,
  customerId: OTHER_ID,
  displayName: "Self customer",
  tokenVerified: true,
  tokenError: "",
  isGuest: false,
});
context.handleOrder_({ orderMode: "ADMIN", cart: [{ SKU: "SKU-1", qty: 1 }] });
assert.equal(capturedCreate.options.orderMode, "SELF");
assert.equal(capturedCreate.options.createdByLineUserId, OTHER_ID);

context.createOrder_ = originalCreateOrder;
let writtenOrder = null;
let writtenItems = null;
context.getCustomerProfile_ = () => ({
  lineUserId: CUSTOMER_ID,
  customerId: CUSTOMER_ID,
  displayName: "Customer",
  store: "Store",
  area: "Area",
  phone: "0812345678",
  defaultAddress: "Address",
});
context.upsertCustomer_ = () => 2;
context.buildProductIndex_ = () => ({});
context.resolveProduct_ = () => ({
  SKU: "SKU-1",
  Brand: "Brand",
  Size: "Size",
  Name: "Server product",
  pack: 10,
  finalPrice: 200,
  unitCost: 120,
});
context.getNextOrderId_ = () => "OD0001";
context.nowIso_ = () => "2026-07-29T00:00:00.000Z";
context.appendOrder_ = (order) => {
  writtenOrder = order;
};
context.appendOrderItems_ = (_orderId, items) => {
  writtenItems = items;
};
context.safeApplyLoyaltyAfterOrder_ = () => ({
  eligible: true,
  totalSpend: 12450,
  targetSpend: 10000,
  cycleSpend: 2450,
  remainingSpend: 7550,
  progressPercent: 25,
  rewardEarned: false,
  nextCycle: 2,
});
context.safePushOrderConfirmation_ = () => ({
  attempted: false,
  ok: false,
});
context.sendN8NWebhook_ = () => ({ attempted: false, ok: false });

const result = vm.runInContext(
  `createOrder_(
    {
      store: "Override store",
      cart: [{ SKU: "SKU-1", qty: 2, price: 1 }]
    },
    {
      lineUserId: "${CUSTOMER_ID}",
      customerId: "${CUSTOMER_ID}",
      displayName: "Customer",
      tokenVerified: true,
      tokenError: "",
      isGuest: false
    },
    {
      createdByLineUserId: "${ADMIN_ID}",
      orderMode: "ADMIN",
      adminNotificationLineUserId: "${ADMIN_ID}"
    }
  )`,
  context,
);

assert.equal(writtenOrder.lineUserId, CUSTOMER_ID);
assert.equal(writtenOrder.customerId, CUSTOMER_ID);
assert.equal(writtenOrder.createdByLineUserId, ADMIN_ID);
assert.equal(writtenOrder.orderMode, "ADMIN");
assert.equal(writtenOrder.itemsTotal, 400);
assert.equal(writtenItems[0].unitPrice, 200);
assert.equal(writtenItems[0].Cost, 240);
assert.equal(writtenItems[0].Profit, 160);
assert.equal(result.orderMode, "ADMIN");
assert.equal(result.loyalty.totalSpend, 12450);

let manualUpdated = null;
context.getManualCustomerProfile_ = () => ({
  lineUserId: "",
  customerId: MANUAL_ID,
  displayName: "Walk-in customer",
  store: "Manual store",
  area: "Manual area",
  phone: "0899999999",
  defaultAddress: "Manual address",
});
context.updateManualCustomer_ = (customerId, profile) => {
  manualUpdated = { customerId, profile };
};
vm.runInContext(
  `createOrder_(
    {
      cart: [{ SKU: "SKU-1", qty: 1 }]
    },
    {
      lineUserId: "",
      customerId: "${MANUAL_ID}",
      displayName: "Walk-in customer",
      tokenVerified: true,
      tokenError: "",
      isGuest: false,
      isManual: true
    },
    {
      createdByLineUserId: "${ADMIN_ID}",
      orderMode: "ADMIN",
      adminNotificationLineUserId: "${ADMIN_ID}"
    }
  )`,
  context,
);
assert.equal(writtenOrder.lineUserId, "");
assert.equal(writtenOrder.customerId, MANUAL_ID);
assert.equal(writtenOrder.loyaltyStatus, "EXCLUDED");
assert.equal(manualUpdated.customerId, MANUAL_ID);

// Notification routing: who gets the customer card and who gets the owner card
let pushCalls = [];
context.safePushOrderConfirmation_ = (_token, lineUserId, ...rest) => {
  pushCalls.push({ lineUserId, options: rest[rest.length - 1] });
  return { attempted: true, ok: true };
};

const runOrderFor = (customerLineUserId) => {
  pushCalls = [];
  vm.runInContext(
    `createOrder_(
      { cart: [{ SKU: "SKU-1", qty: 1 }] },
      {
        lineUserId: "${customerLineUserId}",
        customerId: "${customerLineUserId}",
        displayName: "Customer",
        tokenVerified: true,
        tokenError: "",
        isGuest: false
      },
      {
        createdByLineUserId: "${customerLineUserId}",
        orderMode: "SELF",
        adminNotificationLineUserId: "${ADMIN_ID}"
      }
    )`,
    context,
  );
  return pushCalls;
};

// Regular customer: customer card with QR, owner gets the owner card
const customerOrderPushes = runOrderFor(CUSTOMER_ID);
assert.equal(customerOrderPushes.length, 2);
assert.equal(customerOrderPushes[0].lineUserId, CUSTOMER_ID);
assert.equal(customerOrderPushes[0].options.audience, "customer");
assert.equal(
  customerOrderPushes[0].options.paymentQrUrl,
  "https://example.test/promptpay-qr.png",
);
assert.equal(customerOrderPushes[1].lineUserId, ADMIN_ID);
assert.equal(customerOrderPushes[1].options.audience, "owner");

// Owner ordering for themselves: one push only, as the owner card
const ownerOrderPushes = runOrderFor(ADMIN_ID);
assert.equal(ownerOrderPushes.length, 1);
assert.equal(ownerOrderPushes[0].lineUserId, ADMIN_ID);
assert.equal(ownerOrderPushes[0].options.audience, "owner");

// Negotiated price: admin orders use the cart's unitPrice, self orders ignore it
context.safePushOrderConfirmation_ = () => ({ attempted: false, ok: false });
context.safeApplyLoyaltyAfterOrder_ = () => ({ eligible: false });
const runPricedOrder = (orderMode) => {
  vm.runInContext(
    `createOrder_(
      { cart: [{ SKU: "SKU-1", qty: 12, unitPrice: 85 }] },
      {
        lineUserId: "${CUSTOMER_ID}",
        customerId: "${CUSTOMER_ID}",
        displayName: "Customer",
        tokenVerified: true,
        tokenError: "",
        isGuest: false
      },
      { createdByLineUserId: "${ADMIN_ID}", orderMode: "${orderMode}" }
    )`,
    context,
  );
  return { order: writtenOrder, items: writtenItems };
};
const adminPriced = runPricedOrder("ADMIN");
assert.equal(adminPriced.items[0].unitPrice, 85);
assert.equal(adminPriced.items[0].lineTotal, 1020);
assert.equal(adminPriced.items[0].Profit, 1020 - 120 * 12);
assert.equal(adminPriced.order.itemsTotal, 1020);
const selfPriced = runPricedOrder("SELF");
assert.equal(selfPriced.items[0].unitPrice, 200);

// Last price per shop
const fakeSheet = (rows) => ({
  getLastRow: () => rows.length,
  getLastColumn: () => rows[0].length,
  getRange: (r, c, n) => ({ getValues: () => rows.slice(r - 1, r - 1 + n) }),
});
const sheets = {
  Orders: [
    ["OrderID", "customerId", "store", "status"],
    ["OD1", "MANUAL-0009", "ร้าน Purple Drug", "CONFIRMED"],
    ["OD2", "MANUAL-0010", "Purple drug", "CONFIRMED"],
    ["OD3", "MANUAL-0009", "Purple Drug", "CANCELLED"],
    ["OD4", "OTHER", "Other shop", "CONFIRMED"],
  ],
  OrderItems: [
    ["OrderID", "SKU", "unitPrice"],
    ["OD1", "OK003", 90],
    ["OD2", "OK003", 85],
    ["OD3", "OK003", 10],
    ["OD4", "OK003", 999],
    ["OD1", "XL", 120],
  ],
};
context.assertHeaders_ = (name) => {
  const rows = sheets[name];
  const map = {};
  rows[0].forEach((header, index) => (map[header] = index + 1));
  return { sheet: fakeSheet(rows), map };
};
const storePrices = context.handleAdminStorePrices_({
  idToken: "admin-token",
  lineUserId: ADMIN_ID,
  selectedCustomerId: "MANUAL-0009",
  store: "Purple Drug",
});
assert.equal(storePrices.prices.OK003.unitPrice, 85);
assert.equal(storePrices.prices.OK003.orderId, "OD2");
assert.equal(storePrices.prices.XL.unitPrice, 120);
assert.throws(
  () =>
    context.handleAdminStorePrices_({
      idToken: "other-token",
      lineUserId: OTHER_ID,
      store: "Purple Drug",
    }),
  /Admin access required/,
);

console.log("admin flow tests passed");
