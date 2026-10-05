const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const source = fs.readFileSync(path.join(__dirname, "..", "Code.js"), "utf8");
const context = vm.createContext({ console });
vm.runInContext(source, context, { filename: "Code.js" });

const loyalty = {
  eligible: true,
  rewardId: "GIFT-10000",
  rewardName: "ของแถมยอดสะสม 10,000",
  rewardValue: "ของแถม 1 รายการ",
  totalSpend: 7650,
  targetSpend: 10000,
  cycleSpend: 7650,
  remainingSpend: 2350,
  progressPercent: 76,
  rewardEarned: false,
  earnedCycles: [],
  nextCycle: 1,
};
const order = {
  orderId: "OD0054",
  displayName: "ZIPDAM Customer",
  address: "Bangkok",
  phone: "0812345678",
  items: [
    {
      Name: "Durex Airy",
      Size: "52 mm",
      qty: 2,
      unitPrice: 200,
      lineTotal: 400,
    },
    {
      Name: "Okamoto 003",
      Size: "52 mm",
      qty: 1,
      unitPrice: 250,
      lineTotal: 250,
    },
  ],
  itemsTotal: 650,
  shippingFee: 20,
  grandTotal: 670,
  loyalty,
};

const flex = context.buildOrderConfirmationFlex_(order);
assert.equal(flex.type, "flex");
assert.match(flex.altText, /OD0054/);
assert.equal(flex.contents.type, "bubble");
assert.equal(flex.contents.styles.body.backgroundColor, "#FFFFFF");

const serialized = JSON.stringify(flex);
assert.match(serialized, /ยอดสั่งซื้อสะสม/);
assert.match(serialized, /อีก ฿2,350/);
assert.match(serialized, /Durex Airy/);
assert.match(serialized, /"width":"76%"/);

const earnedFlex = context.buildOrderConfirmationFlex_({
  ...order,
  loyalty: {
    ...loyalty,
    totalSpend: 10000,
    cycleSpend: 10000,
    remainingSpend: 0,
    progressPercent: 100,
    rewardEarned: true,
    earnedCycles: [1],
  },
});
assert.match(JSON.stringify(earnedFlex), /ครบยอดแล้ว/);

let pushedPayload = null;
context.UrlFetchApp = {
  fetch(_url, options) {
    pushedPayload = JSON.parse(options.payload);
    return {
      getResponseCode: () => 200,
      getContentText: () => "{}",
    };
  },
};
const QR_URL = "https://example.test/promptpay-qr.png";
const pushArgs = [
  order.orderId,
  order.items,
  order.itemsTotal,
  order.shippingFee,
  order.grandTotal,
  order.displayName,
  order.address,
  order.phone,
  loyalty,
];

// Customer push: order card with payment box, then the PromptPay QR image
const pushResult = context.safePushOrderConfirmation_(
  "token",
  `U${"a".repeat(32)}`,
  ...pushArgs,
  { audience: "customer", paymentQrUrl: QR_URL },
);
assert.equal(pushResult.ok, true);
assert.equal(pushedPayload.messages.length, 2);
assert.equal(pushedPayload.messages[0].type, "flex");
assert.equal(pushedPayload.messages[0].contents.type, "bubble");
assert.match(JSON.stringify(pushedPayload.messages[0]), /ชำระเงิน ฿670 ผ่านพร้อมเพย์/);
assert.equal(pushedPayload.messages[1].type, "image");
assert.equal(pushedPayload.messages[1].originalContentUrl, QR_URL);
assert.equal(pushedPayload.messages[1].previewImageUrl, QR_URL);

// No QR configured: card only, without the payment box
context.safePushOrderConfirmation_("token", `U${"a".repeat(32)}`, ...pushArgs, {
  audience: "customer",
  paymentQrUrl: "",
});
assert.equal(pushedPayload.messages.length, 1);
assert.doesNotMatch(JSON.stringify(pushedPayload.messages[0]), /พร้อมเพย์/);

// Owner push: a single owner card with copy and call buttons
const ownerPushResult = context.safePushOrderConfirmation_(
  "token",
  `U${"c".repeat(32)}`,
  ...pushArgs,
  { audience: "owner", store: "ร้านสมใจ" },
);
assert.equal(ownerPushResult.ok, true);
assert.equal(pushedPayload.messages.length, 1);
const ownerCard = pushedPayload.messages[0];
assert.equal(ownerCard.type, "flex");
assert.match(ownerCard.altText, /ออเดอร์ใหม่ OD0054/);
assert.match(JSON.stringify(ownerCard.contents.body), /ร้านสมใจ/);
assert.doesNotMatch(JSON.stringify(ownerCard), /พร้อมเพย์/);

const [copyButton, callButton] = ownerCard.contents.footer.contents;
assert.equal(copyButton.action.type, "clipboard");
assert.equal(copyButton.action.label, "คัดลอกข้อความ");
assert.deepEqual(callButton.action, {
  type: "uri",
  label: "โทรหาลูกค้า",
  uri: "tel:0812345678",
});

const summaryText = copyButton.action.clipboardText;
assert.match(summaryText, /🧾 ยืนยันคำสั่งซื้อ ZIPDAM/);
assert.match(summaryText, /Order: OD0054/);
assert.match(summaryText, /ลูกค้า: ZIPDAM Customer/);
assert.match(summaryText, /ที่อยู่: Bangkok/);
assert.match(summaryText, /โทร: 0812345678/);
assert.match(summaryText, /1\) Durex Airy 52 mm/);
assert.match(summaryText, /จำนวน 2 กล่อง/);
assert.match(summaryText, /ค่าสินค้า: ฿650/);
assert.match(summaryText, /ค่าส่ง: ฿20/);
assert.match(summaryText, /ยอดรวมสุทธิ: ฿670/);

// No phone: no call button
const noPhoneCard = context.buildOwnerOrderFlex_({ ...order, phone: "" });
assert.equal(noPhoneCard.contents.footer.contents.length, 1);

// Large orders stay within LINE's 1,000-character clipboard limit
const bigOrder = {
  ...order,
  items: Array.from({ length: 25 }, (_, i) => ({
    Name: `Product number ${i + 1} with a long name`,
    Size: "52 mm",
    pack: 12,
    qty: 3,
    unitPrice: 200,
    lineTotal: 600,
  })),
};
const bigText = context.buildOrderClipboardText_(bigOrder);
assert.ok(bigText.length <= 1000, `clipboard text is ${bigText.length} chars`);
assert.ok(context.buildOrderSummaryText_(bigOrder).length > 1000);
const midOrder = { ...bigOrder, items: bigOrder.items.slice(0, 10) };
assert.match(context.buildOrderClipboardText_(midOrder), /1\) Product number 1 .* × 3 = ฿600/);
assert.match(context.buildOrderClipboardText_(midOrder), /ยอดรวมสุทธิ/);
assert.match(JSON.stringify(context.buildOwnerOrderFlex_(bigOrder)), /และอีก 10 รายการ/);

context.getActiveSpendReward_ = () => ({
  rewardId: "GIFT-10000",
  rewardName: "ของแถมยอดสะสม 10,000",
  rewardValue: "ของแถม 1 รายการ",
  requiredSpend: 10000,
});
context.calculateEligibleProductSpend_ = () => 12450;
context.ensureLoyaltyRewardCycles_ = () => [1];
let rewardApplied = "";
context.updateOrderRewardApplied_ = (_orderId, value) => {
  rewardApplied = value;
};
const applied = context.safeApplyLoyaltyAfterOrder_(
  `U${"b".repeat(32)}`,
  "OD0055",
  `U${"a".repeat(32)}`,
);
assert.equal(applied.totalSpend, 12450);
assert.equal(applied.rewardEarned, true);
assert.equal(applied.progressPercent, 100);
assert.equal(rewardApplied, "GIFT-10000#1");

console.log("flex message tests passed");
