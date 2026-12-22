"use strict";
const assert = require("assert"), fs = require("fs"), path = require("path"), os = require("os");
const { buildWorkbook, parseData } = require("../xlsx-io");
(async () => {
  const data = {
    products: [
      { id: "p1", name: "Sucre & <Lait> \"A\"", unit: "pièce", cost: 1500, price: 2000, currency: "CDF", threshold: 5, stock: 47.5 },
      { id: "p2", name: "Riz", unit: "kg", price: 1.25, currency: "USD", threshold: 0, stock: 0 }
    ],
    movements: [
      { id: "m1", date: "2026-12-22T09:31:01.000Z", type: "vente", productId: "p1", product: "Sucre & <Lait> \"A\"", qty: 3, note: "Client : Jean ; À crédit", user: "Pascal", total: 6000, currency: "CDF", payment: "credit", client: "  Jean   Kasongo ", paid: true, paidAt: "2026-12-23T08:00:00.000Z", paidBy: "David", cost: 1500, profit: 1500 },
      { id: "m2", date: "2026-12-22T10:00:00.000Z", type: "vente", productId: "p2", product: "Riz", qty: 1, note: "", user: "Pascal", total: 1.25, currency: "USD", payment: "cash", client: "", paid: undefined },
      { id: "m5", date: "2026-12-22T12:00:00.000Z", type: "out", productId: "p1", product: "Sucre", qty: 2, note: "casse", user: "David", cost: 1500, loss: 3000, currency: "CDF" },
      { id: "m3", date: "2026-12-21T10:00:00.000Z", type: "in", productId: "p1", product: "Sucre", qty: 50, note: "Approvisionnement", user: "David" },
      { id: "m4", date: "2026-12-22T11:00:00.000Z", type: "vente", productId: "p1", product: "Sucre", qty: 1, user: "Pascal", total: 2000, currency: "CDF", payment: "credit", client: "123", paid: false }
    ],
    settings: [{ key: "initialized", value: true }, { key: "pw:admin01", salt: "ab12", hash: "ff00" }, { key: "names", value: { admin01: "Rôland é", vendeur01: "Pascal" } }]
  };
  const buf = await buildWorkbook(data);
  const out = path.join(os.tmpdir(), "sm-test.xlsx"); fs.writeFileSync(out, buf);
  const back = await parseData(buf);
  assert.deepStrictEqual(back.warnings, []);
  const byId = a => Object.fromEntries(a.map(x => [x.id, x]));
  const P = byId(back.products), M = byId(back.movements);
  assert.strictEqual(P.p1.name, data.products[0].name); assert.strictEqual(P.p1.stock, 47.5); assert.strictEqual(P.p1.cost, 1500);
  assert.strictEqual("cost" in P.p2, false, "produit sans prix d'achat doit rester sans cost");
  assert.strictEqual(M.m1.paid, true); assert.strictEqual(M.m1.client, "  Jean   Kasongo "); assert.strictEqual(M.m1.profit, 1500);
  assert.strictEqual("paid" in M.m2, false); assert.strictEqual("client" in M.m2, false);
  assert.strictEqual(M.m5.loss, 3000); assert.strictEqual(M.m5.cost, 1500);
  assert.strictEqual(M.m3.type, "in"); assert.strictEqual("payment" in M.m3, false);
  assert.strictEqual(M.m4.paid, false); assert.strictEqual(M.m4.client, "123"); assert.strictEqual(typeof M.m4.client, "string");
  assert.deepStrictEqual(back.settings, data.settings);
  // classeur re-enregistré par un autre logiciel (chaînes partagées) : voir test python
  console.log("OK xlsx-io :", back.products.length, "produits,", back.movements.length, "mouvements,", back.settings.length, "paramètres ->", out);
})().catch(e => { console.error("ECHEC", e); process.exit(1); });
