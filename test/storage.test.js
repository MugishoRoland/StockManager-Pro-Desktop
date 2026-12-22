"use strict";
const assert = require("assert"), fs = require("fs"), os = require("os"), path = require("path");
const { ExcelStore } = require("../storage");
(async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "smst-")), file = path.join(dir, "sous dossier", "StockManager.xlsx"), st = [];
  const s = new ExcelStore(file, x => st.push(x.state));
  let d = await s.load(); assert.ok(d.created && fs.existsSync(file), "fichier créé au premier lancement");
  s.save({ products: [{ id: "a", name: "Riz", price: 10, stock: 5 }], movements: [], settings: [{ key: "initialized", value: true }] });
  s.save({ products: [{ id: "a", name: "Riz", price: 10, stock: 4 }], movements: [], settings: [{ key: "initialized", value: true }] });
  assert.strictEqual(await s.flush(), true);
  d = await new ExcelStore(file).load(); assert.strictEqual(d.products[0].stock, 4, "dernière écriture conservée");
  assert.ok(fs.existsSync(file.replace(/\.xlsx$/, "") + " - copie automatique.xlsx"), "copie automatique");
  // fichier verrouillé par Excel : 2 échecs puis succès, aucune donnée perdue
  const orig = s._writeNow.bind(s); let fails = 2; s._writeNow = async snap => { if (fails-- > 0) { const e = new Error("busy"); e.code = "EBUSY"; throw e; } return orig(snap); };
  s.save({ products: [{ id: "a", name: "Riz", price: 10, stock: 1 }], movements: [], settings: [] });
  const t0 = Date.now(); const ok = await s.flush(); 
  assert.ok(st.includes("locked"), "état verrouillé signalé"); 
  // flush attend la fin : tant que Excel verrouille, ok=false ; on relance jusqu'au succès
  let tries = 0, res = ok; while (!res && tries++ < 5) res = await s.flush();
  assert.ok(res, "écriture réussie après libération"); d = await new ExcelStore(file).load(); assert.strictEqual(d.products[0].stock, 1);
  // fichier illisible : jamais écrasé
  fs.writeFileSync(file, "pas un xlsx"); let threw = false; try { await new ExcelStore(file).load() } catch (e) { threw = true } assert.ok(threw); assert.strictEqual(fs.readFileSync(file, "utf8"), "pas un xlsx");
  console.log("OK storage : création, coalescence, copie auto, reprise si verrouillé, fichier illisible protégé");
})().catch(e => { console.error("ECHEC", e); process.exit(1); });
