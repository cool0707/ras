// Opens each workbook in RAS on web (the built page, Chromium) and reads Sheet1!B3 as the page shows it.
//   node web-b3.cjs <dir of xlsx> <out.json>
const { chromium } = require("playwright");
const fs = require("fs"), path = require("path");
const files = (d) => fs.readdirSync(d).flatMap((n) => { const p = path.join(d, n); return fs.statSync(p).isDirectory() ? files(p) : n.endsWith(".xlsx") ? [p] : []; });
(async () => {
  const [dir, out, only] = process.argv.slice(2);
  const browser = await chromium.launch();
  const res = {};
  for (const file of files(dir).sort().filter((f) => !only || f.includes(only))) {
    const page = await browser.newPage();
    const errors = [];
    const t0 = Date.now();
    page.on("pageerror", (e) => errors.push(e.message));
    try {
      await page.goto("http://localhost:8765/app/?lang=en");
      await page.waitForSelector("#file", { state: "attached" });
      await page.waitForLoadState("networkidle");
      await page.waitForTimeout(500); // (the page listens to the input once its script has started)
      await page.setInputFiles("#file", file);
      let b3 = null;
      for (let i = 0; i < 100 && b3 === null; i++) {
        await page.waitForTimeout(100);
        for (const f of page.frames()) {
          const v = await f.evaluate(() => { const th = [...document.querySelectorAll("tr > th")].find((t) => t.textContent.trim() === "3"); return th ? th.parentElement.children[2]?.textContent.trim() ?? "" : null; }).catch(() => null);
          if (v !== null) b3 = v;
        }
      }
      res[path.relative(dir, file)] = { b3, errors };
      process.stdout.write(`${path.relative(dir, file)}\t${b3}\t${Date.now() - t0} ms\n`);
    } catch (e) {
      res[path.relative(dir, file)] = { b3: null, errors: [...errors, String(e)] };
    }
    await page.close();
  }
  fs.writeFileSync(out, JSON.stringify(res, null, 1));
  await browser.close();
})();
