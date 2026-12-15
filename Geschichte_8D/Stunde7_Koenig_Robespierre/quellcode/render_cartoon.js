const { chromium } = require("playwright");
(async () => { const b = await chromium.launch(); const p = await b.newPage({ viewport: { width: 1000, height: 366 }, deviceScaleFactor: 2 }); await p.goto("file://" + process.cwd() + "/cartoon_koenig.svg.html"); await p.locator("#k").screenshot({ path: "../material/cartoon_koenig.png" }); await b.close(); })();
