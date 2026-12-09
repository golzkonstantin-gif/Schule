const { chromium } = require("playwright");
(async () => { const b = await chromium.launch(); const p = await b.newPage({ viewport: { width: 300, height: 300 }, deviceScaleFactor: 2 }); await p.goto("file://" + process.cwd() + "/icon.svg.html"); await p.locator("#k").screenshot({ path: "../material/icon_krone.png" }); await b.close(); })();
