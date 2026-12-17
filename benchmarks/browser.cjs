// Optional integration measurement with an installed Chrome and Playwright.
const {chromium} = require("playwright");
const {spawn} = require("node:child_process");
const {once} = require("node:events");
const net = require("node:net");
const {setTimeout: delay} = require("node:timers/promises");

async function sample(browser) {
    const listener = net.createServer();
    listener.listen(0, "127.0.0.1");
    await once(listener, "listening");
    const {port} = listener.address();
    listener.close();
    await once(listener, "close");
    const page = await browser.newPage();
    const url = "http://127.0.0.1:" + port;
    const start = performance.now();
    const child = spawn(process.argv[2], [...process.argv.slice(3), "--serve", String(port)], {
        stdio: ["ignore", "ignore", "inherit"]
    });
    try {
        while (!(await fetch(url + "/_stcore/health").catch(() => null))?.ok) {
            if (child.exitCode !== null || performance.now() - start > 60000) throw Error("Server failed");
            await delay(20);
        }
        const health = performance.now() - start;
        await page.goto(url);
        await page.getByText("Создайте створ на странице", {exact: false}).first().waitFor({timeout: 60000});
        const ready = performance.now() - start;
        await page.getByRole("button", {name: "Настройки", exact: true}).first().click();
        await page.getByText("Категории настроек", {exact: true}).first().waitFor({state: "attached"});
        console.log(JSON.stringify({health, ready}));
    } finally {
        if (child.exitCode === null) {
            child.kill();
            await once(child, "exit");
        }
        await page.close();
    }
}

(async () => {
    const browser = await chromium.launch({channel: "chrome", headless: true});
    try {
        for (let i = 0; i < 3; i++) await sample(browser);
    } finally {
        await browser.close();
    }
})();
