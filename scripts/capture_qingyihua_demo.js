const fs = require("fs");
const path = require("path");
const { chromium } = require("playwright");
const XLSX = require("xlsx");

const TARGET = "清亦华";
const OUT_DIR = path.resolve(__dirname, "../assets/screenshots");
const OUT_XLSX = path.resolve(__dirname, "../assets/qingyihua-demo-output.xlsx");
const START_URL = "https://ggfw.cnipa.gov.cn/poam/txnqueryAgencyOrg.do";

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

async function main() {
  fs.mkdirSync(OUT_DIR, { recursive: true });
  const browser = await chromium.connectOverCDP("http://127.0.0.1:9222");
  const context = browser.contexts()[0];
  let page = context.pages().find((p) => p.url().includes("ggfw.cnipa.gov.cn/poam")) || (await context.newPage());
  await page.bringToFront();
  if (!page.url().includes("txnqueryAgencyOrg.do")) {
    await page.goto(START_URL, { waitUntil: "domcontentloaded", timeout: 60000 });
  }
  await sleep(1200);
  await page.screenshot({ path: path.join(OUT_DIR, "01-search-page.png"), fullPage: false });

  const input = page.locator("input[type='text'], input:not([type])").first();
  await input.click();
  await page.keyboard.press("Control+A");
  await page.keyboard.press("Backspace");
  await page.keyboard.type(TARGET, { delay: 120 });
  await page.screenshot({ path: path.join(OUT_DIR, "02-keyword-entered.png"), fullPage: false });

  const button = page.locator("button:has-text('查询'), input[value='查询'], a:has-text('查询')").first();
  await button.click();
  await page.waitForFunction((target) => document.body.innerText.includes(target), TARGET, { timeout: 20000 }).catch(() => {});
  await sleep(1800);
  await page.screenshot({ path: path.join(OUT_DIR, "03-query-result.png"), fullPage: false });

  const row = page.locator("table tr").filter({ hasText: TARGET }).first();
  const cells = row.locator("td");
  const listValues = [];
  for (let i = 0; i < Math.min(await cells.count(), 7); i++) {
    listValues.push((await cells.nth(i).innerText()).replace(/\s+/g, " ").trim());
  }

  const oldPages = new Set(context.pages());
  const link = row.locator("a").first();
  if (await link.count()) await link.click();
  else await row.click();
  await sleep(2500);
  const detailPage = context.pages().find((p) => !oldPages.has(p)) || page;
  await detailPage.bringToFront();
  await detailPage.screenshot({ path: path.join(OUT_DIR, "04-detail-page.png"), fullPage: false });

  await detailPage.evaluate(() => window.scrollTo(0, document.body.scrollHeight)).catch(() => {});
  await sleep(1800);
  await detailPage.screenshot({ path: path.join(OUT_DIR, "05-agent-cards.png"), fullPage: false });

  const body = await detailPage.locator("body").innerText({ timeout: 15000 });
  const lines = body.split(/\r?\n/).map((s) => s.trim()).filter(Boolean);
  const valueAfter = (label) => {
    const idx = lines.findIndex((line) => line === label || line === `${label}：`);
    return idx >= 0 ? lines[idx + 1] || "" : "";
  };
  const resources = await detailPage.evaluate(() => performance.getEntriesByType("resource").map((entry) => entry.name));
  const agentUrl = resources.find((url) => url.includes("txnQueryAgencyAgents.do")) || "";
  const agentHtml = agentUrl
    ? await detailPage.evaluate(async (url) => (await fetch(url, { credentials: "include" })).text(), agentUrl)
    : "";
  const people = [];
  for (const li of agentHtml.match(/<li\b[\s\S]*?<\/li>/gi) || []) {
    const name = (li.match(/<a[^>]*class=["'][^"']*name[^"']*["'][^>]*>([\s\S]*?)<\/a>/i)?.[1] || "").replace(/<[^>]+>/g, "").trim();
    const dds = [...li.matchAll(/<dd[^>]*>([\s\S]*?)<\/dd>/gi)].map((m) => m[1].replace(/<[^>]+>/g, "").trim());
    if (name || dds.length) people.push({ 姓名: name, 执业备案号: dds[0] || "", 执业年限: dds[1] || "", 资格证号: dds[2] || "" });
  }
  const agency = {
    名称: listValues[1] || TARGET,
    机构代码: valueAfter("机构代码") || listValues[0] || "",
    电子邮箱: valueAfter("电子邮箱"),
    联系电话: valueAfter("联系电话"),
    机构网址: valueAfter("机构网址"),
    邮政编码: valueAfter("邮政编码"),
    执行事务合伙人: valueAfter("执行事务合伙人"),
    机构类型: valueAfter("机构类型") || listValues[3] || "",
    通讯地址: valueAfter("通讯地址"),
    代理机构状态: valueAfter("代理机构状态") || listValues[2] || "",
    代理机构成立年限: valueAfter("代理机构成立年限") || listValues[4] || "",
    信用等级: valueAfter("信用等级") || listValues[6] || "",
  };
  const rows = (people.length ? people : [{}]).map((person) => ({ ...agency, ...person }));
  const ws = XLSX.utils.json_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "qingyihua-demo");
  XLSX.writeFile(wb, OUT_XLSX);
  console.log(JSON.stringify({ target: TARGET, out: OUT_XLSX, screenshots: OUT_DIR, rows: rows.length, agency }, null, 2));
  await browser.close();
}

main().catch((error) => {
  console.error(error);
  process.exit(1);
});
