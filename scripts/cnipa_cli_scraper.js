const fs = require("fs");
const path = require("path");
const { chromium } = require("playwright");
const XLSX = require("xlsx");

const START_URL = "https://ggfw.cnipa.gov.cn/poam/txnqueryAgencyOrg.do";

const DEFAULT_COLUMNS = [
  "查询关键词",
  "名称",
  "机构代码",
  "电子邮箱",
  "联系电话",
  "机构网址",
  "邮政编码",
  "执行事务合伙人",
  "机构类型",
  "通讯地址",
  "代理机构状态",
  "代理机构成立年限",
  "信用等级",
  "姓名",
  "执业备案号",
  "执业年限",
  "资格证号",
  "备注",
];

const DETAIL_LABELS = new Set([
  "机构代码",
  "电子邮箱",
  "联系电话",
  "机构网址",
  "邮政编码",
  "执行事务合伙人",
  "机构类型",
  "通讯地址",
  "代理机构状态",
  "代理机构成立年限",
  "信用等级",
]);

function parseArgs(argv) {
  const args = {};
  for (let i = 2; i < argv.length; i++) {
    const token = argv[i];
    if (!token.startsWith("--")) continue;
    const key = token.slice(2);
    const next = argv[i + 1];
    if (!next || next.startsWith("--")) args[key] = true;
    else args[key] = argv[++i];
  }
  return args;
}

function readTargets(args) {
  if (args.targets) return args.targets.split(",").map((s) => s.trim()).filter(Boolean);
  if (args.input) {
    return fs
      .readFileSync(path.resolve(args.input), "utf8")
      .split(/\r?\n/)
      .map((s) => s.trim())
      .filter((s) => s && !s.startsWith("#"));
  }
  throw new Error("Provide --targets keyword1,keyword2 or --input agencies.txt");
}

function readColumns(args) {
  if (!args.fields) return DEFAULT_COLUMNS;
  const fieldPath = path.resolve(args.fields);
  const parsed = JSON.parse(fs.readFileSync(fieldPath, "utf8"));
  if (!Array.isArray(parsed.columns) || parsed.columns.length === 0) {
    throw new Error("Field config must contain a non-empty columns array.");
  }
  return parsed.columns;
}

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
const randomInt = (min, max) => Math.floor(min + Math.random() * (max - min + 1));

async function pause(min = 300, max = 900) {
  await sleep(randomInt(min, max));
}

async function humanClick(locator) {
  const box = await locator.boundingBox();
  if (!box) throw new Error("Element is not visible.");
  const page = locator.page();
  await page.mouse.move(
    box.x + box.width / 2 + randomInt(-5, 5),
    box.y + box.height / 2 + randomInt(-3, 3),
    { steps: randomInt(8, 20) }
  );
  await pause(100, 350);
  await page.mouse.down();
  await pause(40, 140);
  await page.mouse.up();
  await pause(500, 1400);
}

async function humanFill(locator, text) {
  await humanClick(locator);
  const page = locator.page();
  await page.keyboard.press("Control+A");
  await pause(80, 180);
  await page.keyboard.press("Backspace");
  for (const ch of text) {
    await page.keyboard.type(ch);
    await pause(70, 210);
  }
}

function clean(value) {
  return (value || "").replace(/\s+/g, " ").trim();
}

function linesOf(text) {
  return text.split(/\r?\n/).map(clean).filter(Boolean);
}

function valueAfterLabel(lines, label) {
  const idx = lines.findIndex((line) => line === label || line === `${label}：` || line === `${label}:`);
  if (idx >= 0) {
    const next = lines[idx + 1] || "";
    return DETAIL_LABELS.has(next.replace(/[：:]$/, "")) ? "" : next;
  }
  const inline = lines.find((line) => line.startsWith(`${label}：`) || line.startsWith(`${label}:`));
  return inline ? inline.replace(new RegExp(`^${label}[：:]\\s*`), "").trim() : "";
}

function stripTags(html) {
  return html
    .replace(/<script[\s\S]*?<\/script>/gi, "")
    .replace(/<style[\s\S]*?<\/style>/gi, "")
    .replace(/<[^>]+>/g, " ")
    .replace(/&nbsp;/g, " ")
    .replace(/&amp;/g, "&")
    .replace(/\s+/g, " ")
    .trim();
}

function parsePeople(html) {
  const people = [];
  for (const li of html.match(/<li\b[\s\S]*?<\/li>/gi) || []) {
    if (!/执业备案号|资格证号|name/i.test(li)) continue;
    const name = stripTags(
      li.match(/<a[^>]*class=["'][^"']*name[^"']*["'][^>]*>([\s\S]*?)<\/a>/i)?.[1] || ""
    );
    const dds = [...li.matchAll(/<dd[^>]*>([\s\S]*?)<\/dd>/gi)].map((m) => stripTags(m[1]));
    const row = {
      姓名: name,
      执业备案号: dds[0] || "",
      执业年限: dds[1] || "",
      资格证号: dds[2] || "",
    };
    if (row.姓名 || row.执业备案号 || row.资格证号) people.push(row);
  }
  return people;
}

function loadState(statePath) {
  if (!fs.existsSync(statePath)) return { done: {}, rows: [], failures: [] };
  return JSON.parse(fs.readFileSync(statePath, "utf8"));
}

function saveWorkbook(filePath, rows, columns) {
  fs.mkdirSync(path.dirname(filePath), { recursive: true });
  const ws = XLSX.utils.json_to_sheet(rows, { header: columns });
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Results");
  XLSX.writeFile(wb, filePath);
}

async function ensureSearchPage(page) {
  if (!page.url().includes("txnqueryAgencyOrg.do")) {
    await page.goto(START_URL, { waitUntil: "domcontentloaded", timeout: 60000 });
  }
  await pause(1000, 1800);
}

async function findSearchControls(page) {
  const input = page.locator("input[type='text'], input:not([type]), input[type='search']").first();
  const button = page.locator("button:has-text('查询'), input[value='查询'], a:has-text('查询')").first();
  if (!(await input.count()) || !(await button.count())) throw new Error("Search input or query button not found.");
  return { input, button };
}

async function readFirstListResult(page, keyword) {
  await page
    .waitForFunction((target) => document.body && document.body.innerText.includes(target), keyword, { timeout: 20000 })
    .catch(() => {});
  await pause(1000, 2200);

  const rows = page.locator("table tr");
  const rowCount = await rows.count();
  for (let i = 1; i < rowCount; i++) {
    const row = rows.nth(i);
    const cells = row.locator("td");
    const count = await cells.count();
    if (count < 7) continue;
    const values = [];
    for (let c = 0; c < 7; c++) values.push(clean(await cells.nth(c).innerText()));
    if (values.join("").includes("暂无数据")) continue;
    return { row, values };
  }
  return null;
}

async function openDetail(context, listRow) {
  const oldPages = new Set(context.pages());
  const link = listRow.locator("a").first();
  if (await link.count()) await humanClick(link);
  else await humanClick(listRow);
  await pause(1600, 3000);
  const detailPage = context.pages().find((p) => !oldPages.has(p)) || listRow.page();
  await detailPage.bringToFront();
  await detailPage.waitForLoadState("domcontentloaded", { timeout: 20000 }).catch(() => {});
  return detailPage;
}

async function fetchAgentHtml(detailPage) {
  await detailPage.evaluate(() => window.scrollTo(0, document.body.scrollHeight)).catch(() => {});
  await pause(1000, 1800);
  const resourceUrl = await detailPage
    .evaluate(() => {
      const resources = performance.getEntriesByType("resource").map((entry) => entry.name);
      return resources.find((url) => url.includes("txnQueryAgencyAgents.do")) || "";
    })
    .catch(() => "");
  if (!resourceUrl) return { resourceUrl: "", html: "" };
  const html = await detailPage.evaluate(async (url) => (await fetch(url, { credentials: "include" })).text(), resourceUrl);
  return { resourceUrl, html };
}

async function scrapeOne(context, page, keyword) {
  await ensureSearchPage(page);
  const { input, button } = await findSearchControls(page);
  await humanFill(input, keyword);
  await humanClick(button);
  await page.waitForLoadState("networkidle", { timeout: 15000 }).catch(() => {});

  const result = await readFirstListResult(page, keyword);
  if (!result) throw new Error("No agency result row found.");

  const [code, name, status, type, years, agentCount, credit] = result.values;
  const detailPage = await openDetail(context, result.row);
  const bodyText = await detailPage.locator("body").innerText({ timeout: 15000 });
  const lines = linesOf(bodyText);
  const agency = {
    查询关键词: keyword,
    名称: name,
    机构代码: valueAfterLabel(lines, "机构代码") || code,
    电子邮箱: valueAfterLabel(lines, "电子邮箱"),
    联系电话: valueAfterLabel(lines, "联系电话"),
    机构网址: valueAfterLabel(lines, "机构网址"),
    邮政编码: valueAfterLabel(lines, "邮政编码"),
    执行事务合伙人: valueAfterLabel(lines, "执行事务合伙人"),
    机构类型: valueAfterLabel(lines, "机构类型") || type,
    通讯地址: valueAfterLabel(lines, "通讯地址"),
    代理机构状态: valueAfterLabel(lines, "代理机构状态") || status,
    代理机构成立年限: valueAfterLabel(lines, "代理机构成立年限") || years,
    信用等级: valueAfterLabel(lines, "信用等级") || credit,
    专利代理师总数: agentCount,
    详情页URL: detailPage.url(),
  };

  const { resourceUrl, html } = await fetchAgentHtml(detailPage);
  const people = parsePeople(html);
  const rows = (people.length ? people : [{ 备注: "机构有信息但人员名片未识别" }]).map((person) => ({
    ...agency,
    ...person,
    人员接口URL: resourceUrl,
    备注: person.备注 || "",
  }));

  if (detailPage !== page) {
    await detailPage.close().catch(() => {});
    await page.bringToFront().catch(() => {});
  } else {
    await page.goBack({ waitUntil: "domcontentloaded", timeout: 20000 }).catch(() => {});
  }
  return rows;
}

async function main() {
  const args = parseArgs(process.argv);
  const targets = readTargets(args);
  const columns = readColumns(args);
  const output = path.resolve(args.output || "outputs/cnipa-agency-results.xlsx");
  const statePath = path.resolve(args.state || "work/cnipa-cli-state.json");
  const failureOutput = path.resolve(args.failureOutput || output.replace(/\.xlsx$/i, "-failures.xlsx"));
  const endpoint = args.endpoint || process.env.CDP_ENDPOINT || "http://127.0.0.1:9222";

  const state = loadState(statePath);
  fs.mkdirSync(path.dirname(statePath), { recursive: true });

  const browser = await chromium.connectOverCDP(endpoint, { timeout: 5000 });
  const context = browser.contexts()[0];
  const page = context.pages().find((p) => p.url().includes("ggfw.cnipa.gov.cn/poam")) || (await context.newPage());
  page.setDefaultTimeout(15000);

  for (const keyword of targets) {
    if (!args.force && state.done[keyword]) {
      console.log(`skip ${keyword}`);
      continue;
    }
    console.log(`query ${keyword}`);
    try {
      const rows = await scrapeOne(context, page, keyword);
      state.rows = state.rows.filter((row) => row.查询关键词 !== keyword);
      state.rows.push(...rows);
      state.done[keyword] = true;
      state.failures = state.failures.filter((failure) => failure.查询关键词 !== keyword);
      console.log(`done ${keyword}: ${rows.length} rows`);
    } catch (error) {
      const failure = { 查询关键词: keyword, 失败原因: error.message, 采集时间: new Date().toISOString() };
      state.failures = state.failures.filter((item) => item.查询关键词 !== keyword);
      state.failures.push(failure);
      state.done[keyword] = true;
      console.log(`failed ${keyword}: ${error.message}`);
    }
    fs.writeFileSync(statePath, JSON.stringify(state, null, 2), "utf8");
    try {
      saveWorkbook(output, state.rows, columns);
      if (state.failures.length) saveWorkbook(failureOutput, state.failures, ["查询关键词", "失败原因", "采集时间"]);
    } catch (error) {
      console.log(`workbook write skipped: ${error.message}`);
    }
  }

  saveWorkbook(output, state.rows, columns);
  if (state.failures.length) saveWorkbook(failureOutput, state.failures, ["查询关键词", "失败原因", "采集时间"]);
  await browser.close();
  console.log(`output: ${output}`);
  if (state.failures.length) console.log(`failures: ${failureOutput}`);
}

main().catch((error) => {
  console.error(error);
  process.exit(1);
});
