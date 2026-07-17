const fs = require("fs");
const path = require("path");
const { chromium } = require("playwright");
const XLSX = require("xlsx");

const SHORT_NAMES = [
  "东台金诚石",
  "京智汇",
  "企创智恒",
  "佳华",
  "南通鼎点",
  "博识智信",
  "同春",
  "启恒华远",
  "合肥四阅",
  "深圳国联",
  "徐州安智",
  "慧思勤行",
  "扬州群创",
  "文嘉",
  "明远慧创",
  "盛凡智荣",
  "柏盛",
  "深圳",
  "盛凡智恒",
  "江苏蓝松",
  "科信",
  "紫睛",
  "苏州烯恒",
  "邯郸泽科",
  "长沙轩荣",
  "启知服",
];

const TARGET_NAMES = process.env.CNIPA_TARGETS
  ? process.env.CNIPA_TARGETS.split(",").map((name) => name.trim()).filter(Boolean)
  : SHORT_NAMES;

const START_URL = "https://ggfw.cnipa.gov.cn/poam/txnqueryAgencyOrg.do";
const OUT_XLSX = path.resolve(__dirname, "../outputs/CNIPA_agency_people_collection.xlsx");
const STATE_FILE = path.resolve(__dirname, "cnipa_human_state.json");
const SCREEN_DIR = path.resolve(__dirname, "cnipa_screens");
const LOG_FILE = path.resolve(__dirname, "cnipa_human_scraper.log");

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
const jitter = (min, max) => Math.floor(min + Math.random() * (max - min + 1));
function log(message) {
  const line = `[${new Date().toISOString()}] ${message}`;
  console.log(line);
  fs.appendFileSync(LOG_FILE, `${line}\n`, "utf8");
}

async function humanPause(min = 350, max = 1200) {
  await sleep(jitter(min, max));
}

async function humanMove(page) {
  const box = page.viewportSize() || { width: 1365, height: 900 };
  await page.mouse.move(jitter(80, box.width - 120), jitter(100, box.height - 120), {
    steps: jitter(8, 22),
  });
  await humanPause(120, 480);
}

async function humanClick(locator) {
  const box = await locator.boundingBox();
  if (!box) throw new Error("目标元素不可见，无法点击");
  const page = locator.page();
  await page.mouse.move(
    box.x + jitter(4, Math.max(5, Math.floor(box.width - 4))),
    box.y + jitter(4, Math.max(5, Math.floor(box.height - 4))),
    { steps: jitter(10, 25) }
  );
  await humanPause(100, 380);
  await page.mouse.down();
  await humanPause(40, 150);
  await page.mouse.up();
  await humanPause(500, 1300);
}

async function humanFill(locator, text) {
  await humanClick(locator);
  const page = locator.page();
  await page.keyboard.press("Control+A");
  await humanPause(80, 220);
  await page.keyboard.press("Backspace");
  for (const ch of text) {
    await page.keyboard.type(ch);
    await humanPause(80, 260);
  }
  await humanPause(300, 900);
}

function saveRows(rows) {
  fs.mkdirSync(path.dirname(OUT_XLSX), { recursive: true });
  const headers = [
    "\u673a\u6784\u7b80\u79f0",
    "\u673a\u6784\u4ee3\u7801",
    "\u673a\u6784\u540d\u79f0",
    "\u673a\u6784\u72b6\u6001",
    "\u673a\u6784\u6027\u8d28",
    "\u6210\u7acb\u5e74\u9650",
    "\u4e13\u5229\u4ee3\u7406\u5e08\u603b\u6570",
    "\u4fe1\u7528\u7b49\u7ea7",
    "\u59d3\u540d",
    "\u6267\u4e1a\u5907\u6848\u53f7",
    "\u6267\u4e1a\u5e74\u9650",
    "\u8d44\u683c\u8bc1\u53f7",
    "\u5907\u6ce8",
  ];
  const sheet = XLSX.utils.json_to_sheet(rows, { header: headers });
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, sheet, "Results");
  XLSX.writeFile(wb, OUT_XLSX);
}

function loadState() {
  if (!fs.existsSync(STATE_FILE)) return { done: {}, rows: [] };
  return JSON.parse(fs.readFileSync(STATE_FILE, "utf8"));
}

function saveState(state) {
  fs.writeFileSync(STATE_FILE, JSON.stringify(state, null, 2), "utf8");
  try {
    saveRows(state.rows);
  } catch (err) {
    log(`Excel 写入失败，已保存 state，稍后可重写 Excel: ${err.message}`);
  }
}

async function textOf(locator) {
  try {
    return (await locator.innerText({ timeout: 2500 })).replace(/\s+/g, " ").trim();
  } catch {
    return "";
  }
}

async function firstVisible(page, selectors) {
  for (const selector of selectors) {
    const loc = page.locator(selector).first();
    if ((await loc.count()) > 0 && (await loc.isVisible().catch(() => false))) return loc;
  }
  return null;
}

async function getSearchInput(page) {
  return firstVisible(page, [
    "input[type='text']",
    "input:not([type])",
    "input[type='search']",
    "textarea",
  ]);
}

async function getQueryButton(page) {
  return firstVisible(page, [
    "button:has-text('查询')",
    "input[type='button'][value='查询']",
    "input[type='submit'][value='查询']",
    "a:has-text('查询')",
  ]);
}

async function scrapeListRow(page) {
  await page.waitForTimeout(jitter(1200, 2600));
  const rows = page.locator("table tr");
  const count = await rows.count();
  for (let i = 1; i < count; i++) {
    const cells = rows.nth(i).locator("td");
    const cellCount = await cells.count();
    if (cellCount >= 7) {
      const values = [];
      for (let c = 0; c < Math.min(cellCount, 7); c++) {
        values.push((await cells.nth(c).innerText()).replace(/\s+/g, " ").trim());
      }
      if (values.join("").includes("暂无数据")) continue;
      return { row: rows.nth(i), values };
    }
  }
  return null;
}

async function openDetailFromRow(row) {
  const links = row.locator("a");
  if ((await links.count()) > 0) {
    await humanClick(links.first());
  } else {
    await humanClick(row);
  }
}

function parseAgencyInfoFromText(text) {
  const pick = (label) => {
    const re = new RegExp(`${label}\\s*[:：]?\\s*([^\\n\\r]+)`);
    const m = text.match(re);
    return m ? m[1].trim().split(/\s{2,}/)[0].trim() : "";
  };
  return {
    机构代码: pick("机构代码"),
    机构名称: pick("机构名称"),
    机构状态: pick("机构状态"),
    机构性质: pick("机构性质"),
    成立年限: pick("成立年限"),
    专利代理师总数: pick("专利代理师总数"),
    信用等级: pick("信用等级"),
  };
}

function parsePeopleFromText(text) {
  const people = [];
  const chunks = text.split(/(?=执业备案号\s*[:：])/g);
  for (const chunk of chunks) {
    if (!/执业备案号/.test(chunk) || !/资格证号/.test(chunk)) continue;
    const before = text.slice(Math.max(0, text.indexOf(chunk) - 80), text.indexOf(chunk));
    const nameMatch = before.match(/([\u4e00-\u9fa5]{2,4})\s*(?:合伙人|材料学|农业机械化|专利代理师)?\s*$/);
    const record = chunk.match(/执业备案号\s*[:：]?\s*([0-9.]+)/);
    const years = chunk.match(/执业年限\s*[:：]?\s*([0-9]+)/);
    const cert = chunk.match(/资格证号\s*[:：]?\s*([0-9]+)/);
    people.push({
      姓名: nameMatch ? nameMatch[1] : "",
      执业备案号: record ? record[1] : "",
      执业年限: years ? years[1] : "",
      资格证号: cert ? cert[1] : "",
    });
  }
  return people;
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

function parsePeopleFromAgentHtml(html) {
  const people = [];
  const liMatches = html.match(/<li\b[\s\S]*?<\/li>/gi) || [];
  for (const li of liMatches) {
    if (!/执业备案号|资格证号|name/i.test(li)) continue;
    const nameMatch = li.match(/<a[^>]*class=["'][^"']*name[^"']*["'][^>]*>([\s\S]*?)<\/a>/i);
    const dds = [...li.matchAll(/<dd[^>]*>([\s\S]*?)<\/dd>/gi)].map((m) => stripTags(m[1]));
    const name = nameMatch ? stripTags(nameMatch[1]) : "";
    const [record = "", years = "", cert = ""] = dds;
    if (name || record || years || cert) {
      people.push({
        姓名: name,
        执业备案号: record,
        执业年限: years,
        资格证号: cert,
      });
    }
  }
  return people;
}

async function fetchAgentsHtml(detailPage) {
  const resourceUrl = await detailPage.evaluate(() => {
    const resources = performance.getEntriesByType("resource").map((entry) => entry.name);
    return resources.find((url) => url.includes("txnQueryAgencyAgents.do")) || "";
  }).catch(() => "");
  if (!resourceUrl) return "";
  return detailPage.evaluate(async (url) => {
    const response = await fetch(url, { credentials: "include" });
    return response.text();
  }, resourceUrl).catch(() => "");
}

async function scrapeDetail(page, shortName, listValues) {
  await page.waitForLoadState("domcontentloaded", { timeout: 20000 }).catch(() => {});
  await page.waitForTimeout(jitter(1800, 3200));
  await page.evaluate(() => window.scrollTo(0, document.body.scrollHeight)).catch(() => {});
  await page.waitForTimeout(jitter(1200, 2400));
  const bodyText = await page.locator("body").innerText({ timeout: 10000 }).catch(() => "");
  const parsedAgency = parseAgencyInfoFromText(bodyText);
  const agency = {};
  if (listValues) {
    [
      agency.机构代码,
      agency.机构名称,
      agency.机构状态,
      agency.机构性质,
      agency.成立年限,
      agency.专利代理师总数,
      agency.信用等级,
    ] = listValues;
  }
  for (const key of ["机构代码", "机构名称", "机构状态", "机构性质", "成立年限", "专利代理师总数", "信用等级"]) {
    if (!agency[key]) agency[key] = parsedAgency[key] || "";
  }
  const agentHtml = await fetchAgentsHtml(page);
  const people = parsePeopleFromAgentHtml(agentHtml).length
    ? parsePeopleFromAgentHtml(agentHtml)
    : parsePeopleFromText(bodyText);
  if (people.length === 0) {
    return [{
      机构简称: shortName,
      ...agency,
      姓名: "",
      执业备案号: "",
      执业年限: "",
      资格证号: "",
      备注: "未在详情页文本中识别到人员名片，请查看截图复核",
    }];
  }
  return people.map((p) => ({
    机构简称: shortName,
    ...agency,
    ...p,
    备注: "",
  }));
}

async function ensureSearchPage(page) {
  if (!page.url().includes("txnqueryAgencyOrg.do")) {
    await page.goto(START_URL, { waitUntil: "domcontentloaded", timeout: 60000 });
  }
  await page.waitForTimeout(jitter(1600, 2800));
}

async function main() {
  fs.mkdirSync(SCREEN_DIR, { recursive: true });
  fs.writeFileSync(LOG_FILE, "", "utf8");
  const state = loadState();

  const endpoint = process.env.CDP_ENDPOINT || "http://127.0.0.1:9222";
  let browser;
  let context;
  try {
    browser = await chromium.connectOverCDP(endpoint, { timeout: 5000 });
    context = browser.contexts()[0];
    log(`已连接远程调试 Chrome: ${endpoint}`);
  } catch (err) {
    throw new Error(
      `没有连接到 ${endpoint}。请先关闭所有 Chrome，再运行 work\\start_chrome_for_cnipa.ps1；` +
      `看到 CNIPA 查询页正常打开后，再运行 node work\\cnipa_human_scraper.js。原始错误：${err.message}`
    );
  }

  let page = context.pages().find((p) => p.url().includes("ggfw.cnipa.gov.cn/poam")) || await context.newPage();
  page.setDefaultTimeout(15000);

  await ensureSearchPage(page);

  for (const shortName of TARGET_NAMES) {
    if (state.done[shortName]) {
      log(`跳过已完成: ${shortName}`);
      continue;
    }

    log(`开始查询: ${shortName}`);
    await humanMove(page);
    await ensureSearchPage(page);

    const input = await getSearchInput(page);
    const button = await getQueryButton(page);
    if (!input || !button) {
      await page.screenshot({ path: path.join(SCREEN_DIR, `${shortName}_no_controls.png`), fullPage: false });
      throw new Error(`没有找到查询输入框或按钮：${shortName}`);
    }

    await humanFill(input, shortName);
    await humanClick(button);
    await page.waitForLoadState("networkidle", { timeout: 15000 }).catch(() => {});
    await humanPause(1600, 3200);

    const result = await scrapeListRow(page);
    if (!result) {
      state.rows.push({
        机构简称: shortName,
        机构代码: "",
        机构名称: "",
        机构状态: "",
        机构性质: "",
        成立年限: "",
        专利代理师总数: "",
        信用等级: "",
        姓名: "",
        执业备案号: "",
        执业年限: "",
        资格证号: "",
        备注: "查询无结果或未识别到列表行",
      });
      state.done[shortName] = true;
      saveState(state);
      await page.screenshot({ path: path.join(SCREEN_DIR, `${shortName}_no_result.png`), fullPage: false });
      continue;
    }

    const oldPages = new Set(context.pages());
    await openDetailFromRow(result.row);
    await humanPause(1200, 2400);
    const newPage = context.pages().find((p) => !oldPages.has(p));
    const detailPage = newPage || page;
    await detailPage.bringToFront().catch(() => {});
    await detailPage.screenshot({ path: path.join(SCREEN_DIR, `${shortName}_detail.png`), fullPage: true }).catch(() => {});

    const rows = await scrapeDetail(detailPage, shortName, result.values);
    state.rows.push(...rows);
    state.done[shortName] = true;
    saveState(state);
    log(`完成: ${shortName}，写入 ${rows.length} 行`);

    if (detailPage !== page) {
      await detailPage.close().catch(() => {});
      await page.bringToFront().catch(() => {});
    } else {
      await page.goBack({ waitUntil: "domcontentloaded", timeout: 20000 }).catch(() => {});
    }
    await humanPause(1800, 4200);
  }

  saveState(state);
  log(`全部完成: ${OUT_XLSX}`);
  if (browser) await browser.close();
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
