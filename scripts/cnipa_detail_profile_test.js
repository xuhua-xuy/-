const fs = require("fs");
const path = require("path");
const { chromium } = require("playwright");
const XLSX = require("xlsx");

const TARGET = process.env.CNIPA_TARGET || "苏州铭恒";
const OUT = path.resolve(__dirname, "../outputs/CNIPA_detail_dimension_test_suzhou_mingheng.xlsx");
const START_URL = "https://ggfw.cnipa.gov.cn/poam/txnqueryAgencyOrg.do";

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
const rand = (min, max) => Math.floor(min + Math.random() * (max - min + 1));

async function pause(min = 300, max = 900) {
  await sleep(rand(min, max));
}

async function humanClick(locator) {
  const box = await locator.boundingBox();
  if (!box) throw new Error("element is not visible");
  const page = locator.page();
  await page.mouse.move(box.x + box.width / 2 + rand(-5, 5), box.y + box.height / 2 + rand(-3, 3), {
    steps: rand(8, 18),
  });
  await pause(100, 300);
  await page.mouse.down();
  await pause(40, 120);
  await page.mouse.up();
  await pause(600, 1400);
}

async function humanFill(locator, text) {
  await humanClick(locator);
  const page = locator.page();
  await page.keyboard.press("Control+A");
  await pause(80, 160);
  await page.keyboard.press("Backspace");
  for (const ch of text) {
    await page.keyboard.type(ch);
    await pause(70, 190);
  }
}

function clean(s) {
  return (s || "").replace(/\s+/g, " ").trim();
}

function textLines(text) {
  return text.split(/\r?\n/).map(clean).filter(Boolean);
}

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

function valueAfterLabel(lines, label) {
  const idx = lines.findIndex((line) => line === label || line === `${label}：` || line === `${label}:`);
  if (idx >= 0) {
    const next = lines[idx + 1] || "";
    const normalized = next.replace(/[：:]$/, "");
    return DETAIL_LABELS.has(normalized) ? "" : next;
  }
  const inline = lines.find((line) => line.startsWith(`${label}：`) || line.startsWith(`${label}:`));
  return inline ? inline.replace(new RegExp(`^${label}[：:]\\s*`), "").trim() : "";
}

function valueAfterBareLabel(lines, label) {
  const idx = lines.findIndex((line) => line === label);
  if (idx >= 0) return lines[idx + 1] || "";
  return valueAfterLabel(lines, label);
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
  const liMatches = html.match(/<li\b[\s\S]*?<\/li>/gi) || [];
  for (const li of liMatches) {
    if (!/执业备案号|资格证号|name/i.test(li)) continue;
    const nameMatch = li.match(/<a[^>]*class=["'][^"']*name[^"']*["'][^>]*>([\s\S]*?)<\/a>/i);
    const dds = [...li.matchAll(/<dd[^>]*>([\s\S]*?)<\/dd>/gi)].map((m) => stripTags(m[1]));
    const person = {
      姓名: nameMatch ? stripTags(nameMatch[1]) : "",
      执业备案号: dds[0] || "",
      执业年限: dds[1] || "",
      资格证号: dds[2] || "",
    };
    if (person.姓名 || person.执业备案号 || person.资格证号) people.push(person);
  }
  return people;
}

async function getAgentsHtml(detailPage) {
  await detailPage.waitForTimeout(1500);
  const url = await detailPage
    .evaluate(() => {
      const entries = performance.getEntriesByType("resource").map((entry) => entry.name);
      return entries.find((name) => name.includes("txnQueryAgencyAgents.do")) || "";
    })
    .catch(() => "");
  if (!url) return { url: "", html: "" };
  const html = await detailPage.evaluate(async (resourceUrl) => {
    const response = await fetch(resourceUrl, { credentials: "include" });
    return response.text();
  }, url);
  return { url, html };
}

async function main() {
  const browser = await chromium.connectOverCDP("http://127.0.0.1:9222");
  const context = browser.contexts()[0];
  let page = context.pages().find((p) => p.url().includes("ggfw.cnipa.gov.cn/poam")) || (await context.newPage());
  await page.bringToFront();
  if (!page.url().includes("txnqueryAgencyOrg.do")) {
    await page.goto(START_URL, { waitUntil: "domcontentloaded", timeout: 60000 });
  }

  const input = page.locator("input[type='text'], input:not([type])").first();
  const button = page.locator("button:has-text('查询'), input[value='查询'], a:has-text('查询')").first();
  await humanFill(input, TARGET);
  await humanClick(button);
  await page.waitForLoadState("networkidle", { timeout: 15000 }).catch(() => {});
  await page.waitForFunction(
    (target) => document.body && document.body.innerText.includes(target),
    TARGET,
    { timeout: 20000 }
  ).catch(() => {});
  await pause(1200, 2400);

  const rows = page.locator("table tr");
  let selected = null;
  let listValues = null;
  for (let i = 1; i < await rows.count(); i++) {
    const cells = rows.nth(i).locator("td");
    if (await cells.count() >= 7) {
      const values = [];
      for (let c = 0; c < 7; c++) values.push(clean(await cells.nth(c).innerText()));
      if (!values.join("").includes("暂无数据")) {
        selected = rows.nth(i);
        listValues = values;
        break;
      }
    }
  }
  if (!selected) throw new Error(`未查询到机构：${TARGET}`);

  const oldPages = new Set(context.pages());
  const link = selected.locator("a").first();
  if (await link.count()) await humanClick(link);
  else await humanClick(selected);
  await pause(1500, 2800);

  const detailPage = context.pages().find((p) => !oldPages.has(p)) || page;
  await detailPage.bringToFront();
  await detailPage.waitForLoadState("domcontentloaded", { timeout: 20000 }).catch(() => {});
  await detailPage.evaluate(() => window.scrollTo(0, document.body.scrollHeight)).catch(() => {});
  await pause(1200, 2200);

  const body = await detailPage.locator("body").innerText({ timeout: 15000 });
  const lines = textLines(body);
  const agency = {
    名称: listValues?.[1] || valueAfterBareLabel(lines, "知识产权代理管理系统-专利代理机构信息"),
    机构代码: valueAfterLabel(lines, "机构代码") || listValues?.[0] || "",
    电子邮箱: valueAfterLabel(lines, "电子邮箱"),
    联系电话: valueAfterLabel(lines, "联系电话"),
    机构网址: valueAfterLabel(lines, "机构网址"),
    邮政编码: valueAfterLabel(lines, "邮政编码"),
    执行事务合伙人: valueAfterLabel(lines, "执行事务合伙人"),
    机构类型: valueAfterLabel(lines, "机构类型") || listValues?.[3] || "",
    通讯地址: valueAfterLabel(lines, "通讯地址"),
    代理机构状态: valueAfterBareLabel(lines, "代理机构状态") || listValues?.[2] || "",
    代理机构成立年限: valueAfterBareLabel(lines, "代理机构成立年限") || listValues?.[4] || "",
    信用等级: valueAfterBareLabel(lines, "信用等级") || listValues?.[6] || "",
  };

  const { url: agentsUrl, html } = await getAgentsHtml(detailPage);
  const people = parsePeople(html);
  const outputRows = (people.length ? people : [{}]).map((person) => ({
    ...agency,
    姓名: person.姓名 || "",
    执业备案号: person.执业备案号 || "",
    执业年限: person.执业年限 || "",
    资格证号: person.资格证号 || "",
    人员接口URL: agentsUrl,
  }));

  fs.mkdirSync(path.dirname(OUT), { recursive: true });
  const ws = XLSX.utils.json_to_sheet(outputRows, {
    header: [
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
      "人员接口URL",
    ],
  });
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "苏州铭恒测试");
  XLSX.writeFile(wb, OUT);
  console.log(JSON.stringify({ out: OUT, agency, peopleCount: people.length, firstPeople: people.slice(0, 3) }, null, 2));
  await browser.close();
}

main().catch((error) => {
  console.error(error);
  process.exit(1);
});
