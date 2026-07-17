---
name: cnipa-agency-scraper
description: Scrape Chinese CNIPA/国家知识产权公共服务平台 patent agency public data, including 专利代理机构信息公示, agency profile fields, and 人员名片 agent card fields into Excel. Use when the user asks to query CNIPA patent agencies by short names, custom keywords, institution codes, or corrected names; needs agency code/name/status/type/years/agent count/credit level; needs agent name, practice filing number, practice years, and qualification number; wants human-like browser operation, re-querying selected agencies, or custom export/display fields.
---

# CNIPA Agency Scraper

Use this skill for CNIPA patent agency public information scraping. Prefer the bundled scripts over rewriting automation code.

Prefer `scripts/cnipa_cli_scraper.js` for new runs. It supports `--input`, `--targets`, `--fields`, `--output`, `--failureOutput`, `--state`, `--endpoint`, and `--force`.

## Core Workflow

1. Create or update a workspace copy of the scripts from `scripts/`.
2. Start a real Chrome window with remote debugging on `127.0.0.1:9222`.
   - Use an isolated `--user-data-dir` when ordinary Chrome is already open.
   - Open `https://ggfw.cnipa.gov.cn/poam/txnqueryAgencyOrg.do`.
   - Wait until the real page title shows `知识产权代理管理系统`.
3. Run the scraper with a comma-separated target list.
4. Save intermediate state after every agency, then write Excel from state.
5. If the Excel file is open/locked, write a corrected file with a new name instead of failing the task.

## Data Strategy

- Query the public list page by agency short name or keyword.
- Use the list row as the authoritative source for:
  - `机构代码`
  - `机构名称`
  - `机构状态`
  - `机构性质`
  - `成立年限`
  - `专利代理师总数`
  - `信用等级`
- Open the first matching detail row unless the user asks to disambiguate.
- On the detail page, find the observed `txnQueryAgencyAgents.do` resource URL from `performance.getEntriesByType("resource")`.
- Fetch that URL from within the page context with `credentials: "include"`.
- Parse `.person-list li` cards for:
  - `姓名`
  - `执业备案号`
  - `执业年限`
  - `资格证号`

Do not rely on OCR unless browser DOM/fetch methods fail. CNIPA may return a 412 challenge to non-browser clients, so ordinary `Invoke-WebRequest`/`fetch` from Node outside the page is usually unreliable.

## Human-Like Operation

Use real browser actions for page search:

- Randomized mouse movement before clicking.
- Click within element bounding boxes rather than fixed coordinates.
- Clear inputs with `Control+A` and `Backspace`.
- Type text character by character with randomized pauses.
- Pause between searches and page transitions.

Avoid aggressive parallel requests. This site is fragile and may trigger anti-automation behavior.

## Custom Fields And UI/Excel Display

The user can customize visible/exported fields. Ask for or infer:

- `queryFields`: how to identify agencies, such as short name, full name, or institution code.
- `agencyFields`: desired agency columns.
- `agentFields`: desired personnel/card columns.
- `extraFields`: notes, search keyword, detail URL, screenshot path, or failure reason.
- `outputMode`: one row per agent, one row per agency with agents joined, or separate sheets.

Default Excel columns:

`机构简称, 机构代码, 机构名称, 机构状态, 机构性质, 成立年限, 专利代理师总数, 信用等级, 姓名, 执业备案号, 执业年限, 资格证号, 备注`

For full agency profile exports, support:

`名称, 机构代码, 电子邮箱, 联系电话, 机构网址, 邮政编码, 执行事务合伙人, 机构类型, 通讯地址, 代理机构状态, 代理机构成立年限, 信用等级, 姓名, 执业备案号, 执业年限, 资格证号`

Parse these from the detail page text. If a field is blank on the site, keep it blank rather than consuming the next label.

If the user asks "界面上显示的信息", interpret it as configurable output columns or an optional local review table. Build a small HTML/Flask/React review UI only if they explicitly want an interactive interface; otherwise customize Excel columns.

## Corrections And Re-querying

For corrections like "京智汇是京智汇一" or "深圳是深川":

1. Remove old rows matching the incorrect short name from state.
2. Clear `done` flags for old and new names.
3. Run only corrected names via `CNIPA_TARGETS`.
4. Rewrite Excel from state.
5. Report which old names were removed and how many rows each corrected name produced.

Keep state files so interrupted runs can resume.

## Validation

After a run, inspect:

- number of unique short names processed
- total row count
- rows with blank `姓名`
- rows with non-empty `备注`
- whether corrected old names still appear

Always mention unresolved rows and whether they were "查询无结果" or "机构有信息但人员名片未识别".

## CLI Pattern

Use:

```cmd
node scripts\cnipa_cli_scraper.js --input examples\agencies.txt --fields config\fields.detail.json --output outputs\cnipa-results.xlsx
```

Use `--targets 清亦华` for a one-off query. Use `--force` when re-querying corrected names. Save failures with the default `*-failures.xlsx` output or an explicit `--failureOutput`.
