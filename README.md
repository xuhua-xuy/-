# CNIPA Agency Scraper

Codex skill and browser automation toolkit for collecting public patent agency data from the CNIPA public service platform.

Target website:

https://ggfw.cnipa.gov.cn/poam/txnqueryAgencyOrg.do

## Features

- Query patent agencies by short name, full name, or institution code.
- Collect agency profile fields from the agency detail page.
- Collect agent card data from the personnel card interface.
- Export structured Excel files.
- Support corrected/re-query workflows.
- Support custom output columns and review fields.

## Default Fields

Agency profile fields:

- 名称
- 机构代码
- 电子邮箱
- 联系电话
- 机构网址
- 邮政编码
- 执行事务合伙人
- 机构类型
- 通讯地址
- 代理机构状态
- 代理机构成立年限
- 信用等级

Agent card fields:

- 姓名
- 执业备案号
- 执业年限
- 资格证号

## How To Use In Codex

Install or copy this folder into:

```text
%USERPROFILE%\.codex\skills\cnipa-agency-scraper
```

Then ask Codex naturally:

```text
用 cnipa-agency-scraper 抓取这些代理机构信息，导出 Excel。
```

Example request:

```text
查询清亦华的机构详情和人员名片，字段使用默认机构详情维度。
```

Custom field request:

```text
只导出：名称、机构代码、联系电话、通讯地址、姓名、执业备案号。
```

## Browser Setup

The CNIPA site may reject ordinary HTTP clients with a 412 challenge. This skill uses a real Chrome window and human-like browser actions.

Install dependencies:

```cmd
npm install
```

Start Chrome with remote debugging:

```cmd
scripts\start_chrome_for_cnipa.cmd
```

Keep the Chrome window open, then run the scraper from a workspace copy of the scripts.

## Parameterized CLI

Use the new CLI script for repeatable runs:

```cmd
node scripts\cnipa_cli_scraper.js --input examples\agencies.txt --fields config\fields.detail.json --output outputs\cnipa-results.xlsx
```

Or pass keywords directly:

```cmd
node scripts\cnipa_cli_scraper.js --targets 清亦华 --output outputs\qingyihua.xlsx
```

Useful options:

| Option | Purpose |
|---|---|
| `--input` | Text file with one agency keyword per line. |
| `--targets` | Comma-separated agency keywords. |
| `--fields` | JSON column configuration file. |
| `--output` | Excel output path. |
| `--failureOutput` | Excel failure report path. |
| `--state` | Resume state JSON path. |
| `--endpoint` | Chrome remote debugging endpoint. Defaults to `http://127.0.0.1:9222`. |
| `--force` | Re-query targets even if state says they are done. |

## Input Template

Example input file:

```text
# examples/agencies.txt
清亦华
```

Blank lines and comment lines beginning with `#` are ignored.

## Field Configuration

The default detailed field config is:

```text
config/fields.detail.json
```

For a smaller export, use:

```text
config/fields.summary.json
```

You can create a custom JSON file:

```json
{
  "columns": ["名称", "机构代码", "联系电话", "通讯地址", "姓名", "执业备案号"]
}
```

Then run:

```cmd
node scripts\cnipa_cli_scraper.js --targets 清亦华 --fields config\my-fields.json --output outputs\custom.xlsx
```

## Failure Report

When an agency cannot be queried or parsed, the CLI records:

- 查询关键词
- 失败原因
- 采集时间

By default, failures are written next to the main output as:

```text
*-failures.xlsx
```

## Demo Operation Record

Demo institution: `清亦华`

The demo run queried `清亦华` and resolved it to:

```text
北京清亦华知识产权代理事务所（普通合伙）
```

Collected agency profile:

| Field | Value |
|---|---|
| 名称 | 北京清亦华知识产权代理事务所（普通合伙） |
| 机构代码 | 11201 |
| 电子邮箱 | mail@thuip.cn |
| 联系电话 | 010-62792171 |
| 机构网址 | http://www.thuip.com/ |
| 邮政编码 | 100084 |
| 执行事务合伙人 | 宋合成 |
| 机构类型 | 合伙制 |
| 通讯地址 | 北京市海淀区悦秀路99号4层2单元417 |
| 代理机构状态 | 正常 |
| 代理机构成立年限 | 25 |
| 信用等级 | A |

Collected result:

```text
12 agent-card rows exported.
```

## Screenshot Process

1. Open the CNIPA agency query page.

![Search page](assets/screenshots/01-search-page.png)

2. Enter the query keyword `清亦华`.

![Keyword entered](assets/screenshots/02-keyword-entered.png)

3. Read the agency list result.

![Query result](assets/screenshots/03-query-result.png)

4. Open the agency detail page.

![Detail page](assets/screenshots/04-detail-page.png)

5. Scroll to and parse the agent card area.

![Agent cards](assets/screenshots/05-agent-cards.png)

## Production Process

The scraper follows this production flow:

1. Start Chrome with remote debugging enabled.
2. Navigate to the CNIPA patent agency public query page.
3. Type the agency keyword with human-like delays.
4. Click the query button and wait for visible result text.
5. Read the first valid agency result row.
6. Open the agency detail page.
7. Parse agency profile fields from detail-page text.
8. Find the observed `txnQueryAgencyAgents.do` resource URL.
9. Fetch the agent-card HTML from within the browser page context.
10. Parse each `.person-list li` card.
11. Export one Excel row per agent, repeating the agency fields.
12. Save state after each agency so interrupted runs can resume.

## Output

Demo output file:

```text
assets/qingyihua-demo-output.xlsx
```

Main scripts can write project output files to a workspace `outputs/` folder.

## Scripts

- `scripts/cnipa_cli_scraper.js`  
  Parameterized CLI scraper. Recommended for normal use.

- `scripts/cnipa_human_scraper.js`  
  Original human-like scraper for agency list and agent cards.

- `scripts/cnipa_detail_profile_test.js`  
  Single-agency detail profile test script.

- `scripts/capture_qingyihua_demo.js`  
  Demo script that captures screenshots and exports the `清亦华` sample workbook.

- `scripts/prepare_cnipa_requery.js`  
  Helper for removing old/corrected names from state before re-querying.

- `scripts/rewrite_excel_from_state.py`  
  Rebuilds an Excel workbook from scraper state.

- `scripts/start_chrome_for_cnipa.cmd`  
  Starts Chrome with remote debugging enabled.

## Conclusion

The skill can collect the requested agency detail dimensions and agent card fields from CNIPA using a real-browser workflow. The `清亦华` demo confirms that profile fields, personnel card rows, screenshots, and Excel output can be generated in one repeatable process.

## Notes

- Keep Excel files closed while scripts are writing them.
- If a workbook is locked, write a corrected output file with a new filename.
- For corrected agency names, remove old rows from state and re-run only the corrected names.
- Prefer one row per agent, repeating agency fields on each row.
- Use the tool only for public information and avoid high-frequency bulk requests. Respect the target site's terms and stability.
