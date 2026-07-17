# CNIPA Agency Scraper

Codex skill and browser automation scripts for collecting public patent agency data from the CNIPA public service platform.

This skill supports scraping:

- Agency profile fields
- Agency status and credit information
- Agent card/personnel fields
- Excel exports with customizable columns

Target website:

https://ggfw.cnipa.gov.cn/poam/txnqueryAgencyOrg.do

## What It Collects

Default agency detail fields:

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

Then ask Codex naturally, for example:

```text
用 cnipa-agency-scraper 抓取这些代理机构信息，导出 Excel。
```

or:

```text
查询苏州铭恒、京智汇一、深川的机构详情和人员名片。
```

You can customize fields:

```text
只导出：名称、机构代码、联系电话、通讯地址、姓名、执业备案号。
```

## Browser Setup

The CNIPA site may reject ordinary HTTP clients with a 412 challenge, so the scripts use a real Chrome window with human-like browser actions.

Start Chrome with remote debugging:

```cmd
scripts\start_chrome_for_cnipa.cmd
```

Keep the Chrome window open, then run the scraper from a workspace copy of the scripts.

## Scripts

- `scripts/cnipa_human_scraper.js`  
  Main human-like scraper for agency list and agent cards.

- `scripts/cnipa_detail_profile_test.js`  
  Single-agency detail profile test script.

- `scripts/prepare_cnipa_requery.js`  
  Helper for removing old/corrected names from state before re-querying.

- `scripts/rewrite_excel_from_state.py`  
  Rebuilds an Excel workbook from scraper state.

- `scripts/start_chrome_for_cnipa.cmd`  
  Starts Chrome with remote debugging enabled.

## Notes

- Keep Excel files closed while scripts are writing them.
- If a workbook is locked, write a corrected output file with a new filename.
- For corrected agency names, remove old rows from state and re-run only the corrected names.
- Prefer one row per agent, repeating agency fields on each row.

