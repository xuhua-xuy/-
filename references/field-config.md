# Field Configuration

Default columns:

- 机构简称
- 机构代码
- 机构名称
- 机构状态
- 机构性质
- 成立年限
- 专利代理师总数
- 信用等级
- 姓名
- 执业备案号
- 执业年限
- 资格证号
- 备注

Supported output layouts:

- `agent_rows`: one Excel row per agent. Repeat agency fields on every row. This is the default.
- `agency_rows`: one Excel row per agency. Join agents into a single multiline cell or JSON-like text.
- `separate_sheets`: one sheet for agency summary and one sheet for agent cards.

Useful optional columns:

- 查询关键词
- 详情页URL
- 人员接口URL
- 截图路径
- 采集时间
- 复核状态
- 失败原因

Detail profile columns requested in the newer workflow:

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
- 姓名
- 执业备案号
- 执业年限
- 资格证号

When a detail-page field is blank, keep it blank. Do not let the next label become the value.

When users ask to customize the "界面" without specifying a UI technology, first customize Excel/review table columns. Build an actual local web UI only when explicitly requested.
