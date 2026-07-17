const fs = require("fs");
const path = require("path");

const statePath = path.resolve(__dirname, "cnipa_human_state.json");
const state = fs.existsSync(statePath)
  ? JSON.parse(fs.readFileSync(statePath, "utf8"))
  : { done: {}, rows: [] };

const oldNames = ["京智汇", "合肥四阅", "深圳", "江苏蓝松", "苏州烯恒"];
const newNames = ["京智汇一", "合肥四阅", "深川", "江苏盛松", "苏州铭恒"];

state.rows = state.rows.filter((row) => !oldNames.includes(row["机构简称"]));
for (const name of oldNames) delete state.done[name];
for (const name of newNames) delete state.done[name];

fs.writeFileSync(statePath, JSON.stringify(state, null, 2), "utf8");
console.log(`removed old rows for: ${oldNames.join(", ")}`);
console.log(`ready to query: ${newNames.join(", ")}`);
