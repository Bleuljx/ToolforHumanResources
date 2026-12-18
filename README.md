# 人力工具集成平台（salary-tool）

离线单文件网页工具，面向人力/薪酬场景，把多个 Excel VBA 宏工具改造为纯前端实现。**双击 `dist/人力工具集成平台.html` 即可使用，无需安装任何环境。**

## 功能模块

| 模块 | 说明 |
| --- | --- |
| 超7天未出勤 | 考勤统计结果 × 花名册 × 上期反馈，筛出无出勤天数 ≥ N 的员工，导出异常明细（支持反馈回导）；核算周期为自绘日期区间日历（方案 A，点整框弹日历，支持「按数据填」） |
| 考勤处理 | 四个上传框（外包 SHR / 机师岗 RM / 花名册 / 考勤统计结果）。SHR 导入时先清洗理论工时为 0 的行；打卡校准、迟到早退扣款重算，按蝶城输出外包/机师岗文件（两者均含「考勤差异明细」表）。配置区的核算时间默认本月 1 号至今天（自绘单排日期区间控件，点击整框弹出日历，含本月/上月快捷）。结果区四张卡：外包考勤结果、机师岗RM考勤结果、考勤统计结果、数据汇总；下方「在职无出勤人员明细 / 打卡项目与系统不一致 / 工时差异明细 / 统计结果在职未出勤明细」四个标签页统一分页、列宽随内容自适应。统计结果的在职未出勤按同蝶城 + 核算期在职过滤，支持按工号/姓名/岗位剔除；工时口径固定 8 小时/天（容差 2） |
| 花名册总览 | 首页。点左上角标题进入：在职 / 本月入职 / 本月离职、各调度中心在职人数条形图、信息异常明细（职位→工种、项目→组织多对一；共享支持中心无项目不算异常；买了保险但险种未含雇主责任险算异常；供应商/用工关系映射等）、五险核对名单（列出同时选了雇主责任险与五险的人，险种顺序不限，展示按标准顺序重排，20 条分页并可导出）；上传的花名册作为全局默认供其他模块复用。刷新后从会话紧凑数据直接还原、workbook 按需构建，首页只渲染一次，避免卡顿 |
| 薪资报送 | 算薪表 → 考勤报送 + 工资类目一键表 + 非循环项导入模板（含 662 项薪酬项目 E 列自动匹配）+ 宽表模式；导入模板/宽表的业务日期均为自绘单选日历（方案 A） |
| 文件重命名 | 按花名册批量重命名档案资料（9 个模块），自定义分段改名规则（工号-类型 固定尾段），自动按模块拆包 zip |

全工具日期选择统一用自绘日历组件 `src/dpicker.js`（方案 A 清新胶囊），页面已无浏览器原生 `input[type=date]`。

支持多文件多蝶城批处理、问题清单（xlsx 下载）、配置导出/导入（覆盖全部模块）、localStorage 记忆。

## 目录结构

```
salary-tool/
├── index.html          # GitHub Pages 直达入口（= dist 工具的副本，根目录必须有它，链接打开即是工具）
├── build.js            # 构建脚本：内联所有 JS/数据 → 单文件 HTML
├── src/
│   ├── index.html      # 界面骨架 + 样式
│   ├── core.js         # 薪资报送业务逻辑
│   ├── att-core.js     # 考勤处理业务逻辑
│   ├── idle-core.js    # 超7天未出勤业务逻辑
│   ├── ren-core.js     # 文件重命名业务逻辑
│   ├── *-app.js        # 各模块界面层
│   ├── xlsxw.js        # 自研 xlsx 写入器（样式/冻结/筛选/批注）
│   ├── zip.js          # 自研 zip 打包/解包（CompressionStream）
│   └── options.json    # 非循环项 662 项薪酬项目字典
├── vendor/xlsx.js      # SheetJS（读取 Excel 用）
├── dist/               # 构建产物（双击即用的单文件）
└── test/               # jsdom 端到端 + openpyxl 校验 + 假数据样本
```

## 构建与测试

```bash
# 构建单文件（需要 Node.js ≥ 18）
node build.js

# 测试：先生成假数据样本（需要 Python + openpyxl）
cd test
python make_sample.py && python make_att_sample.py && python make_idle_sample.py && python make_ren_sample.py && python make_wide_sample.py

# jsdom 端到端（需要 NODE_PATH 指向装了 jsdom 的 node_modules）
node ui.js && node ui_att.js && node ui_idle.js && node ui_ren.js && node ui_summary.js && node ui_wide.js

# openpyxl 导出校验
python verify_v14.py && python verify_att.py && python verify_wide.py
```

> test 目录中的 xlsx/zip 均为脚本生成的假数据（张三/李四/WY1001），不含任何真实员工信息。

## 使用

- **本地**：直接双击 `dist/人力工具集成平台.html`（推荐 Chrome / Edge），完全离线运行，数据不出本机。
- **在线**：本仓库已开启 GitHub Pages，访问 `https://<你的用户名>.github.io/ToolforHumanResources/` 即可直接使用（根目录 `index.html` 是直达入口）。工具本身仍在浏览器本地处理数据，不上传服务器。

首次使用请点左下角 **📖 用户手册**（点击会在新标签页打开独立教程页），内含四个模块的逐步操作指南和常见问题解答。

> 工具更新后：重新运行 `node build.js`，把生成的 `dist/人力工具集成平台.html` 同步覆盖到根目录 `index.html` 再提交即可。
