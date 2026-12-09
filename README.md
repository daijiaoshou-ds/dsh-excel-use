# Excel Use

把 xlsx 接成 [DeepSeek Harness](https://github.com/deepseek-ai/deepseek-harness) 的原生工具。
**十一个 `xl_*` 动词**：看图、取数、扫全表、写、重算、校验、查一个数落在哪。

只有一条核心约定：**工具不做结构识别**。

表头在第几行、哪块是合并、哪行是小计、哪列是公式——这些穷举不完，猜错一次就安静地
给你隔壁行的数。所以工具不猜：它把表格画成一张带行列标尺的图交给你看，把值精确地
取出来，把改动留痕，把公式送到真 Excel 里算完再回读。判断结构是模型的事。

这也是它跨行业还能用的原因：**吃数据形态，不吃业务语义**。

---

## 安装

```bash
git clone https://github.com/daijiaoshou-ds/dsh-excel-use.git
cd dsh-excel-use
python build_dist.py          # 生成 dist/dsh
```

然后在 DSH 会话里：

```
plugin_manager  action=install_bundle  target=<仓库>/dist/dsh
```

重启 DSH，十一个工具就在了，系统提示里还会挂一段工具说明。

依赖：Python 3.10+，`pip install openpyxl pillow`。
`xl_recalc` / `xl_convert` 需要一个真实的表格引擎（`Excel.Application`，Windows 上
Microsoft Excel 或 WPS 都行）；其余九个不碰 COM。

> 还没发 npm。等发上去之后就是一行 `install_bundle target=dsh-excel-use`，不用克隆。

---

## 十一个工具

| 工具 | 干什么 | 什么时候用 |
|---|---|---|
| `xl_sheets` | 盘点：有哪些表、多大、哪些隐藏 | **每次取数第一步**。真实工作簿常有 20~40 张表 |
| `xl_look` | 把区域画成带标尺的图，`whole=true` 出缩略图 | 定拓扑：表头在哪、哪块合并、哪行小计 |
| `xl_read` | 精确值 / 公式原文 / 列形态 / 表头列号 | 知道位置就读；不知道这列是什么就读 `as=profile` |
| `xl_sql` | 读进内存 SQL 库，一条 `SELECT` 扫全表 | 汇总、去重、找不匹配——**别用 `xl_read` 搬全表** |
| `xl_formulas` | 只列公式格 | 确认某列是不是活公式、插行有没有改坏引用 |
| `xl_find` | 找「这个数/这段字」落在哪几个格子 | 探针：不知道答案在哪张表时用。命中不等于对上 |
| `xl_align` | 多容器对齐诊断：还原列路径再两两比对 | N 张表结构对不齐时，别逐个打开猜 |
| `xl_write` | 改格、铺区域、插行/删行/删列、加表、合并、列宽 | 写入；插删行会连带撑开/收回合计区间 |
| `xl_recalc` | 用真 Excel 全量重算并落缓存值 | openpyxl 写完公式**没有结果**，不重算就是开环 |
| `xl_check` | 回读缓存值做断言 + 扫 `#N/A`/`#REF!` | 交付前最后一步，也让工具替你比跨文件相等 |
| `xl_convert` | `.xls` / `.xlsb` → `.xlsx` | 老格式先转，读取链路只认 OOXML |

五个工具接受 `targets` 数组（`xl_look`/`xl_read`/`xl_sql`/`xl_formulas`/`xl_recalc`）：
一次给多个目标，返回按序编号，某项失败不影响其余。

两个省事的起手式：

- **从零建一本多表工作簿**：`create=true`，`ops` 里每项写 `sheet` 就够了——写到哪张
  建哪张，不必先 `add_sheet`（要指定顺序时才用）。
- **版式复杂就先拿模板**：`file` 给模板、`out` 给成品、`ops` 只写值。合并、多级表头、
  字体、列宽都留在模板里，比一件件重建稳。

想了解每个工具**为什么长成这样、哪些事刻意不做**，看
[`docs/设计说明.md`](https://github.com/daijiaoshou-ds/dsh-excel-use/blob/main/docs/设计说明.md)。

---

## 一个例子

核对底稿和试算平衡表，七个科目对到分。做到第一个不对的：

```
预收款项  底稿 FE封面!I47 =   872,696.33
          TB  报出资!C57  = 1,065,702.05
          差 −193,005.72
```

`xl_find` 一次问「193,005.72 落在这堆工作簿的哪些格子里」，回来 7 处候选——都在
`本年调整分录` 和 `预收账款` 那几本里。**关键是它同时回答了「`报出资!C57` 那里没有」**：
报表是公式合出来的，这个数不在报表上，只出现在分录里。于是下一步不是"再查一遍报表"，
而是"去看那笔分录到底有没有进底稿"。

答案：TB 的调整含一笔「境内对越南子公司往来重分类」，底稿没含。
这就是工具该做的事——**不解释业务，但让"在/不在"变成一个能查的事实**。

完整记录（含 A/B 对比：同一任务，有工具 vs 没工具）见 [`examples/`](https://github.com/daijiaoshou-ds/dsh-excel-use/blob/main/examples/)。

---

## 实测：省的是动作数，不是理解力

两次真实任务，同样的题，一组有工具一组没有，量到"交付"那一刻：

![A/B 成本对比](https://raw.githubusercontent.com/daijiaoshou-ds/dsh-excel-use/main/docs/assets/ab-cost.svg)

| 任务 | 模型请求 | 工具调用 | 总 token | 倍数 |
|---|---:|---:|---:|---:|
| 核对 7 个科目 | 74 → 104 | 103 → 104 | 8.54M → 13.07M | **1.53×** |
| 搬运 1049 条往来 | 48 → 136 | 68 → 137 | 5.87M → 22.19M | **3.78×** |

机制很简单：**工具只在"一个动作能吃掉一批数据"的地方省钱**。搬运是 1049 行 × 18 列，
一次 `xl_write` 灌完，省下的是几十次读改；核对是七个点、每个点读一格，工具几乎不省，
只把"看结构"这件事从瞎猜变成看图。

所以这个项目的判断是：**AI 在 Excel 里的应用是有限的**——有限在它不会替你决定
"这张表在讲什么"，但在"看清、改对、证明改对了"这三件事上，它比人快一个量级。

详细的成本账（含缓存命中 98.9%、规格本身的 token 成本）见
[`docs/设计说明.md`](https://github.com/daijiaoshou-ds/dsh-excel-use/blob/main/docs/设计说明.md) 第 6 节。

---

## 仓库结构

**仓库根就是 npm 包根**——装插件、发 npm、从 GitHub 直装，指的都是这一层：

```
index.js              插件入口：注册工具、把图变成图片块
cordis.patch.yml      一行 patch，装的时候读它
package.json          npm 包描述（files 白名单决定发出去什么）
py/exceluse/
  toolset.py          单一真相：工具规格、文案、排版、错误话术都在这里
  kit.py              读写与留痕；插删行、合并、数组公式护栏
  viewport.py         自绘视窗（不开 Excel）
  sheetfast.py        自己的 OOXML 读取器（坏 autoFilter 也能读）
  render.py           带标尺的图
  exceld.py           常驻 Excel 后端（重算/转换）
  find.py             xl_find
docs/
  设计说明.md          每个决策的来由，以及刻意不做的事
examples/             两次真实任务的完整记录（有工具 vs 没工具）
```

仓库里**没有客户数据**。`examples/` 是脱敏后的执行记录（主体名换成甲公司/乙公司，
金额保留——没有真数字，"差 0"就是空话）。回归套件与测试夹具留在开发侧，不随插件发布。

---

## 边界

这几件是明确不做的，不是没做完：

- **不做表头识别、不做合并块识别、不做科目映射。** 一旦内置业务规则，它就只对一个行业好使。
- **不替你判断"结构对不对"。** 图会骗人（列宽不够时数字变成 `###`，单元格被挡住），
  所以有 `xl_check` 的列宽溢出检查、`xl_look` 的坐标对照。
- **重算只走真引擎。** 自己实现公式求值等于再造一个 Excel，且会安静地算错。
  代价是需要 Excel/WPS，且大工作簿重算可能几十秒。
- **不发布 MCP 版。** 代码在仓库里（同一套 `py/exceluse`，只换传输层），
  但这次只发 DSH 插件。

---

## 许可

MIT。见 [LICENSE](LICENSE)。
