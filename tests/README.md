# tests/

13 套回归 + 几支基准 + 夹具生成器。**不是 pytest**，就是能直接跑的脚本——每支自己打印
`结果：N 通过 / M 失败`，退出码非零即失败。

```bash
python tests/run_all.py          # 造夹具 → 跑全部 → 一张表
python tests/run_all.py reader   # 只跑名字里含 reader 的
```

## 夹具是现造的，不在库里

仓库里没有现成的 xlsx（除了两本搬运夹具）。跑之前自动造：

- `make_fixtures.py` → `fixtures/示例_乱表.xlsx`（标题合并、表头下空行、小计穿插、
  姓名跨行、数字存成文本、删除线、部分期末是公式的"人的鬼画符"）+
  `fixtures/测试.xlsx`（两页、尺寸不同，验多表枚举与边界）
- `make_big.py 50000` → `fixtures/大表_5万.xlsx`（2.6 MB，约 3 秒）

`fixtures/搬运_A_科目余额表.xlsx` / `搬运_B_应收明细底稿.xlsx` 是入库的：它们是
`verify_transfer` 的**输入样例**，容器不同（列名、列数、行数都不够），造不出来就别造。

## 各套件验什么

| 套件 | 验的是 |
|---|---|
| `verify_align` | 列路径对齐：两列都叫「1年以内」但分属期初/期末，能不能分开 |
| `verify_check` | 断言回读、错误令牌扫描、列宽溢出（图上会变 `###` 那种） |
| `verify_contract` | 读写契约：插删行撑开/收回合计区间、样式与公式继承、数组公式护栏 |
| `verify_generic` | 通用性护栏：实现里不许出现固定表头行号、科目名、业务字段名 |
| `verify_headers` | 表头摊平：多层表头还原成列路径、表头行数自动探测 |
| `verify_new_tools` | 新工具的边界：`xl_find` 批量与上限、从零建表、重算到副本 |
| `verify_reader` | 自研 OOXML 读取器 vs openpyxl 逐格对拍（值 / 行高 / 列宽 / 合并） |
| `verify_sql` | SQL 层：重名列、`_col_<字母>` 锁列、空表、中文列名 |
| `verify_texts` | 工具清单 / 系统提示 / README 里提到的工具，必须真的存在 |
| `verify_transfer` | 搬运闭环：插行 → 继承 → 搬数 → 跨表核对 |
| `verify_values_file` | 批量灌值：csv / tsv / json、编码、体积、末格 |
| `verify_workbubby_fixes` | 真实使用反馈里的七个坑，每个都钉一条 |
| `verify_write_ops` | `xl_write` 的 20 个操作字段，逐个验语义 |

`build_dist.py --verify` 会顺手跑其中五支（文本 / 写入 / 表头 / 通用性 / 核对），
另外自己再验 6 条：两个前端工具集一致、instructions 逐字一致、版本号两处一致等。

## 基准

| 脚本 | 出什么数 |
|---|---|
| `bench_find.py` | `xl_find` 批量 vs 逐个：7 个值 4.4s vs 31s |
| `bench_find_limit.py` | 50 个文本查询还快不快、超了会不会挡 |
| `bench_big.py` | 5 万行全表扫描 / SQL 的耗时 |
| `probe_excel_text.py --check` | 数字格式渲染的离线预言机（`numfmt_oracle.json`，20/20） |
| `session_cut.mjs` | 从会话日志量"到交付那一刻"的 token（A/B 数字就是它量的） |
| `make_ab_chart.py` | 把 A/B 数字画成 `docs/assets/ab-cost.svg` |

基准脚本要一个语料目录（一堆真实工作簿），用环境变量指过去：
`EXCELUSE_CORPUS=/path/to/xlsx python tests/bench_find.py`。

## 一个 Windows 上的坑

临时文件删不掉是常态：WPS / 云同步会抓刚生成的 xlsx 做缩略图，句柄不在我们手上，
进程退了也还在。所以涉及清理的地方都是"尽力删，删不掉不失败"——
测试不该因为别人的文件锁当场死掉。
