# Project Oasis · 矿业与新能源项目投融资

一套从实物产量推到股东现金流的中文建模工具。用铜矿、光伏和绿氢三个案例，练习把工程条件、商业合同和贷款条款放在同一张时间轴上，判断项目在什么条件下值得投资。

**[打开互动网站](https://qinmengmiao.github.io/project-oasis/)**　·　[在线跟练视频](https://qinmengmiao.github.io/project-oasis/cases/project-oasis/tutorial/Project%20Oasis_%E8%A7%86%E9%A2%91%E7%9B%AE%E5%BD%95%E4%B8%8E%E5%85%AC%E5%BC%8F.html)　·　[下载完整项目 ZIP](https://github.com/qinmengmiao/project-oasis/archive/refs/heads/main.zip)

[原题与视频教程](cases/project-oasis/README.md)　·　[绿氢项目提交格式参考版](cases/project-oasis/submission/README.md)　·　[建模 Skill](skills/project-finance-case/SKILL.md)　·　[项目看板](https://github.com/users/qinmengmiao/projects/2)

下载并解压后，用浏览器打开根目录的 [index.html](index.html)，切换三个行业的九种情景。可直接阅读和播放，无需安装 Python。GitHub 文件预览会显示 HTML 源码，互动功能请在解压后的网页中使用。

## 选一个问题开始

| 业务问题 | 可修改的模型 | 输入与结果 |
| --- | --- | --- |
| 铜矿品位从 0.80% 降到 0.68%，还能覆盖贷款吗？ | [铜矿 Excel](examples/results/copper.xlsx) | [输入](examples/copper.json) · [情景对比](examples/results/copper.csv) |
| 光伏项目的限电与回款延迟，哪一项更影响首年偿债？ | [光伏 Excel](examples/results/solar.xlsx) | [输入](examples/solar.json) · [情景对比](examples/results/solar.csv) |
| 光伏发电总量相同，为什么制氢项目可能还不上债？ | [绿氢六表模型](cases/project-oasis/Project%20Oasis.xlsx) | [原题](cases/project-oasis/source/Project%20Oasis%20-%20Original%20Brief.pdf) · [情景对比](cases/project-oasis/summary.csv) |

### 复算基准

| 行业 | 年销量 | 项目 IRR | 股东 IRR | 最低 DSCR | 最值得核实的假设 |
| --- | ---: | ---: | ---: | ---: | --- |
| 铜矿 | 13,824 计价金属吨 | 14.82% | 21.46% | 1.46× | 入选品位与可采储量 |
| 光伏 | 149,550.72 MWh | 9.35% | 13.16% | 1.09× | 限电和购电方付款进度 |
| 绿氢年度上限 | 约 637.1 万 kg | 24.40% | 51.53% | 2.07× | 逐小时电力匹配和电解槽容量 |

铜矿和光伏是虚构教学例子。绿氢的年度上限假设全部年发电量都可利用。每天集中发电 9.6 小时的压力情景下，最低 DSCR 降至 0.94×，首年需补资约 49.9 万美元。1.00× 只意味着当期现金刚好覆盖本息，实际约束需参照融资文件。

## 按自己的方式使用

**跟着 Excel 练习**　打开 [视频目录与公式](cases/project-oasis/tutorial/Project%20Oasis_视频目录与公式.html) 和 [中文讲解工作簿](cases/project-oasis/tutorial/Project%20Oasis_中文逐步讲解.xlsx)。教程共 10 章、55 步。保留同级的 [中文视频](cases/project-oasis/tutorial/Project%20Oasis_Excel中文跟练.mp4)。从第 11 分 03 秒开始，可以看到 CFADS 到股东现金流的逐格计算。

**复用 Skill**　将 [project-finance-case](skills/project-finance-case/) 整个目录复制到自己的 Codex 技能目录，例如 Windows 的 `%USERPROFILE%\.codex\skills\` 下。保留脚本和参考材料。可用以下请求开始练习。

> 用 $project-finance-case 分析这份铜矿可研摘要。先标注输入来源和缺口，复核年产计价铜，再比较品位和铜价下行对最低 DSCR 的影响，列出改变投资结论的条件。

**运行代码**　使用 Python 3.10 或更高版本，从仓库根目录执行。每次指定一个空目录，避免覆盖已有结果。

```bash
python skills/project-finance-case/scripts/run_case.py examples/copper.json --out build/copper
python skills/project-finance-case/scripts/run_case.py examples/solar.json --out build/solar
python skills/project-finance-case/scripts/run_case.py cases/project-oasis/oasis.json --out build/oasis
python -m unittest discover -s tests -v
```

标准库即可输出年度 CSV、跨情景的 `summary.csv` 和含物料平衡、现金流、校验结果的 `audit.json`。若环境已有 [XlsxWriter](requirements.txt)，在建模命令末尾追加 `--xlsx` 可生成带公式的黑白工作簿。各情景会生成独立文件，工作表为 Summary、Inputs 和 Annual。调整品位、利用率或年限后需重新运行脚本。

## 模型边界和资料

- [矿业物料平衡和计价](skills/project-finance-case/references/mining.md) · [新能源计量与小时匹配](skills/project-finance-case/references/renewables.md) · [字段、单位与计算方法](skills/project-finance-case/references/input.md)
- 通用模板采用第 0 年一次投资、定量定价、等额本金、期初计息、应收账款末年回收。金额以原币计，比例采用小数。绿氢六表工作簿另以百万美元展示。
- 矿山年度排产、闭矿复垦、发电衰减、储能调度和多阶段融资需按项目扩展。工作簿通过内部检查不等于已验证现场条件。
- 案例原题与作者制作的练习材料分开存放。原题权利归原权利人，学习者应遵循出题方的独立完成要求。
