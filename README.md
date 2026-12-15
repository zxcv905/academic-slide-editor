# 学术 PPT 生成与编辑 · 3.0

论文修订经常只改一个数字。图表、工作簿和讲稿若没有同步，下一位作者打开数据表就会看到旧值。

入口 SKILL.md。依赖为 Python 3.10+、python-pptx（本机 1.0.2）、lxml、Pillow、XlsxWriter，推荐 jsonschema。Linux 使用现有 LibreOffice/soffice 和 Poppler 的 pdftoppm、pdftotext。Windows 仅在本地可信自建文件上可显式设置 P2_POWERPOINT=1 并使用现有 PowerPoint 与 pywin32。按运行环境探测，不安装、不联机。字体以实际渲染为准。

## 最小示例

examples 是纯文本合成例，包含输入、计划和任务说明。仅供开发，不能作为正式结果。进入包根目录，在可写的临时工作区设定互相独立的 W 和 O。下例使用相对路径，仅适用于可写的解压副本。

```sh
python run.py prepare --case examples/case.json --work W --out O
python run.py build --case examples/case.json --work W --out O --ir examples/ir.json
# 阅读成品并按 SKILL.md 的第 5 步填写 W/review.json
python run.py verify --case examples/case.json --work W --out O --review W/review.json
```

示意产物为 O/deck.pptx、deck.pdf、deck-pages/、deck-contact.png、result.json，以及核验记录。运行结果以当次日志为准。生成后先保留 incomplete。verify 通过才可标为 complete，退出 1 为仍未完成，退出 2 见 diagnostics.json。给不同版本指定不同输出目录。无法读取外链、宏、无法确定的引文、导出工具不足或复杂 Office 对象时保留原始文件，说明缺口。校验只证明被检查的项目，最终还需逐页核对。

## 开发验证

重排过的合成稿中，显示第 1 页实际对应 slide2.xml。按新版数据更新南侧 15 至 18 ms，同时修订讲稿和富文本标题。北侧保留 12，46 个非目标部件逐字节一致。错误旧值、错误目标格和仅改缓存的副本均已检出。

### V2 与 V3 的本地模块对照

相同的错误系列名和正确目标格组合下，V2 仍会修改图表。V3 在写入前停止。另测两页均无备注的起始稿，能按放映顺序新增两页备注。

上述记录是自建材料的本地开发验证。未使用官方案例或未加载 Skill 的官方对照。详见 PLAN.md 和 SOURCES.md。
