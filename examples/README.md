# 合成示例

所有数据均为合成，未提供真实政策或项目事实。recalc.json 演示算术；objects.csv 演示台账对象；bench_manifest.json 演示基准清单；project_profile.example.json 演示项目口径（含抑制清单与禁词）；tree_standards.example.json 演示竹果木单价档位与密度上限的机读结构（全部数值为虚构演示值，`density_caps` 留空即不设全局兜底）。

使用实际资料时替换对象、原值、依据和路径；初稿与实审状态分开记录。`tree_standards.example.json` 可被 `tools/fact_audit.py --standards` 直接读取，但只用于验证结构，不能当作任何批次的补偿标准；真实档位按本批政策原文及附表逐条录入，未录入或未匹配的一律记“标准待核”。
