# FoldingWagon V1 Deliverables

这个目录是“铝型材露营推车 / 儿童脚踏车共构原型”的本地交付包。

主要内容：

- `data/prototype_spec.json`
  参数、料表、板件定义、验证标准和 Onshape 建模指导的单一数据源。
- `scripts/generate_prototype_package.py`
  读取数据源并生成 DXF、CSV、XLSX、PDF、OBJ、Markdown 文档。
- `deliverables/v1.0/`
  自动生成的首版原型交付文件。

生成方式：

```powershell
python scripts/generate_prototype_package.py
```

输出内容：

- `csv/`：参数表、BOM、切割表、紧固件矩阵、采购表、重量/成本估算
- `xlsx/`：带多工作表的数据包
- `dxf/`：板件单件 DXF 和套料建议图
- `pdf/`：方案总览、制造包、验证包
- `cad/`：四种模式的简化 OBJ 模型和 Onshape 导入辅助文件
- `docs/`：说明文档、风险清单、装配切换说明、Onshape 建模指南

限制说明：

- 本机环境没有 Onshape API，因此没有直接创建云端文档；取而代之的是一套可导入 Onshape 的参数和板件文件。
- OBJ 模型是为占位与空间核对服务的简化几何，不替代正式 CAD 装配。
