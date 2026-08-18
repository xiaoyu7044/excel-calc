# SESAM 报告解析器

解析 SESAM Modeller 导出的 HTML 报告，提取工况总览与载荷明细数据。

## 功能

- **文件上传**：拖入或选择 SESAM Modeller 导出的 .htm / .html 报告
- **工况总览表**：所有 Load Case 名称、描述、FEM Loadcase 编号、规则
- **载荷汇总表**：每个工况下各载荷类别（Applied/Explicit/Linear Slicer/Placed Equipment）的力与力矩分量
- **载荷明细表**：逐载荷的名称、Concept、类型、Usage 与 6 个分量
- **复制到 Excel**：当前表一键复制（TSV 格式，Excel 直接粘贴）
- **导出 Excel**：3 个工作表（工况总览 / 载荷汇总 / 载荷明细）

## 使用方法

1. 在 SESAM Modeller 中导出模型 HTML 报告（File → Save Report / Browser）
2. 拖入本工具或点击选择文件
3. 自动解析并显示三个数据表
4. 「📋 复制当前表」或「📥 导出全部 Excel」

## 解析规则

- 通过 HTML 的 `<b>` 标题层级识别 Load Cases 结构
- 按表头列名区分：含 FEM Loadcase → 工况总览；含 Concept/Usage → 载荷明细；仅力/力矩 → 载荷汇总
- 自动跳过 `..` 导航行和表头行
- 报告元信息（保存时间）自动提取

## 注意事项

- 不同版本 SESAM 输出格式可能有差异，请核对关键数值
- 仅供学习参考，严禁用于实际工程设计
