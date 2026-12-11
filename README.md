# 播深实验分析工具（SeedDepthWorkbench）

面向播种深度台架与田间实验的离线 CAN 日志分析桌面工具（Python / Tkinter），支持从实验上位机导出的 CSV/文本日志完成波形浏览、区间截取、编码器标定、电压–速度–播深模型拟合、双采样流对比以及 Excel 导出（适配 Origin 作图）。

## 主要功能

- **自动识别速度档与车速**：内置常用台车档位车速表，自动解析规范命名日志中的速度档（`frq`）或车速（`km/h`），并支持按文件手动覆盖车速。
- **双采样流波形浏览与区间截取**：支持 `STATUS`（均值流）与 `RESEARCH`（高频流，支持 100/250/500/1000 Hz 速率推断与缺样追踪），支持缩放、平移及单文件多区间选取。
- **编码器标定与模型拟合**：支持独立播深报文或编码器 `counts → mm` 标定换算；支持已有标定公式、本批统一公式（$d = b + aU + cv + eUv$）与本批分车速线性公式（$d = b + aU$）。
- **双流预测对比与 Excel 导出**：支持同趟对比 `STATUS` 与 `RESEARCH` 预测曲线及 RMSE 统计，导出包含“区间汇总”和“逐点明细”的工作簿以便导入 Origin 绘图。

## 环境要求与运行

- Python 3.12+（Windows，需内置 Tkinter）
- 依赖安装：

```bash
pip install -r requirements.txt
```

- 启动程序：

```bash
python workbench.py
```

- 运行单元测试：

```bash
python -m unittest test_analysis.py
```

## 项目结构

| 文件 | 说明 |
| --- | --- |
| `workbench.py` | Tkinter 图形界面主程序入口 |
| `analysis_core.py` | 日志解析、时间对齐、编码器标定、公式拟合与 Excel 导出核心逻辑 |
| `research.py` | ICD v1 `RESEARCH` 高频流解码与采样率推断 |
| `test_analysis.py` | 标定、解析、对齐与导出单元测试 |
| `使用说明.md` | 详细操作流程、数据格式与单位说明 |
| `示例_1127_统一公式.xlsx` | 示例导出工作簿 |

详细操作步骤与报文协议说明请参阅 [使用说明.md](./使用说明.md)。
