# 论文简报生成器 (Paper Briefing Generator)

自动读取学术论文PDF，利用大语言模型(LLM)提取关键信息，生成可用于汇报的PPT简报。

## 运行环境

- **Python**: 3.11+
- **依赖库**:
  - `openai` - LLM API 调用 (DeepSeek)
  - `pypdf` (>=6.0) - PDF 文本提取
  - `python-dotenv` - 环境变量管理
  - `python-pptx` - PPT 生成
  - `matplotlib` - (预留) 图片生成

### 安装步骤

```bash
# 1. 创建虚拟环境
python -m venv venv

# 2. 激活虚拟环境
venv\Scripts\activate  # Windows
# source venv/bin/activate  # Mac/Linux

# 3. 安装依赖
pip install openai pypdf python-dotenv python-pptx matplotlib

# 4. 配置 API Key
cp .env.example .env
# 编辑 .env 文件，填入你的 DeepSeek API Key

# 5. 将论文 PDF 放入 input/paper.pdf

# 6. 运行
python run.py
```

## 项目结构

```
BriefingProject/
├── run.py                  # 入口：依次执行提取和PPT生成
├── generate_briefing.py    # 核心：PDF读取 → LLM信息提取 → 输出JSON
├── make_ppt.py             # 视觉：读取JSON → 生成专业PPT简报
├── prompts/
│   ├── map_prompt.txt      # MAP阶段提示词 (逐块提取)
│   └── reduce_prompt.txt   # REDUCE阶段提示词 (全局合成)
├── input/
│   └── paper.pdf           # 待分析的论文PDF
├── output/                  # 自动生成的输出文件
│   ├── result.json          # LLM提取的结构化JSON
│   └── paper_briefing.pptx  # 生成的PPT简报
├── .env.example            # API Key 配置模板
└── .gitignore
```

## Prompt 设计思路

### 两阶段提取架构 (Map-Reduce)

由于论文长达10页，单次送入LLM可能超出上下文窗口，同时长文本会导致信息遗漏。因此采用 Map-Reduce 架构：

**MAP 阶段 —— 逐块提取**
- 将论文按约6000字符分块
- 每块独立送入LLM，要求输出结构化JSON
- 提取维度：片段主题、关键发现、数字数据、方法、实体、对比
- `temperature=0` 确保输出一致性

**REDUCE 阶段 —— 全局合成**
- 将所有块的输出合并为一份完整文档
- 再次送入LLM进行全局综合分析
- 输出一份包含22个字段的完整JSON，涵盖：
  - 论文元信息、核心目标与贡献
  - 三大层级（Hardware / Algorithm / Application，对应论文第2.2节）
  - 方法论、架构、算法细节
  - 实验数据与定量结果
  - 应用场景、趋势预测、局限性
  - 论文中的表格数据

**完备性检测**
- 定义22个期望字段，计算提取完整度
- 不满足50%阈值时自动重试（最多2次）
- 确保关键信息不遗漏

### 关键设计决策

1. **JSON 强制输出**：Prompt 中给出完整JSON模板并要求"不允许输出任何解释文字"，确保程序可解析
2. **每条≤40字约束**：适合PPT呈现的极简要点格式
3. **定量优先**：关键数字用阿拉伯数字，具体数据（百分比、倍数）而非模糊描述

## 主要问题与解决方案

### 1. JSON 解析不稳定
LLM偶尔输出格式不规范的JSON（如字段缺失、多余逗号）。
**解决**：添加 `validate_and_repair` 函数，先尝试标准解析，失败后移除换行符重试，仍失败则保留原始文本。

### 2. 长文本信息遗漏
直接一次性送入整篇论文会导致模型遗漏重要信息。
**解决**：Map-Reduce 分块提取 + 全局合成策略，每块独立提取，最终汇总分析。

### 3. PPT 内容与数据脱节
早期版本中PPT使用硬编码示例数据，而非从提取结果动态生成。
**解决**：PPT各幻灯片函数改为从 `result.json` 动态读取，确保呈现内容与论文提取结果一致。

## 输出PPT结构

1. **封面**：论文标题、作者、发表来源
2. **汇报提纲**：自动生成的章节导航
3. **研究背景**：问题、动机、研究空白
4. **核心目标**：论文愿景（如1000x效率提升）
5. **核心贡献**：主次贡献可视化
6. **关键技术路线**：算法→编译器→运行时→架构→硬件的Pipeline
7. **关键指标**：定量数据卡片
8. **架构与算法**：详细要点
9. **三大层级**：Hardware / Algorithm / Application 对比表
10. **关键趋势**：咨询风格柱状图
11. **应用场景**：标签卡片
12. **技术趋势时间轴**：近期 vs 长期
13. **挑战与局限**
14. **总结与要点**
15. **致谢页**
