# ============================================================
# generate_briefing.py — 论文简报生成器 核心模块
# 功能: PDF读取 → 文本分块 → LLM Map-Reduce提取 → JSON输出
# 设计思路: 采用Map-Reduce架构解决长文本信息遗漏问题
#   MAP阶段: 论文分块独立提取关键信息
#   REDUCE阶段: 全局合成完整结构化JSON
#   完备性检测: 不满足阈值自动重试
# ============================================================

from pypdf import PdfReader
from openai import OpenAI
from dotenv import load_dotenv
from pathlib import Path
import os
import json
import re
import sys

# ---- 加载环境变量 (API Key) ----
BASE_DIR = Path(__file__).parent
load_dotenv(dotenv_path=BASE_DIR / ".env")

api_key = os.getenv("DEEPSEEK_API_KEY")

# ---- API Key 存在性检查 ----
if not api_key or api_key == "your_deepseek_api_key_here":
    print("=" * 50)
    print("错误: 未配置有效的 DEEPSEEK_API_KEY")
    print("请复制 .env.example 为 .env，并在其中填入你的 API Key")
    print("=" * 50)
    sys.exit(1)

# ---- 初始化 LLM 客户端 (DeepSeek) ----
client = OpenAI(
    api_key=api_key,
    base_url="https://api.deepseek.com"
)

# ---- 论文PDF路径 (可通过命令行参数指定) ----
paper_path = sys.argv[1] if len(sys.argv) > 1 else "input/paper.pdf"

# ---- 模块1：文档加载与预处理 ----
# 使用 pypdf 逐页提取论文文本
reader = PdfReader(paper_path)

text = ""
for page in reader.pages:
    page_text = page.extract_text()
    if page_text:
        text += page_text + "\n"

original_len = len(text)
print(f"论文总字符数: {original_len}")
print(f"论文页数:     {len(reader.pages)}")

# ---- 文本分块策略 ----
# 按近似句子边界切分，避免在句子中间截断
# 先按段落切分，再按字符数合并，确保每块不超过 chunk_size
def chunk_text_by_sentences(text, chunk_size=6000):
    """
    将文本按句子/段落边界智能分块。
    优先在句号、换行等自然断点处切分，
    避免破坏语义完整性。
    """
    # 按段落初步切分
    paragraphs = re.split(r'\n{2,}', text)
    chunks = []
    current_chunk = ""
    
    for para in paragraphs:
        para = para.strip()
        if not para:
            continue
        # 如果当前块加上新段落仍然在限制内，则合并
        if len(current_chunk) + len(para) < chunk_size:
            current_chunk += para + "\n\n"
        else:
            # 当前块已够大，保存并开始新块
            if current_chunk.strip():
                chunks.append(current_chunk.strip())
            # 如果单个段落超过 chunk_size，按句子进一步切分
            if len(para) > chunk_size:
                sentences = re.split(r'(?<=[。！？.!?])\s*', para)
                temp = ""
                for sent in sentences:
                    if len(temp) + len(sent) < chunk_size:
                        temp += sent
                    else:
                        if temp.strip():
                            chunks.append(temp.strip())
                        temp = sent
                if temp.strip():
                    current_chunk = temp + "\n\n"
                else:
                    current_chunk = ""
            else:
                current_chunk = para + "\n\n"
    
    if current_chunk.strip():
        chunks.append(current_chunk.strip())
    
    return chunks

chunks = chunk_text_by_sentences(text)
chunk_count = len(chunks)
print(f"分块数量:     {chunk_count} (平均每块 {original_len // max(chunk_count, 1)} 字符)")


# ==================== MAP阶段：逐块提取 ====================
# 将论文每一块独立送入 LLM，提取结构化信息
# temperature=0 确保输出稳定可复现

# 从外部文件加载 Prompt，便于维护和调整
map_prompt_path = BASE_DIR / "prompts" / "map_prompt.txt"
if map_prompt_path.exists():
    MAP_PROMPT = map_prompt_path.read_text(encoding="utf-8")
else:
    # 兜底：使用内置默认 Prompt
    MAP_PROMPT = """你是一名资深学术论文分析师。请从以下论文片段中提取所有关键信息。
要求：每个发现必须包含具体数字（如有）和核心结论，不允许只输出名词列表。
请用中文输出，以结构化JSON格式，不要输出任何解释文字。
{"fragment_title": "该片段所属章节/主题(推测)", "key_findings": ["发现1", "发现2"],
 "numbers_data": ["关键数字或指标"], "methods": ["提到的方法或技术"],
 "entities": ["关键术语/概念"], "comparisons": ["对比信息"]}"""

chunk_results = []
for idx, chunk in enumerate(chunks):
    print(f"  MAP [{idx+1}/{len(chunks)}] 正在分析...")
    try:
        resp = client.chat.completions.create(
            model="deepseek-chat",
            messages=[
                {"role": "system", "content": MAP_PROMPT},
                {"role": "user", "content": chunk}
            ],
            temperature=0
        )
        chunk_results.append(resp.choices[0].message.content)
    except Exception as e:
        print(f"  MAP [{idx+1}] 失败: {e}")
        chunk_results.append("{}")

print(f"\nMAP阶段完成, 成功 {len(chunk_results)}/{len(chunks)} 块")


# ==================== REDUCE阶段：全局合成 ====================
# 将所有 MAP 阶段输出拼接，送入 LLM 进行全局分析，
# 生成最终的结构化 JSON。

# 拼接所有片段结果
combined_fragments = "\n\n=======NEXT_FRAGMENT=======\n\n".join(
    f"[片段{i+1}]\n{r}" for i, r in enumerate(chunk_results)
)

# 从外部文件加载 REDUCE Prompt
reduce_prompt_path = BASE_DIR / "prompts" / "reduce_prompt.txt"
if reduce_prompt_path.exists():
    REDUCE_PROMPT = reduce_prompt_path.read_text(encoding="utf-8")
else:
    # 兜底：使用内置默认 Prompt
    REDUCE_PROMPT = """你是一名资深学术论文分析师, 负责为学术汇报PPT准备内容。
请根据以下从论文各片段提取的关键信息, 合成一份完整的全局分析JSON。
核心要求——每条不超过40个汉字，极简关键词格式。
严格按照JSON格式输出, 不允许输出任何解释文字。"""


def extract_json(text):
    """
    从 LLM 输出中提取 JSON 部分。
    LLM 可能在 JSON 前后附带解释文字，通过正则匹配最外层大括号提取。
    """
    json_match = re.search(r'\{[\s\S]*\}', text)
    if json_match:
        return json_match.group(0)
    return text


def validate_and_repair(json_str):
    """
    验证并尝试修复 LLM 输出的 JSON。
    策略: 标准解析 → 移除换行重试 → 保留原始文本
    """
    try:
        return json.loads(json_str)
    except json.JSONDecodeError:
        pass
    # 移除换行符后重试（有时换行导致解析失败）
    fixed = json_str.replace('\n', ' ').replace('\r', '')
    try:
        return json.loads(fixed)
    except json.JSONDecodeError:
        pass
    print("警告: JSON解析失败, 使用原始文本")
    return {"raw_output": json_str}


def count_non_empty_fields(data, prefix=""):
    """递归统计有效字段数（非空字符串、非空数组）"""
    count = 0
    if isinstance(data, dict):
        for k, v in data.items():
            if isinstance(v, str) and v.strip():
                count += 1
            elif isinstance(v, list) and len(v) > 0 and not all(
                isinstance(item, dict) and not any(str(x).strip() for x in item.values())
                for item in v
            ):
                count += 1
                for item in v:
                    if isinstance(item, dict):
                        count += count_non_empty_fields(item, f"{prefix}.{k}")
            elif isinstance(v, dict):
                sub = count_non_empty_fields(v, f"{prefix}.{k}")
                if sub > 0:
                    count += 1 + sub
    return count


def compute_coverage(result_data):
    """
    计算提取结果的字段完整度。
    检查所有期望字段是否被填充，返回完整度百分比。
    用于判断是否需要重试。
    """
    extracted_text = json.dumps(result_data, ensure_ascii=False)
    extracted_len = len(extracted_text)

    # 数组类型字段
    array_fields = ["key_contributions", "architecture", "algorithm", "application",
                    "quantitative_results", "comparison_with_related_work",
                    "near_term_trends", "long_term_trends", "limitations",
                    "experiments", "methodology", "tables"]
    filled_arrays = sum(1 for field in array_fields
                        if isinstance(result_data.get(field, []), list) and len(result_data[field]) > 0)

    # 字符串类型字段（要求长度>10才算有效）
    str_fields = ["paper_title", "core_goal", "abstract", "conclusion", "efficiency_vision"]
    filled_strs = sum(1 for field in str_fields
                      if isinstance(result_data.get(field, ""), str) and len(result_data[field].strip()) > 10)

    # 嵌套对象字段
    bg = result_data.get("background", {})
    filled_bg = sum(1 for k in ["problem", "motivation", "research_gap"]
                    if isinstance(bg.get(k, ""), str) and len(bg[k].strip()) > 10)

    md = result_data.get("metadata", {})
    filled_md = sum(1 for k in ["authors", "venue", "year"]
                    if isinstance(md.get(k, ""), str) and len(md[k].strip()) > 0)

    # 新增 three_layers 字段检查
    tl = result_data.get("three_layers", {})
    filled_tl = 0
    if isinstance(tl, dict) and tl:
        filled_tl = 1  # 只要有内容就算通过

    total_expected = len(array_fields) + len(str_fields) + 3 + 3 + 1
    total_filled = filled_arrays + filled_strs + filled_bg + filled_md + filled_tl
    completeness = total_filled / max(total_expected, 1)

    return extracted_len, completeness, total_filled, total_expected


# ---- REDUCE 重试循环 ----
MAX_RETRIES = 2
COMPLETENESS_THRESHOLD = 0.50

for attempt in range(MAX_RETRIES):
    print(f"\nREDUCE阶段: 全局合成中 (尝试 {attempt + 1}/{MAX_RETRIES})...")

    reduce_response = client.chat.completions.create(
        model="deepseek-chat",
        messages=[
            {"role": "system", "content": REDUCE_PROMPT},
            {"role": "user", "content": combined_fragments}
        ],
        temperature=0
    )

    raw_result = reduce_response.choices[0].message.content
    json_candidate = extract_json(raw_result)
    result_data = validate_and_repair(json_candidate)

    extracted_len, completeness, filled, expected = compute_coverage(result_data)
    print(f"  提取字符数: {extracted_len}  |  字段完整度: {completeness:.0%} ({filled}/{expected})")

    if completeness >= COMPLETENESS_THRESHOLD:
        print(f"  [OK] 字段完整度达到 {COMPLETENESS_THRESHOLD:.0%} 以上, 提取完成")
        break
    else:
        print(f"  [RETRY] 字段完整度低于 {COMPLETENESS_THRESHOLD:.0%}, 重新提取...")
        if attempt == MAX_RETRIES - 1:
            print(f"  已达最大重试次数, 使用当前结果")

# ---- 输出提取结果 ----
print("\n====== AI提取结果 ======\n")
print(json.dumps(result_data, ensure_ascii=False, indent=2))

# ---- 保存到 output/result.json ----
output_dir = Path("output")
output_dir.mkdir(parents=True, exist_ok=True)

with open(output_dir / "result.json", "w", encoding="utf-8") as f:
    json.dump(result_data, f, ensure_ascii=False, indent=2)

field_count = count_non_empty_fields(result_data)

# ---- 提取统计 ----
print("\n========== 提取统计 ==========")
print(f"  论文总字符数: {original_len}")
print(f"  Chunk数量:    {chunk_count}")
print(f"  提取字符数:   {extracted_len}")
print(f"  字段完整度:   {completeness:.0%} ({filled}/{expected})")
print(f"  有效字段数:   {field_count}")
print(f"  论文类型:     {result_data.get('paper_type', '未识别')}")
print(f"  已保存到 output/result.json")
