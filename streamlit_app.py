from __future__ import annotations

import concurrent.futures
import difflib
import json
import os
import re
from io import BytesIO

import requests
import streamlit as st
from docx import Document
from docx.oxml import OxmlElement


VOLC_API_URL = "https://ark.cn-beijing.volces.com/api/v3/bots/chat/completions"

PRICING = {
    "model1": {"input": 0.0030, "output": 0.0045, "cache_hit": 0.0004},
    "model2": {"input": 0.0030, "output": 0.0045, "cache_hit": 0.0004},
}


def init_state() -> None:
    defaults = {
        "total_cost": 0.0,
        "last_duplicate_output": "",
        "last_standard_corrected": None,
        "last_correction_corrected": None,
        "last_standard_output": "",
        "last_correction_output": "",
        "last_recommend_output": "",
        "last_compare_output": "",
        "last_integrity_output": "",
        "last_doc_bytes": None,
        "last_doc_name": "",
    }
    for key, value in defaults.items():
        st.session_state.setdefault(key, value)


def calculate_similarity(str1: str, str2: str) -> float:
    return difflib.SequenceMatcher(None, str1, str2).ratio()


def estimate_tokens(text: str) -> int:
    if not text:
        return 0
    chinese_chars = len(re.findall(r"[\u4e00-\u9fff]", text))
    other_chars = len(text) - chinese_chars
    return int(chinese_chars / 1.5 + other_chars / 4)


def find_intro_paragraph_index(doc: Document) -> int:
    for i, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        if re.search(r"(^|[\d一二三四五六七八九十、]+)\s*引言", text):
            return i
    return -1


def parse_citation_content(content: str) -> list[int]:
    content = content.strip()
    if not content:
        return []
    if "-" in content or "~" in content:
        sep = "-" if "-" in content else "~"
        parts = content.split(sep)
        if len(parts) == 2:
            try:
                start = int(parts[0].strip())
                end = int(parts[1].strip())
                if start > end:
                    start, end = end, start
                return list(range(start, end + 1))
            except ValueError:
                pass
        return []
    if "," in content:
        nums = []
        for part in content.split(","):
            part = part.strip()
            if part.isdigit():
                nums.append(int(part))
        return nums
    if content.isdigit():
        return [int(content)]
    return []


def extract_citations_from_docx(docx_bytes: bytes, start_para_index: int = 0):
    doc = Document(BytesIO(docx_bytes))
    all_citations = []
    para_index = 0
    for para in doc.paragraphs:
        if para_index < start_para_index:
            para_index += 1
            continue
        text = para.text
        if not text.strip():
            para_index += 1
            continue

        pattern1 = r"文献\[([^\]]+)\]"
        pattern2 = r"(?<!文献)\[([^\]]+)\]"

        matches = []
        for m in re.finditer(pattern1, text):
            matches.append(("lit", m.start(), m.group(0), m.group(1)))
        for m in re.finditer(pattern2, text):
            matches.append(("plain", m.start(), m.group(0), m.group(1)))

        matches.sort(key=lambda x: x[1])
        for _, pos, matched_str, content in matches:
            numbers = parse_citation_content(content)
            if not numbers:
                continue
            ctx_start = max(0, pos - 20)
            ctx_end = min(len(text), pos + len(matched_str) + 20)
            context = text[ctx_start:ctx_end]
            all_citations.append((numbers, context, para_index))
        para_index += 1
    return all_citations


def normalize_ref(ref: str) -> str:
    ref = re.sub(r"\s+", "", ref)
    ref = ref.replace("，", ",").replace("：", ":").replace("；", ";").replace("“", '"').replace("”", '"')
    return ref


def get_ref_list(raw_text: str) -> list[str]:
    return [line.strip() for line in raw_text.splitlines() if line.strip()]


def call_volc_api_with_usage(prompt: str, api_key: str, model: str, max_tokens: int = 4000):
    headers = {"Content-Type": "application/json", "Authorization": f"Bearer {api_key}"}
    payload = {
        "model": model,
        "stream": False,
        "stream_options": {"include_usage": True},
        "messages": [
            {"role": "system", "content": "You are a helpful assistant."},
            {"role": "user", "content": prompt},
        ],
        "max_tokens": max_tokens,
        "temperature": 0.3,
    }
    try:
        response = requests.post(VOLC_API_URL, headers=headers, json=payload, timeout=90)
        if response.status_code != 200:
            return f"API请求失败，状态码：{response.status_code}\n响应内容：{response.text}", None, prompt, ""
        data = response.json()
        content = data["choices"][0]["message"]["content"]
        usage = data.get("usage", {})
        return content, usage, prompt, content
    except requests.exceptions.Timeout:
        return "API调用超时，请稍后重试或检查网络。", None, prompt, ""
    except Exception as e:
        return f"API调用失败: {str(e)}", None, prompt, ""


def calculate_cost(usage, model_type: str, prompt: str = "", response: str = ""):
    if usage and (usage.get("prompt_tokens", 0) > 0 or usage.get("completion_tokens", 0) > 0):
        prompt_tokens = usage.get("prompt_tokens", 0)
        completion_tokens = usage.get("completion_tokens", 0)
        is_estimated = False
    else:
        prompt_tokens = estimate_tokens(prompt)
        completion_tokens = estimate_tokens(response)
        is_estimated = True
    input_price = PRICING[model_type]["input"]
    output_price = PRICING[model_type]["output"]
    cost = (prompt_tokens / 1000) * input_price + (completion_tokens / 1000) * output_price
    return cost, is_estimated


def extract_json(text: str):
    if not text:
        return None
    match = re.search(r"```json\s*(\{.*?\})\s*```", text, re.DOTALL | re.IGNORECASE)
    if match:
        return match.group(1).strip()
    match = re.search(r"```\s*(\{.*?\})\s*```", text, re.DOTALL)
    if match:
        return match.group(1).strip()
    match = re.search(r"(\{.*\})", text, re.DOTALL)
    if match:
        return match.group(1).strip()
    return None


def _evaluate_response_quality(data):
    score = 0
    results = data.get("results", []) or data.get("recommendations", [])
    if not results:
        return 0
    score += len(results) * 10
    for item in results:
        if isinstance(item, dict):
            score += len(item)
            if item.get("corrected"):
                score += min(len(item["corrected"]) // 10, 20)
            if item.get("entry"):
                score += min(len(item["entry"]) // 10, 20)
            if item.get("verified", False):
                score += 5
    return score


def _calculate_result_similarity(data1, data2):
    def get_entries(d):
        res = d.get("results", [])
        return [r.get("corrected", "") for r in res if isinstance(r, dict)]

    entries1 = get_entries(data1)
    entries2 = get_entries(data2)
    if not entries1 or not entries2:
        return 0.0
    total_sim = 0.0
    count = 0
    min_len = min(len(entries1), len(entries2))
    for i in range(min_len):
        total_sim += difflib.SequenceMatcher(None, entries1[i], entries2[i]).ratio()
        count += 1
    return total_sim / count if count else 0.0


def call_two_models_and_vote(prompt: str, api_key: str, model1: str, model2: str, max_tokens: int = 4000):
    if not model2:
        resp, usage, prompt_text, resp_text = call_volc_api_with_usage(prompt, api_key, model1, max_tokens)
        cost, est = calculate_cost(usage, "model1", prompt_text, resp_text)
        st.session_state.total_cost += cost
        compare_info = {
            "model1": {"name": model1, "response": resp, "json": extract_json(resp), "usage": usage, "cost": cost, "estimated": est},
            "model2": None,
            "similarity": 0.0,
            "score1": 0.0,
            "score2": 0.0,
            "reason": "仅使用单一模型，未进行对比",
            "total_cost": cost,
        }
        return resp, compare_info

    with concurrent.futures.ThreadPoolExecutor() as executor:
        future1 = executor.submit(call_volc_api_with_usage, prompt, api_key, model1, max_tokens)
        future2 = executor.submit(call_volc_api_with_usage, prompt, api_key, model2, max_tokens)
        resp1, usage1, prompt1, resp_text1 = future1.result()
        resp2, usage2, prompt2, resp_text2 = future2.result()

    cost1, est1 = calculate_cost(usage1, "model1", prompt1, resp_text1)
    cost2, est2 = calculate_cost(usage2, "model2", prompt2, resp_text2)
    total_cost = cost1 + cost2
    st.session_state.total_cost += total_cost

    json1 = extract_json(resp1)
    json2 = extract_json(resp2)
    score1 = score2 = 0.0
    similarity = 0.0
    reason = ""

    if json1 and json2:
        try:
            data1 = json.loads(json1)
            data2 = json.loads(json2)
            score1 = _evaluate_response_quality(data1)
            score2 = _evaluate_response_quality(data2)
            similarity = _calculate_result_similarity(data1, data2)
            if score1 > score2:
                chosen = resp1
                reason = f"模型1质量得分更高 ({score1:.2f} > {score2:.2f})"
            elif score2 > score1:
                chosen = resp2
                reason = f"模型2质量得分更高 ({score2:.2f} > {score1:.2f})"
            else:
                chosen = resp1
                reason = "两模型得分相同，选择模型1结果"
        except Exception:
            chosen = resp1
            reason = "JSON解析异常，默认选择模型1"
    elif json1:
        chosen = resp1
        reason = "仅模型1返回有效JSON"
    elif json2:
        chosen = resp2
        reason = "仅模型2返回有效JSON"
    else:
        chosen = resp1 if resp1 else resp2
        reason = "两模型均未返回有效JSON，选择模型1"

    compare_info = {
        "model1": {"name": model1, "response": resp1, "json": json1, "usage": usage1, "cost": cost1, "estimated": est1},
        "model2": {"name": model2, "response": resp2, "json": json2, "usage": usage2, "cost": cost2, "estimated": est2},
        "similarity": similarity,
        "score1": score1,
        "score2": score2,
        "reason": reason,
        "total_cost": total_cost,
    }
    return chosen, compare_info


def compare_details_text(compare_info) -> str:
    output = "【模型对比详情】\n"
    output += f"模型1: {compare_info['model1']['name']}\n"
    if compare_info["model2"]:
        output += f"模型2: {compare_info['model2']['name']}\n"
        output += f"相似度: {compare_info['similarity']:.4f}\n"
        output += f"质量评分: 模型1={compare_info['score1']:.2f}, 模型2={compare_info['score2']:.2f}\n"
        output += f"选择理由: {compare_info['reason']}\n\n"
        output += "【费用明细】\n"
        usage1 = compare_info["model1"].get("usage")
        cost1 = compare_info["model1"]["cost"]
        est1 = compare_info["model1"].get("estimated", False)
        if usage1 and not est1:
            output += f"  模型1: {cost1:.6f} 元 (输入: {usage1.get('prompt_tokens', 0)} tokens, 输出: {usage1.get('completion_tokens', 0)} tokens)\n"
        else:
            output += f"  模型1: {cost1:.6f} 元 (估算) - usage信息缺失，基于字符估算\n"
        usage2 = compare_info["model2"].get("usage")
        cost2 = compare_info["model2"]["cost"]
        est2 = compare_info["model2"].get("estimated", False)
        if usage2 and not est2:
            output += f"  模型2: {cost2:.6f} 元 (输入: {usage2.get('prompt_tokens', 0)} tokens, 输出: {usage2.get('completion_tokens', 0)} tokens)\n"
        else:
            output += f"  模型2: {cost2:.6f} 元 (估算) - usage信息缺失，基于字符估算\n"
        output += f"  本次调用总计: {compare_info['total_cost']:.6f} 元\n"
        output += "=" * 60 + "\n"
        output += "【模型1 原始响应】\n"
        output += (compare_info["model1"]["response"] or "无响应")[:2000] + "...(截断)\n\n"
        output += "【模型2 原始响应】\n"
        output += (compare_info["model2"]["response"] or "无响应")[:2000] + "...(截断)\n"
    else:
        output += "未启用双模型对比，仅使用单一模型。\n"
        usage1 = compare_info["model1"].get("usage")
        cost1 = compare_info["model1"]["cost"]
        est1 = compare_info["model1"].get("estimated", False)
        if usage1 and not est1:
            output += f"费用: {cost1:.6f} 元 (输入: {usage1.get('prompt_tokens', 0)} tokens, 输出: {usage1.get('completion_tokens', 0)} tokens)\n"
        else:
            output += f"费用: {cost1:.6f} 元 (估算) - usage信息缺失，基于字符估算\n"
    return output


def strip_ref_number(ref_text: str) -> str:
    pattern = r"^(\d+\.\s*|\[\d+\]\s*)"
    return re.sub(pattern, "", ref_text).strip()


def extract_ref_list_from_docx(doc: Document):
    paragraphs = doc.paragraphs
    title_index = None
    for i, para in enumerate(paragraphs):
        if "参考文献" in para.text:
            title_index = i
            break
    if title_index is None:
        return None, None, []
    ref_paras = []
    for i in range(title_index + 1, len(paragraphs)):
        para = paragraphs[i]
        if para.text.strip():
            ref_paras.append(para)
        else:
            break
    return title_index, title_index + 1, ref_paras


def replace_ref_list_in_docx(doc: Document, new_ref_list: list[str]) -> Document:
    title_idx, start_idx, old_paras = extract_ref_list_from_docx(doc)
    if title_idx is None:
        raise ValueError("未找到参考文献标题，无法定位替换位置。")

    for i in reversed(range(start_idx, start_idx + len(old_paras))):
        doc.paragraphs[i]._element.getparent().remove(doc.paragraphs[i]._element)

    title_element = doc.paragraphs[title_idx]._element
    for i, ref_text in enumerate(new_ref_list, start=1):
        numbered_ref = f"[{i}] {ref_text}"
        p = OxmlElement("w:p")
        r = OxmlElement("w:r")
        t = OxmlElement("w:t")
        t.text = numbered_ref
        r.append(t)
        p.append(r)
        title_element.addnext(p)
        title_element = p
    return doc


def docx_bytes_from_document(doc: Document) -> bytes:
    buffer = BytesIO()
    doc.save(buffer)
    return buffer.getvalue()


def build_integrity_report(docx_bytes: bytes, total_n: int, start_from_intro: bool) -> str:
    doc = Document(BytesIO(docx_bytes))
    start_para = 0
    if start_from_intro:
        intro_idx = find_intro_paragraph_index(doc)
        if intro_idx != -1:
            start_para = intro_idx
        else:
            start_para = 0
    citations = extract_citations_from_docx(docx_bytes, start_para_index=start_para)
    if not citations:
        return "未在检测范围内找到任何参考文献引用（如 [X] 或 文献[X]）。"

    expanded_seq = []
    for numbers, _, _ in citations:
        expanded_seq.extend(numbers)
    used_numbers = set(expanded_seq)
    missing = [str(i) for i in range(1, total_n + 1) if i not in used_numbers]

    max_seen = 0
    order_errors = []
    flat_citations = []
    for numbers, ctx, para_idx in citations:
        for num in numbers:
            flat_citations.append((num, ctx, para_idx))

    for num, ctx, para_idx in flat_citations:
        if num > max_seen + 1:
            order_errors.append((num, ctx, para_idx, max_seen))
            max_seen = num
        else:
            if num > max_seen:
                max_seen = num

    output = f"【检测报告】参考文献总数 N = {total_n}\n"
    output += f"检测范围：从{'引言之后' if start_para > 0 else '文档开头'}\n"
    output += f"共检测到 {len(citations)} 处引用，展开后总引用次数：{len(expanded_seq)}\n\n"
    if missing:
        output += f"❌ 缺失的编号（从未被引用）：{', '.join(missing)}\n\n"
    else:
        output += "✅ 所有编号 1..N 均已被引用。\n\n"
    if order_errors:
        output += "⚠️ 顺序错误（跳号）：\n"
        for num, ctx, para_idx, max_seen_val in order_errors:
            output += f"  - 引用了编号 {num}，但当前已出现的最大编号为 {max_seen_val}，跳过了编号 {max_seen_val + 1}。\n"
            output += f"    位置：段落 {para_idx + 1}，上下文：...{ctx}...\n\n"
    else:
        output += "✅ 引用顺序符合要求（未出现跳号）。\n\n"
    if not missing and not order_errors:
        output += "完整性检测通过。"
    else:
        output += "建议根据以上缺失和顺序错误修正文内引用。"
    return output


def build_standard_prompt(refs: list[str]) -> str:
    return (
        "你是一位参考文献格式专家，请严格按照 **GB/T 7714-2025** 标准检查以下参考文献列表。\n"
        "标准要点（部分）：\n"
        "- 文献类型标识：图书 M，期刊 J，报纸 N，会议录 C，学位论文 D，报告 R，标准 S，专利 P，网站/网页 EB，档案 A，地图 CM，数据集 DS，预印本 PP，其他 Z。\n"
        "- 电子资源需同时著录文献类型标识和载体标识（如 M/OL、J/OL），载体标识：联机网络 OL，光盘 CD，磁带 MT，磁盘 DK，缩微资料 MM。\n"
        "- 著录用符号为前置符：. 用于题名、版本、出版年等前；: 用于出版者、页码等前；, 用于同一著作方式的责任者等前；; 用于同一责任者的合订题名前；// 用于析出文献的出处前；() 用于期号、修改日期等；[] 用于文献序号、自拟信息等。\n"
        "- 责任者：姓在前名在后，欧美责任者姓全大写，名可缩写；超过3个责任者时著录前3个后加“等”或“et al.”。\n"
        "- 出版年采用公元纪年，用阿拉伯数字；期刊需著录年、卷、期、页码。\n"
        "- 电子资源必须著录引用日期和获取/访问路径。\n\n"
        "请对每一条文献进行格式检查和补全，如果缺失字段（如出版地、出版者、页码、文献类型标识等），请补充合理的内容；如果格式不规范，请修正。对于无法确定的内容，请标注“待核实”。\n"
        "以 JSON 格式返回结果，格式为：\n"
        "{\n"
        '  "results": [\n'
        '    {"original": "...", "corrected": "...", "issues": ["..."]},\n'
        "    ...\n"
        "  ]\n"
        "}\n"
        "只返回 JSON，不要附加其他说明。\n\n"
        "参考文献列表：\n" + "\n".join(f"{i+1}. {ref}" for i, ref in enumerate(refs))
    )


def build_correction_prompt(user_input: str) -> str:
    return (
        f"你是一位参考文献格式专家。请对以下用户输入的参考文献条目进行溯源修正。\n\n"
        f"**用户输入**：\n{user_input}\n\n"
        f"**要求**：\n"
        f"1. 你必须使用联网搜索功能查找真实信息，严禁凭空编造。请查找该文献的真实作者、标题、期刊、年份、卷期、页码、DOI等。\n"
        f"2. 如果无法联网或搜索不到信息，请返回明确的错误提示，不要生成虚假内容。\n"
        f"3. 根据查到的真实信息，严格按照 GB/T 7714-2025 格式输出修正后的完整条目。\n"
        f"4. 输出严格的 JSON 格式，如下所示：\n"
        f"{{\n"
        f'  "results": [{{\n'
        f'    "original": "{user_input}",\n'
        f'    "corrected": "修正后的完整条目",\n'
        f'    "authors": ["作者1", "作者2"],\n'
        f'    "title": "修正后的题名",\n'
        f'    "year": 年份,\n'
        f'    "publication": "期刊名/出版社",\n'
        f'    "volume": "卷",\n'
        f'    "issue": "期",\n'
        f'    "pages": "页码",\n'
        f'    "doi": "DOI",\n'
        f'    "verified": true,\n'
        f'    "notes": "信息来源说明（可选）"\n'
        f'  }}]\n'
        f'}}\n'
        f'只返回 JSON，不要任何其他文字。'
    )


def build_recommend_prompt(refs: list[str], desired: int) -> str:
    return (
        f"你是一位参考文献推荐专家。现有以下用户提供的参考文献列表（可能不完整）：\n\n"
        f"{chr(10).join(refs)}\n\n"
        f"请根据这些文献的主题，**你必须使用联网搜索功能查找真实相关文献，不得依赖内部知识库**，并推荐 {desired} 篇。要求：\n"
        f"1. 推荐的文献必须真实存在，且符合 GB/T 7714-2025 格式。\n"
        f"2. 如果无法联网或搜索不到真实文献，请返回明确的错误提示。\n"
        f"3. 建议插入位置（`insert_after`）应随机分散到现有列表的不同位置（不要全部堆在末尾）。\n"
        f"4. 输出严格的 JSON 格式，如下所示：\n"
        f"{{\n"
        f'  "recommendations": [\n'
        f'    {{\n'
        f'      "entry": "完整的GB/T 7714-2025条目",\n'
        f'      "insert_after": 3,\n'
        f'      "source": "期刊名/出版社",\n'
        f'      "author": "第一作者等",\n'
        f'      "year": 2023,\n'
        f'      "priority": "高"\n'
        f'    }},\n'
        f'    ...\n'
        f'  ]\n'
        f"}}\n"
        f"只返回 JSON，不要任何其他文字。"
    )


def render_compare_info(compare_info):
    if not compare_info:
        return ""
    return compare_details_text(compare_info)


def render_api_error(response: str) -> str:
    return f"API 返回错误：\n{response}"


def process_standard_check(api_key: str, model1: str, model2: str, refs: list[str]):
    prompt = build_standard_prompt(refs)
    response, compare_info = call_two_models_and_vote(prompt, api_key, model1, model2, max_tokens=4000)
    return response, compare_info


def process_one_by_one(api_key: str, model1: str, model2: str, refs: list[str]):
    all_results = []
    corrected_entries = []
    outputs = []
    for user_input in refs:
        prompt = build_correction_prompt(user_input)
        response, compare_info = call_two_models_and_vote(prompt, api_key, model1, model2, max_tokens=4000)
        outputs.append((user_input, response, compare_info))
        corr_entry = extract_corrected_from_response(response)
        all_results.append((user_input, corr_entry))
        if corr_entry:
            corrected_entries.append(corr_entry)
    return outputs, all_results, corrected_entries


def extract_corrected_from_response(response: str):
    if response.startswith("API"):
        return None
    json_str = extract_json(response)
    if not json_str:
        return None
    try:
        data = json.loads(json_str)
        results = data.get("results", [])
        if results and len(results) > 0:
            return results[0].get("corrected", "")
    except Exception:
        return None
    return None


def process_recommendation(api_key: str, model1: str, model2: str, refs: list[str], desired: int):
    prompt = build_recommend_prompt(refs, desired)
    response, compare_info = call_two_models_and_vote(prompt, api_key, model1, model2, max_tokens=4000)
    return response, compare_info


def standard_result_text(response: str, compare_info=None):
    if response.startswith("API请求失败") or response.startswith("API调用失败") or response.startswith("API调用超时"):
        return render_api_error(response), []
    json_str = extract_json(response)
    if not json_str:
        return "无法从API响应中提取JSON内容。", []
    try:
        data = json.loads(json_str)
    except json.JSONDecodeError as e:
        return f"JSON解析失败：{e}\n提取的JSON字符串：\n{json_str}\n\n原始响应：\n{response}", []
    results = data.get("results", [])
    if not results:
        return "API返回格式异常，缺少 'results' 字段。", []
    output = ""
    corrected_list = []
    for item in results:
        orig = item.get("original", "")
        corr = item.get("corrected", "")
        issues = item.get("issues", [])
        output += f"原文献: {orig}\n"
        output += f"修正后: {corr}\n"
        output += f"问题: {', '.join(issues) if issues else '无'}\n"
        output += "-" * 50 + "\n"
        corrected_list.append(corr)
    if compare_info:
        task_cost = compare_info.get("total_cost", 0)
        count = len(corrected_list)
        avg_cost = task_cost / count if count > 0 else 0
        output += f"\n本次处理 {count} 条文献，总费用: {task_cost:.6f} 元，平均每条: {avg_cost:.6f} 元\n"
    return output, corrected_list


def correction_result_text(response: str, prepend: str = "", compare_info=None):
    if compare_info:
        compare_text = compare_details_text(compare_info)
    else:
        compare_text = ""
    if response.startswith("API请求失败") or response.startswith("API调用失败") or response.startswith("API调用超时"):
        return compare_text + f"{prepend}API错误：{response}\n\n"
    json_str = extract_json(response)
    if not json_str:
        return compare_text + f"{prepend}无法提取JSON内容。原始响应：\n{response}\n\n"
    try:
        data = json.loads(json_str)
    except json.JSONDecodeError as e:
        return compare_text + f"{prepend}JSON解析失败：{e}\n提取的JSON字符串：{json_str}\n\n原始响应：{response}\n\n"
    results = data.get("results", [])
    if not results:
        return compare_text + f"{prepend}返回格式异常（无results字段）\n原始响应：{response}\n\n"
    output = compare_text
    for item in results:
        output += prepend
        output += f"修正后: {item.get('corrected', '')}\n"
        output += "结构化信息：\n"
        if "authors" in item:
            output += f"  作者: {', '.join(item['authors'])}\n"
        if "title" in item:
            output += f"  题名: {item['title']}\n"
        if "year" in item:
            output += f"  年份: {item['year']}\n"
        if "publication" in item:
            output += f"  出版物: {item['publication']}\n"
        if "volume" in item:
            output += f"  卷: {item['volume']}\n"
        if "issue" in item:
            output += f"  期: {item['issue']}\n"
        if "pages" in item:
            output += f"  页码: {item['pages']}\n"
        if "doi" in item:
            output += f"  DOI: {item['doi']}\n"
        verified = item.get("verified", False)
        output += f"验证状态: {'已核实' if verified else '未核实'}\n"
        if "notes" in item:
            output += f"备注: {item['notes']}\n"
        output += "-" * 50 + "\n"
    return output


def recommendation_result_text(response: str, compare_info=None):
    if compare_info:
        compare_text = compare_details_text(compare_info)
    else:
        compare_text = ""
    if response.startswith("API请求失败") or response.startswith("API调用失败") or response.startswith("API调用超时"):
        return compare_text + f"API 返回错误：\n{response}"
    json_str = extract_json(response)
    if not json_str:
        return compare_text + f"无法提取JSON内容。原始响应：\n{response}"
    try:
        data = json.loads(json_str)
    except json.JSONDecodeError as e:
        return compare_text + f"JSON解析失败：{e}\n提取的JSON字符串：{json_str}\n\n原始响应：{response}"
    recs = data.get("recommendations", [])
    if not recs:
        return compare_text + "API返回推荐列表为空。"
    output = compare_text
    for idx, item in enumerate(recs, 1):
        output += f"推荐 {idx}:\n"
        output += f"  文献条目: {item.get('entry', '')}\n"
        output += f"  建议插入位置: 在现有第 {item.get('insert_after', '?')} 条之后\n"
        output += f"  来源: {item.get('source', '')}\n"
        output += f"  作者: {item.get('author', '')}\n"
        output += f"  年份: {item.get('year', '')}\n"
        output += f"  优先级: {item.get('priority', '')}\n"
        output += "-" * 50 + "\n"
    return output


def render_sidebar():
    st.sidebar.header("API 设置")
    configured_api_key = os.environ.get("VOLC_API_KEY", "")
    if not configured_api_key:
        try:
            configured_api_key = st.secrets.get("VOLC_API_KEY", "")
        except Exception:
            configured_api_key = ""

    if configured_api_key:
        st.sidebar.success("已使用部署平台配置的 API Key")
        api_key = configured_api_key
    else:
        api_key = st.sidebar.text_input("火山引擎 API Key", type="password")
    model1 = st.sidebar.text_input("模型名称1 (Bot ID)", value="bot-20260318164833-t4dcf")
    model2 = st.sidebar.text_input("模型名称2 (Bot ID)", value="bot-20260420194408-2k5dt")
    desired_ref_count = st.sidebar.number_input("所需文献条数", min_value=1, value=10, step=1)
    st.sidebar.caption(f"当前累计费用: {st.session_state.total_cost:.6f} 元")
    return api_key, model1.strip(), model2.strip(), int(desired_ref_count)


def render_integrity_tab():
    st.subheader("文内完整性检测")
    uploaded = st.file_uploader("上传正文 Word 文档", type=["docx"], key="integrity_upload")
    total_n = st.number_input("参考文献总数 N", min_value=1, step=1, value=10, key="integrity_n")
    start_from_intro = st.checkbox("仅从“引言”标题之后开始检测（推荐）", value=True, key="integrity_intro")
    if st.button("开始检测完整性", key="integrity_run"):
        if not uploaded:
            st.warning("请先上传 Word 文档")
            return
        try:
            output = build_integrity_report(uploaded.getvalue(), int(total_n), start_from_intro)
            st.session_state.last_integrity_output = output
        except Exception as e:
            st.session_state.last_integrity_output = f"读取或检测文档失败：{e}"
    if st.session_state.last_integrity_output:
        st.text_area("检测结果", st.session_state.last_integrity_output, height=350)


def render_standardization_tab(api_key: str, model1: str, model2: str, desired_ref_count: int):
    st.subheader("规范性检测与补全")
    refs_text = st.text_area("粘贴参考文献列表（每行一条）", height=180, key="refs_text")
    doc_for_edit = st.file_uploader("待修改的 Word 文档", type=["docx"], key="doc_for_edit")

    col1, col2, col3, col4 = st.columns(4)
    with col1:
        dup_clicked = st.button("检测重复项（本地）", key="dup_btn")
    with col2:
        standard_clicked = st.button("规范性检测与补全", key="std_btn")
    with col3:
        correction_clicked = st.button("溯源修正", key="corr_btn")
    with col4:
        recommend_clicked = st.button("推荐相关文献", key="rec_btn")

    if st.button("应用规范性修正并生成新文档", key="apply_btn"):
        if not st.session_state.last_standard_corrected:
            st.warning("请先进行规范性检测并获取修正结果。")
        elif not doc_for_edit:
            st.warning("请选择要修改的 Word 文档。")
        else:
            try:
                doc = Document(BytesIO(doc_for_edit.getvalue()))
                new_entries = [strip_ref_number(entry) for entry in st.session_state.last_standard_corrected]
                replace_ref_list_in_docx(doc, new_entries)
                out_bytes = docx_bytes_from_document(doc)
                st.session_state.last_doc_bytes = out_bytes
                st.session_state.last_doc_name = os.path.splitext(doc_for_edit.name)[0] + "_修正.docx"
            except Exception as e:
                st.error(f"生成文档失败：{e}")

    refs = get_ref_list(refs_text)
    if dup_clicked:
        if not refs:
            st.warning("请输入参考文献列表")
        else:
            normalized = [normalize_ref(ref) for ref in refs]
            seen = {}
            duplicates = []
            for i, (orig, norm) in enumerate(zip(refs, normalized), start=1):
                if norm in seen:
                    duplicates.append(f"第 {i} 条与第 {seen[norm]} 条重复:\n  {orig}\n  {refs[seen[norm]-1]}")
                else:
                    seen[norm] = i
            st.session_state.last_duplicate_output = "\n\n".join(duplicates) if duplicates else "未检测到重复项。"
            st.session_state.last_standard_corrected = None

    if standard_clicked:
        if not api_key or not model1:
            st.warning("请输入火山引擎 API Key 和至少模型名称1")
        elif not refs:
            st.warning("请输入参考文献列表")
        else:
            with st.spinner("正在调用 API 进行规范性检测..."):
                response, compare_info = process_standard_check(api_key, model1, model2, refs)
                output, corrected = standard_result_text(response, compare_info)
                st.session_state.last_standard_output = output
                st.session_state.last_standard_corrected = corrected
                st.session_state.last_compare_output = render_compare_info(compare_info)

    if correction_clicked:
        if not api_key or not model1:
            st.warning("请输入火山引擎 API Key 和至少模型名称1")
        elif not refs:
            st.warning("请输入参考文献列表")
        else:
            corrected_entries = []
            summary_parts = []
            with st.spinner("正在逐条进行联网溯源修正..."):
                for user_input in refs:
                    response, compare_info = call_two_models_and_vote(build_correction_prompt(user_input), api_key, model1, model2, max_tokens=4000)
                    st.session_state.last_compare_output = render_compare_info(compare_info)
                    summary_parts.append(correction_result_text(response, prepend=f"原文献: {user_input}\n"))
                    corr_entry = extract_corrected_from_response(response)
                    if corr_entry:
                        corrected_entries.append(corr_entry)
            st.session_state.last_correction_output = "\n".join(summary_parts)
            st.session_state.last_correction_corrected = corrected_entries

    if recommend_clicked:
        if not api_key or not model1:
            st.warning("请输入火山引擎 API Key 和至少模型名称1")
        elif not refs:
            st.warning("请输入参考文献列表作为推荐依据")
        else:
            with st.spinner("正在基于联网搜索生成推荐列表..."):
                response, compare_info = process_recommendation(api_key, model1, model2, refs, desired_ref_count)
                st.session_state.last_compare_output = render_compare_info(compare_info)
                st.session_state.last_recommend_output = recommendation_result_text(response)

    st.divider()
    result_tabs = st.tabs(["重复项", "规范性检测", "溯源修正", "推荐文献", "对比详情"])
    with result_tabs[0]:
        st.text_area("重复项结果", st.session_state.last_duplicate_output, height=260)
    with result_tabs[1]:
        st.text_area("规范性检测结果", st.session_state.last_standard_output, height=260)
        if st.session_state.last_standard_corrected:
            st.download_button(
                "下载修正后的文献列表",
                data="\n".join(f"[{i+1}] {entry}" for i, entry in enumerate(st.session_state.last_standard_corrected)),
                file_name="规范性修正结果.txt",
                mime="text/plain",
            )
    with result_tabs[2]:
        st.text_area("溯源修正结果", st.session_state.last_correction_output, height=260)
        if st.session_state.last_correction_corrected:
            st.download_button(
                "下载溯源修正后的文献列表",
                data="\n".join(f"[{i+1}] {entry}" for i, entry in enumerate(st.session_state.last_correction_corrected)),
                file_name="溯源修正结果.txt",
                mime="text/plain",
            )
    with result_tabs[3]:
        st.text_area("推荐文献结果", st.session_state.last_recommend_output, height=260)
    with result_tabs[4]:
        st.text_area("对比详情", st.session_state.last_compare_output, height=260)

    if st.session_state.last_doc_bytes:
        st.download_button(
            "下载修正后的 Word 文档",
            data=st.session_state.last_doc_bytes,
            file_name=st.session_state.last_doc_name or "修正.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )


def main():
    st.set_page_config(page_title="参考文献校核补充系统", layout="wide")
    init_state()
    st.title("参考文献校核补充系统")
    st.caption("网页版入口，保留原有文献检测、规范性修正、溯源修正和推荐功能。")

    api_key, model1, model2, desired_ref_count = render_sidebar()
    tabs = st.tabs(["文内完整性检测", "规范性检测与补全"])
    with tabs[0]:
        render_integrity_tab()
    with tabs[1]:
        render_standardization_tab(api_key, model1, model2, desired_ref_count)


if __name__ == "__main__":
    main()
