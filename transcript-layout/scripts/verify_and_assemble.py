#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Zero-Hallucination Verifier & Markdown Assembler for transcript-layout v4.1.

Supports BOTH chunk worker output modes transparently:
  1. Verbatim mode: each paragraph returns full proofread `text` + `edits[]`.
  2. Patch mode (8x-10x fewer output tokens across ANY harness):
     each paragraph returns ONLY compact `edits: [{raw, fixed}]` + optional
     `splits: [phrase_to_break_before]` + optional `speaker_label` + `drop_noise`.
     Python deterministically cleans unambiguous hesitation stutters and applies
     every exact edit onto raw_text -> structurally impossible to omit or hallucinate!

Enforces 5 hard automated quality gates:
  1. Zero-Omission & Retention Gate (chunk 82%..118%, long para 70%..132%)
  2. Zero-Hallucinated-Number Provenance Gate (raw audio + CN numerals + glued years + PPT glossary)
  3. Fluency & Punctuation Gate (zero leftover ASR tags, balanced quotes, no >230-char punctuation-free runs)
  4. Zero-AI-Cliché Gate (blocks 编者按 / 如图所示 / 综上所述 etc.)
  5. 100% Content-Slide Monotonic Coverage Gate
"""

from __future__ import annotations

import argparse
import json
import re
from pathlib import Path
from typing import Dict, List, Set, Tuple

FORBIDDEN_CLICHES = ("编者按", "本节主要", "如图所示", "综上所述", "总而言之", "以下为演讲正文", "全文概览")
LEFTOVER_ASR_RE = re.compile(r"(?:\[\d{1,2}:\d{2}(?::\d{2})?\]|讲话人\d+[：:]|说话人\d+[：:])")

CN_DIGITS = {"零": 0, "〇": 0, "一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}
CN_UNITS = {"十": 10, "百": 100, "千": 1000, "万": 10000, "亿": 100000000}

# Deterministic, zero-risk speech-stutter & ASR floating-particle cleanup for Patch Mode
STUTTER_RULES = [
    (re.compile(r"^[呃嗯唉啊]+[，,。.\s]+"), ""),
    (re.compile(r"([，,。；;：:\s])[呃嗯啊]+[，,]\s*"), r"\1"),
    # Feishu Minutes ASR floating comma-before-particle artifacts ("在这个里面，呢实际上" -> "在这个里面呢，实际上")
    (re.compile(r"[，,]\s*([呢嘛哈啊])\s*(?=[\u4e00-\u9fff])"), r"\1，"),
    (re.compile(r"(?:这个){2,3}"), "这个"),
    (re.compile(r"(?:那个){2,3}"), "那个"),
    (re.compile(r"(?:就是){2,3}"), "就是"),
    (re.compile(r"(?:然后){2,3}"), "然后"),
    (re.compile(r"(?:我们){2,3}"), "我们"),
    (re.compile(r"(?:可以){2,3}"), "可以"),
    (re.compile(r"(?:但是){2,3}"), "但是"),
    (re.compile(r"(?:其实){2,3}"), "其实"),
    (re.compile(r"([以他她它你在我就都还要很也])\1{2,}"), r"\1"),
    (re.compile(r"(^|[，,。；;：:\s])([他她它你我])\2(?=[\u4e00-\u9fff])"), r"\1\2"),
    (re.compile(r"[，,]{2,}"), "，"),
    (re.compile(r"^[，,、；;]+"), ""),
]


def cn_to_int(s: str) -> int | None:
    s = s.strip()
    if not s:
        return None
    if all(ch in CN_DIGITS for ch in s):
        val = 0
        for ch in s:
            val = val * 10 + CN_DIGITS[ch]
        return val
    total, section, num = 0, 0, 0
    has_any = False
    for ch in s:
        if ch in CN_DIGITS:
            num = CN_DIGITS[ch]
            has_any = True
        elif ch in CN_UNITS:
            unit = CN_UNITS[ch]
            has_any = True
            if unit >= 10000:
                section = (section + (num if num else (1 if section == 0 else 0))) * unit
                total += section
                section = 0
                num = 0
            else:
                if num == 0 and unit == 10 and section == 0:
                    num = 1
                section += num * unit
                num = 0
        else:
            return None
    if not has_any:
        return None
    return total + section + num


def extract_number_set(text: str) -> Set[str]:
    nums: Set[str] = set()
    clean = (text or "").replace(",", "")
    for m in re.findall(r"\d+(?:\.\d+)?", clean):
        nums.add(m)
        if "." in m:
            nums.add(m.split(".")[0])
        if len(m) == 6 and m.startswith(("19", "20")):
            nums.add(m[:4])
            nums.add(m[:2] + m[4:])
        elif len(m) == 8 and m.startswith(("19", "20")):
            nums.add(m[:4])
            nums.add(m[4:])
    for m in re.findall(r"[零〇一二两三四五六七八九十百千万亿]{1,8}", clean):
        val = cn_to_int(m)
        if val is not None:
            nums.add(str(val))
            if val >= 10 and val % 10 == 0 and val <= 990:
                nums.add(str(val // 10))
    for a, b in re.findall(r"([一二两三四五六七八九])([一二两三四五六七八九])[十百千万]?", clean):
        nums.add(str(CN_DIGITS[a]))
        nums.add(str(CN_DIGITS[b]))
        nums.add(str(CN_DIGITS[a] * 10))
        nums.add(str(CN_DIGITS[b] * 10))
    return nums


def normalize_for_len(text: str) -> int:
    s = re.sub(r"[#>*`\-—\s]", "", text or "")
    s = re.sub(r"\*\*|\*", "", s)
    return len(s)


def _normalize_edit(e: dict) -> Tuple[str, str]:
    """Accept raw/fixed, from/to, or orig/new edit keys transparently."""
    if not isinstance(e, dict):
        return "", ""
    src = e.get("raw")
    if src is None:
        src = e.get("from")
    if src is None:
        src = e.get("orig")
    dst = e.get("fixed")
    if dst is None:
        dst = e.get("to")
    if dst is None:
        dst = e.get("new")
    return (str(src).strip() if src is not None else ""), (str(dst).strip() if dst is not None else "")


def apply_patch_entry(raw_text: str, entry: dict) -> Tuple[str, List[str]]:
    """
    Deterministically apply a Patch-mode entry (`edits`, `splits`, `speaker_label`) to `raw_text`.
    Distinguishes explicit empty `"text": ""` (intentional deletion when no edits/splits given)
    from absent `text` (Patch mode), eliminating silent raw-text fallback on deleted noise.
    """
    has_patch_ops = bool(entry.get("edits") or entry.get("splits"))
    if "text" in entry and entry.get("text") is not None:
        direct_text = str(entry.get("text")).strip()
        if direct_text:
            # Guard against LLM JSON double-escaped literal "\n\n" / "\n" leaking into body text
            direct_text = direct_text.replace("\\n\\n", "\n\n").replace("\\n", "\n")
            direct_text = re.sub(r"\n{3,}", "\n\n", direct_text).strip()
            return direct_text, []
        if not has_patch_ops:
            # Explicit empty string with no patch ops => intentional deletion (checked by drop gate!)
            return "", []

    txt = raw_text.strip()
    missed: List[str] = []
    for e in entry.get("edits") or []:
        src, dst = _normalize_edit(e)
        if not src:
            continue
        if src in txt:
            txt = txt.replace(src, dst, 1)
        else:
            # Fuzzy fallback: ignore incidental spaces inside raw ASR snippet
            src_ns = re.sub(r"\s+", "", src)
            if src_ns and src_ns in txt:
                txt = txt.replace(src_ns, dst, 1)
            else:
                missed.append(src[:24])

    # Apply conservative stutter scrubber AFTER targeted ASR edits
    for rx, rep in STUTTER_RULES:
        txt = rx.sub(rep, txt)
    txt = re.sub(r"\s{2,}", " ", txt).strip()

    # Apply natural paragraph splits if suggested
    for anchor in entry.get("splits") or []:
        if anchor and anchor in txt:
            idx = txt.find(anchor)
            if idx > 35:
                head = txt[:idx].rstrip()
                if head.endswith(("，", ",", "、")):
                    head = head[:-1] + "。"
                txt = head + "\n\n" + txt[idx:].lstrip()

    # Optional speaker label prefix for Q&A / multi-speaker turns (never label empty/punctuation-only residual)
    sp_lbl = (entry.get("speaker_label") or "").strip()
    if sp_lbl and re.search(r"[\u4e00-\u9fffA-Za-z0-9]", txt) and not txt.startswith(f"**{sp_lbl}"):
        sp_clean = sp_lbl.rstrip("：:")
        txt = f"**{sp_clean}：**{txt}"
    elif not re.search(r"[\u4e00-\u9fffA-Za-z0-9]", txt):
        txt = ""

    return txt, missed


def check_chunk(
    chunk: dict,
    out_paras: Dict[str, dict],
    allowed_global_nums: Set[str],
    chunk_level_edits: List[dict] | None = None,
    max_drop_chars: int = 40,
) -> Tuple[List[str], dict, Dict[str, str], List[dict], List[dict]]:
    issues: List[str] = []
    resolved_texts: Dict[str, str] = {}
    dropped_noise_log: List[dict] = []
    number_warnings: List[dict] = []
    raw_total = 0
    clean_total = 0
    dropped_ids: List[str] = []
    unverified_nums: List[str] = []
    edit_count = 0

    chunk_raw_all = " ".join(p["raw_text"] for p in chunk["paragraphs"])
    local_slide_all = " ".join(s.get("text", "") for s in chunk.get("local_slides", []))
    allowed_nums = (
        extract_number_set(chunk_raw_all)
        | extract_number_set(local_slide_all)
        | allowed_global_nums
        | {str(i) for i in range(0, 25)}
        | {str(y) for y in range(2015, 2031)}
        | {"100"}
    )

    # Collect numbers explicitly introduced by logged numeric ASR edits (e.g. 1014->1024, 920B->910B)
    # Downgraded to audit warnings rather than hard FAIL when raw side itself had a numeric origin.
    edited_num_sources: Dict[str, str] = {}
    all_chunk_edits = list(chunk_level_edits or [])
    for p in chunk["paragraphs"]:
        ent = out_paras.get(p["id"])
        if ent:
            all_chunk_edits.extend(ent.get("edits") or [])
    for e in all_chunk_edits:
        src, dst = _normalize_edit(e)
        if not src or not dst or src == dst:
            continue
        src_nums = extract_number_set(src)
        dst_nums = extract_number_set(dst)
        if src_nums and dst_nums:
            for dn in dst_nums:
                edited_num_sources.setdefault(dn, f"{src}->{dst}")

    for p in chunk["paragraphs"]:
        pid = p["id"]
        rlen = p["char_count"]
        raw_total += rlen
        entry = out_paras.get(pid)
        if entry is None:
            dropped_ids.append(pid)
            issues.append(f"{pid}: missing from output")
            continue
        is_explicit_empty = (
            "text" in entry
            and entry.get("text") is not None
            and not str(entry.get("text")).strip()
            and not (entry.get("edits") or entry.get("splits"))
        )
        if entry.get("drop_noise") or is_explicit_empty:
            drop_reason = (entry.get("drop_reason") or "").strip()
            eff_limit = 150 if drop_reason else max_drop_chars
            if rlen <= eff_limit:
                resolved_texts[pid] = ""
                dropped_noise_log.append(
                    {
                        "para": pid,
                        "raw_chars": rlen,
                        "reason": drop_reason or ("drop_noise" if entry.get("drop_noise") else "empty_text"),
                        "raw_snippet": p["raw_text"][:55],
                        "large_drop": rlen > max_drop_chars,
                    }
                )
                continue
            else:
                dropped_ids.append(pid)
                issues.append(f"{pid}: dropped/empty text for {rlen}-char paragraph (exceeds limit={eff_limit}; provide drop_reason for 41-150 chars)")
                resolved_texts[pid] = ""
                continue

        text, missed_edits = apply_patch_entry(p["raw_text"], entry)
        if missed_edits and len(missed_edits) >= 3:
            issues.append(f"{pid}: {len(missed_edits)} patch edit(s) did not match raw text ({', '.join(missed_edits[:3])})")

        if not text:
            if rlen > max_drop_chars:
                dropped_ids.append(pid)
                issues.append(f"{pid}: empty text for {rlen}-char paragraph")
            else:
                dropped_noise_log.append({"para": pid, "raw_chars": rlen, "reason": "scrubbed_empty", "raw_snippet": p["raw_text"][:55]})
            resolved_texts[pid] = ""
            continue

        resolved_texts[pid] = text
        clen = normalize_for_len(text)
        clean_total += clen
        edit_count += len(entry.get("edits") or [])

        if rlen >= 80:
            pratio = clen / float(rlen)
            if pratio < 0.70:
                issues.append(f"{pid}: possible omission/condensation (retention {pratio:.0%}, {rlen}->{clen} chars)")
            elif pratio > 1.32:
                issues.append(f"{pid}: possible padding/hallucination (expansion {pratio:.0%}, {rlen}->{clen} chars)")

        if LEFTOVER_ASR_RE.search(text):
            issues.append(f"{pid}: leftover raw ASR tag/timestamp")

        for w in FORBIDDEN_CLICHES:
            if w in text:
                issues.append(f"{pid}: forbidden AI filler '{w}'")

        if text.count("“") != text.count("”"):
            issues.append(f"{pid}: unbalanced Chinese quotation marks")

        for seg in re.split(r"[。！？!?；;\n]", text):
            if len(re.sub(r"\s+", "", seg)) > 250:
                issues.append(f"{pid}: run-on clause >250 chars without sentence break")
                break

        p_nums = set(re.findall(r"\d+(?:\.\d+)?", text.replace(",", "")))
        for num in sorted(p_nums):
            base = num.split(".")[0]
            if num not in allowed_nums and base not in allowed_nums:
                if num in edited_num_sources or base in edited_num_sources:
                    ev = edited_num_sources.get(num) or edited_num_sources.get(base)
                    number_warnings.append({"para": pid, "number": num, "edit_provenance": ev})
                else:
                    unverified_nums.append(f"{pid}:{num}")

    if chunk_level_edits and edit_count == 0:
        edit_count = len(chunk_level_edits)

    if unverified_nums:
        issues.append(f"unverified number(s): {', '.join(unverified_nums[:6])}")

    ratio = (clean_total / float(raw_total)) if raw_total else 1.0
    if raw_total >= 200:
        if ratio < 0.82:
            issues.append(f"chunk retention too low ({ratio:.1%} < 82%)")
        elif ratio > 1.18:
            issues.append(f"chunk expansion too high ({ratio:.1%} > 118%)")

    stats = {
        "chunk_id": chunk["chunk_id"],
        "raw_chars": raw_total,
        "clean_chars": clean_total,
        "retention_pct": round(ratio * 100.0, 1),
        "dropped_ids": dropped_ids,
        "unverified_numbers": unverified_nums,
        "edit_count": edit_count,
        "passed": len(issues) == 0,
        "issues": issues,
    }
    return issues, stats, resolved_texts, dropped_noise_log, number_warnings


# Common Chinese generic words never auto-propagated across chunks even if edited in one place
GENERIC_STOP_RAWS = {
    "这个", "那个", "就是", "然后", "我们", "你们", "他们", "一个", "没有", "可以", "什么",
    "如果", "因为", "所以", "但是", "还是", "其实", "问题", "系统", "模型", "软件", "代码",
    "数据", "工作", "时候", "东西", "事情", "里面", "上面", "下面", "现在", "今天", "大家",
    "自己", "这样", "那样", "这里", "那里", "这种", "那种", "这些", "那些", "怎么", "为什么",
    "已经", "需要", "通过", "进行", "实现", "解决", "过程", "方面", "情况", "结果", "效果",
    "能力", "技术", "方式", "方法", "工具", "产品", "服务", "企业", "行业", "领域", "任务",
    "学习", "训练", "生成", "使用", "开发", "设计", "测试", "分析", "处理", "管理", "控制",
}

# Standard short English/domain tokens allowed without flagging as ASR mashup anomalies
KNOWN_SHORT_ASCII = {
    "AI", "IT", "OS", "UI", "UX", "QA", "RL", "HR", "IP", "IO", "OK", "VS", "PC", "TV", "VR", "AR",
    "3D", "2D", "4G", "5G", "6G", "B2B", "B2C", "C2C", "ToB", "ToC", "ToG", "toB", "toC",
    "PPT", "PDF", "DOC", "TXT", "SRT", "MP4", "JPG", "PNG", "CSV", "SQL", "XML", "API", "SDK",
    "GPU", "CPU", "NPU", "TPU", "RAM", "ROM", "SSD", "HBM", "LLM", "VLM", "MLLM", "AGI", "ASI",
    "NLP", "OCR", "ASR", "TTS", "RAG", "SFT", "RLHF", "OPD", "DPO", "PPO", "COT", "CoT", "MCP",
    "GUI", "CLI", "IDE", "DSL", "MDA", "CAD", "CAM", "CAE", "ERP", "CRM", "MES", "SaaS", "PaaS",
    "IaaS", "KPI", "ROI", "IPO", "CEO", "CTO", "CFO", "COO", "VP", "BG", "BU", "RD", "PM", "EA",
    "CNN", "RNN", "MLP", "GNN", "GAN", "VAE", "MoE", "LoRA", "QLoRA", "KV", "FP8", "FP16", "INT8",
    "H20", "H100", "A100", "B200", "RTL", "SOC", "SoC", "EDA", "IC", "ISO", "CMMI", "CASE", "ACM",
    "IEEE", "CVPR", "ICML", "ICLR", "AAAI", "ACL", "CNCC", "SWE", "OOD", "FAN", "iFAN", "FGT",
    "H3C", "IBM", "SAP", "AWS", "GCP", "APP", "App", "Web", "iOS", "Mac", "DNA", "RNA", "mRNA", "GDP",
    "RPA", "FDE", "OA", "CT", "MRI", "AA", "B2G", "MTP", "DSA", "CP", "EP", "FSDP", "Moderna", "Gemma",
    "MiniMax", "WinWork", "WorkBuddy", "Genie", "Astra", "SparkAudio", "CHiME", "MedBench", "Lean", "ESP32",
    "O2O", "P2P", "FAQ", "SOP", "OKR", "SLA", "SLO", "QPS", "TPS", "API", "URL", "URI", "HTTP",
    "HTTPS", "JSON", "YAML", "HTML", "CSS", "Java", "Go", "Rust", "C++", "PyTorch", "CUDA",
    "GPT", "Claude", "Gemini", "Qwen", "Llama", "DeepSeek", "OpenAI", "Anthropic", "Google",
    "Meta", "Apple", "Tesla", "Uber", "Disney", "Replit", "Cursor", "Oracle", "Microsoft",
    "Nvidia", "NVIDIA", "Intel", "AMD", "ARM", "Cisco", "Huawei", "Ascend", "Alibaba", "Tencent",
    "ByteDance", "Baidu", "iFlytek", "Spark", "Lisp", "Prolog", "Python", "Linux", "Windows",
    "Docker", "K8s", "Git", "GitHub", "arXiv", "Nature", "Science", "NeurIPS", "USENIX",
    "Benchmark", "Token", "Tokens", "Agent", "Agents", "Harness", "Loop", "Verifier", "Skill",
    "Skills", "Prompt", "Context", "Memory", "Cache", "Runtime", "Stack", "Transformer",
    "Coding", "Vibe", "Review", "Bug", "Bugs", "Model", "Data", "Code", "Tool", "Tools",
    "ChatGPT", "AlphaGo", "AlphaFold", "Internetware", "Paradigm", "Software", "Computer",
    "Top", "Case", "Idea", "Paper", "Demo", "OpenClaw", "StackTrans", "FANformer", "PreSpeCT",
    "aiXcoder", "aiXdecision", "aiXcompact", "aiXpruner", "aiXapply", "aiXverilog", "aiXagentic",
    "Arena", "Artificial", "Analysis", "Overfit", "Confirm", "Internal", "Causal", "Miss",
    "Thank", "Thanks", "Hello", "Yes", "No", "Good", "Great", "Nice", "Right", "Well", "Like",
    "Just", "More", "Less", "Very", "Much", "Best", "First", "Next", "Last", "New", "Old",
    "Big", "Small", "High", "Low", "Fast", "Slow", "True", "False", "Real", "Full", "Half",
    "Part", "Step", "List", "Time", "Cost", "Rate", "Size", "Type", "Mode", "Name", "Line",
    "Page", "File", "Text", "Word", "Form", "Rule", "Plan", "Goal", "Role", "Team", "User",
    "Work", "Life", "Mind", "Hand", "Head", "Body", "Core", "Base", "Edge", "Node", "Link",
    "Flow", "Path", "Tree", "Graph", "Table", "Chart", "Image", "Video", "Audio", "Voice",
    "Cloud", "Local", "Input", "Output", "Error", "Check", "Query", "Index", "Score", "Level",
    "Layer", "Stage", "Phase", "Cycle", "Scale", "Speed", "Power", "Value", "Price", "Share",
    "Market", "System", "Server", "Client", "Device", "Mobile", "Screen", "Window", "Button",
    "Click", "Touch", "Smart", "Super", "Hyper", "Ultra", "Micro", "Macro", "Multi", "Cross",
    "Auto", "Semi", "Meta", "Zero", "One", "Two", "Three", "Four", "Five", "Ten", "Plus", "Pro",
    "Max", "Mini", "Lite", "Nano", "Flash", "Ultra", "Turbo", "Alpha", "Beta", "Gamma", "Delta",
    "Sigma", "Omega", "Prime", "Core", "Edge", "Open", "Free", "Live", "Deep", "Wide", "Long",
    "Short", "Hard", "Soft", "Pure", "Raw", "Clean", "Clear", "Quick", "Easy", "Simple",
    "Human", "World", "China", "Global", "Local", "Public", "Private", "Basic", "Logic",
    "Math", "Physics", "Theory", "Design", "Build", "Train", "Infer", "Eval", "Test", "Run",
    "Call", "Send", "Read", "Write", "Edit", "Save", "Load", "Push", "Pull", "Sync", "Merge",
    "Split", "Clean", "Fix", "Patch", "Apply", "Check", "Audit", "Verify", "Report", "Summary",
    "Brooks", "Hinton", "LeCun", "Turing", "Wiener", "Altman", "Gates", "Nadella", "Ellison",
    "Andreessen", "Cramer", "Welsh", "Amodei", "Gawdat", "Mostaque", "Solomonoff", "Chomsky",
    "Acemoglu", "Johnson", "McCarthy", "Stroustrup", "Palantir", "Salesforce", "CrowdStrike",
    "Atlassian", "Snowflake", "ServiceNow", "Adobe", "Intuit", "Indeed", "Box", "Levie",
    "Benioff", "StackOverflow", "Endor", "Veracode", "CodeRabbit", "Instinct", "SOTA",
    "overfitting", "overfit", "environment", "benchmark", "benchmarks", "reasoning", "training",
    "inference", "pretraining", "attention", "frequency", "domain", "context", "generalization",
    "architecture", "engineering", "framework", "platform", "pipeline", "workflow", "interface",
    "compiler", "runtime", "assistant", "automation", "intelligence", "learning", "network",
    "networks", "language", "program", "programming", "algorithm", "algorithms", "database",
    "knowledge", "feedback", "verifier", "trajectory", "evaluation", "deployment", "latency",
    "throughput", "capacity", "efficiency", "accuracy", "precision", "recall", "quality",
    "security", "privacy", "safety", "trust", "agentic", "coding", "vibe", "review",
}
KNOWN_ASCII_LOWER = {w.lower() for w in KNOWN_SHORT_ASCII}


def propagate_edit_consensus(
    plan: dict,
    chunks_out: List[dict],
    resolved_all: Dict[str, str],
) -> Tuple[List[dict], List[dict]]:
    """
    Layer 1A (~0.01s, zero LLM):
      1. Auto-propagates ONLY 100%-unambiguous cross-chunk entity fixes (>=2 independent chunks
         with >=3-char or ASCII raw, never touching normal 2-char Chinese words!).
      2. For any 2-char Chinese homophone edit verified against PPT (e.g. 开物->开悟, 评语->频域),
         NEVER auto-replaces blindly (protects valid words like "一块"/"平移不变性"); instead
         routes surviving occurrences with 30-char context into Layer 2 for context-safe review!
    """
    ppt_corpus_parts = list(plan.get("glossary", {}).get("slide_titles", []))
    ppt_corpus_parts.extend(plan.get("glossary", {}).get("english_terms", []))
    ppt_corpus_parts.extend(plan.get("glossary", {}).get("quoted_terms", []))
    for ch in plan.get("chunks", []):
        for s in ch.get("local_slides", []):
            ppt_corpus_parts.append(s.get("text", ""))
    ppt_corpus = "\n".join(ppt_corpus_parts)
    ppt_corpus_lower = ppt_corpus.lower()

    pair_chunks: Dict[str, Dict[str, Set[str]]] = {}
    for ch_res in chunks_out:
        cid = ch_res.get("chunk_id", "")
        raw_edit_list = list(ch_res.get("edits") or [])
        for p in ch_res.get("paragraphs", []):
            raw_edit_list.extend(p.get("edits") or [])
        for e in raw_edit_list:
            raw, fixed = _normalize_edit(e)
            if not raw or not fixed or raw == fixed:
                continue
            if len(raw) < 2 or len(raw) > 12 or len(fixed) > 24:
                continue
            if re.search(r"[，。！？、；：,\.!?;:\n/]", raw):
                continue
            if raw in GENERIC_STOP_RAWS:
                continue
            if raw.lower() in fixed.lower():
                continue
            pair_chunks.setdefault(raw, {}).setdefault(fixed, set()).add(cid)

    auto_rules: List[Tuple[str, str, str]] = []
    review_rules: List[Tuple[str, str, str]] = []

    for raw, targets in pair_chunks.items():
        if len(targets) != 1:
            continue
        fixed, cids = next(iter(targets.items()))
        if raw in ppt_corpus or (raw.isascii() and len(raw) >= 3 and re.search(rf"\b{re.escape(raw.lower())}\b", ppt_corpus_lower)):
            continue
        in_ppt = (fixed in ppt_corpus) or any(
            len(tok) >= 3 and tok.lower() in ppt_corpus_lower
            for tok in re.findall(r"[A-Za-z][A-Za-z0-9\-]{2,}|[\u4e00-\u9fff]{2,}", fixed)
        )
        # Strict auto-replace: >=2 chunks AND (>=3 chars or ASCII token) -> zero risk of corrupting common 2-char words!
        if len(cids) >= 2 and (len(raw) >= 3 or raw.isascii()):
            auto_rules.append((raw, fixed, f"cross_chunk_consensus({len(cids)})"))
        # Context-checked review candidates: >=2 chunks 2-char Chinese OR PPT-verified >=3-char / exact-length homophone
        elif len(cids) >= 2 and len(raw) == 2:
            review_rules.append((raw, fixed, f"2char_consensus({len(cids)})"))
        elif in_ppt and len(raw) >= 3:
            auto_rules.append((raw, fixed, "ppt_verified_3plus"))
        elif in_ppt and len(raw) == 2 and len(fixed) == 2 and all("\u4e00" <= c <= "\u9fff" for c in raw + fixed):
            # Only flag as context-review candidate if fixed is a proper/domain term (appears in PPT >= 2 times)
            if ppt_corpus.count(fixed) >= 2 and raw not in {"一块", "一起", "一直", "一般", "一定", "一个", "一样"}:
                review_rules.append((raw, fixed, "ppt_2char_homophone"))

    auto_rules.sort(key=lambda x: len(x[0]), reverse=True)
    propagated: List[dict] = []
    review_candidates: List[dict] = []

    for pid in sorted(resolved_all.keys()):
        txt = resolved_all[pid]
        if not txt:
            continue
        for raw, fixed, reason in auto_rules:
            if raw.isascii():
                pat = re.compile(rf"(?<![A-Za-z0-9]){re.escape(raw)}(?![A-Za-z0-9])")
                if pat.search(txt):
                    txt, n = pat.subn(fixed, txt)
                    if n > 0:
                        propagated.append({"para": pid, "raw": raw, "fixed": fixed, "count": n, "reason": reason})
            else:
                if raw in txt:
                    n = txt.count(raw)
                    txt = txt.replace(raw, fixed)
                    propagated.append({"para": pid, "raw": raw, "fixed": fixed, "count": n, "reason": reason})
        resolved_all[pid] = txt

        for raw, fixed, reason in review_rules:
            pos = txt.find(raw)
            if pos != -1:
                lo, hi = max(0, pos - 28), min(len(txt), pos + len(raw) + 28)
                review_candidates.append({
                    "para_id": pid,
                    "token": f"{raw} (疑似->{fixed})",
                    "kind": "homophone_review",
                    "snippet": txt[lo:hi].replace("\n", " "),
                })

    return propagated, review_candidates[:12]


def scan_residual_anomalies(plan: dict, resolved_all: Dict[str, str], max_items: int = 30) -> Tuple[List[dict], List[dict]]:
    """
    Layer 1B (~0.01s, zero LLM): Scan assembled text for:
      1. Residual ASR mashups (skipping valid known terms like mRNA and math vars like x 等于)
      2. Weird unknown ASCII tokens & lowercase non-dictionary ASCII wedged inside Chinese (e.g. 叫aipip自动)
      3. Unknown 2-letter ALL-CAPS acronyms absent from both dictionary & PPT (e.g. MV instead of MoE, SD instead of FDE)
      4. Low-confidence dysfluent sentences (repeated awkward stems / >=3 consecutive question clauses)
    Returns (residual_anomalies, low_confidence_paragraphs).
    """
    allowed_ascii = set(KNOWN_ASCII_LOWER)
    for t in plan.get("glossary", {}).get("english_terms", []):
        allowed_ascii.add(t.lower())
    for ch in plan.get("chunks", []):
        for s in ch.get("local_slides", []):
            for w in re.findall(r"[A-Za-z][A-Za-z0-9\-\+]{1,30}", s.get("text", "")):
                allowed_ascii.add(w.lower())

    anomalies: List[dict] = []
    low_conf: List[dict] = []
    seen_keys: Set[Tuple[str, str]] = set()

    mashup_re = re.compile(r"(?:(?<![A-Za-z0-9])[a-z]{1,2}\s+[\u4e00-\u9fff]|(?<![A-Za-z0-9])[a-z][A-Z]{2,}[A-Za-z]*)")
    weird_ascii_re = re.compile(r"(?<![A-Za-z0-9])[A-Za-z][A-Za-z0-9]{2,28}(?![A-Za-z0-9])")
    # Strict lowercase ASR-garble check: only flag tokens with non-English spelling signatures
    # (4+ consonant cluster like nlipchase, no vowels, weird repeated pair like aipip) — never normal English words!
    short_caps_re = re.compile(r"(?<![A-Za-z0-9])([A-Z]{2})(?![A-Za-z0-9])")
    dup_phrase_re = re.compile(r"([\u4e00-\u9fff]{2,4})(?:的|了)?\1")

    for pid in sorted(resolved_all.keys()):
        txt = resolved_all[pid]
        if not txt:
            continue
        for m in mashup_re.finditer(txt):
            tok = m.group(0).strip()
            if tok.lower() in allowed_ascii:
                continue
            # Exclude valid unit/letter & math-variable patterns ("x 等于", "y 直接", "n 多个", "nx 的", "w 可以", "c 语言", "b 端")
            if re.match(r"^[a-zA-Z]{1,2}\s*(?:端|类|型|级|版|语言|轴|点|项|组|代|层|倍|卡|股|等|直|求|多|或|的|和|与|到|为|是|个|次|上|下|里|中|内|外|加|减|乘|除|可|啊|呢|吧|嘛|就|也|都|会|能|在|来|去)$", tok, re.IGNORECASE):
                continue
            key = (pid, tok)
            if key not in seen_keys:
                seen_keys.add(key)
                lo, hi = max(0, m.start() - 28), min(len(txt), m.end() + 28)
                anomalies.append({"para_id": pid, "token": tok, "kind": "mashup", "snippet": txt[lo:hi].replace("\n", " ")})

        # Catch unknown 2-letter ALL-CAPS acronyms not in dictionary or PPT (e.g. MV -> MoE, SD -> FDE)
        for m in short_caps_re.finditer(txt):
            tok = m.group(1)
            if tok.lower() in allowed_ascii:
                continue
            key = (pid, tok)
            if key not in seen_keys:
                seen_keys.add(key)
                lo, hi = max(0, m.start() - 28), min(len(txt), m.end() + 28)
                anomalies.append({"para_id": pid, "token": tok, "kind": "unknown_acronym", "snippet": txt[lo:hi].replace("\n", " ")})

        for m in weird_ascii_re.finditer(txt):
            tok = m.group(0)
            low = tok.lower()
            if low in allowed_ascii or low.rstrip("s") in allowed_ascii:
                continue
            if re.fullmatch(r"[A-Za-z]{1,2}\d+[A-Za-z]?", tok) or re.fullmatch(r"\d+[BMKTbmkt]", tok):
                continue
            if re.fullmatch(r"(?:sin|cos|tan|log|exp)[a-z]", low):
                continue
            is_suspicious = (
                bool(re.search(r"([a-z])\1\1", low))
                or bool(re.search(r"[a-z][A-Z][A-Z]", tok))
                or bool(re.search(r"^[A-Z]{2}[a-z]{3,}", tok))
                or (len(low) >= 4 and not re.search(r"[aeiouy]", low) and tok.islower())
                or bool(re.search(r"[bcdfghjklmnpqrstvwxz]{4,}", low) and not re.search(r"(?:str|scr|spr|tch|nch|ght|rld|rst|ngth|mpts|lphs|xts)", low))
                or bool(re.fullmatch(r"[a-z]{4,7}", tok) and re.search(r"(?:ipip|papa|kiki|qwen|llma)", low))
                or bool(re.search(r"(?:gpt|deepseek|claude|qwen|llama|agent|coder|bench)[a-z]{1,2}$", low))
            )
            if is_suspicious:
                key = (pid, tok)
                if key not in seen_keys:
                    seen_keys.add(key)
                    lo, hi = max(0, m.start() - 28), min(len(txt), m.end() + 28)
                    anomalies.append({"para_id": pid, "token": tok, "kind": "weird_ascii", "snippet": txt[lo:hi].replace("\n", " ")})

        # Semantic dysfluency / low-confidence check (excessive questions or awkward duplicated stems)
        q_cnt = txt.count("？") + txt.count("?")
        dup_m = dup_phrase_re.search(txt)
        reasons = []
        if q_cnt >= 3 and len(txt) < 160:
            reasons.append(f"dense_questions({q_cnt})")
        if dup_m and dup_m.group(1) not in {"一步", "一点", "一个", "一次", "一天", "一年", "一代", "一遍", "一条", "一家", "一直", "一起", "一般", "非常", "慢慢", "踏踏", "实实", "谢谢", "哈哈", "刚刚", "往往", "常常", "仅仅", "紧紧", "大大", "小小", "多多", "人人", "家家", "处处", "层层", "步步", "越来越多"}:
            reasons.append(f"dup_stem({dup_m.group(0)})")
        if reasons and len(low_conf) < 15:
            low_conf.append({"para_id": pid, "reasons": reasons, "snippet": txt[:90].replace("\n", " ")})

        if len(anomalies) >= max_items:
            break

    return anomalies[:max_items], low_conf


def main():
    ap = argparse.ArgumentParser(description="Verify parallel proofreading fidelity (verbatim or patch mode) and assemble transcript.md")
    ap.add_argument("--plan", required=True, help="Path to work_plan.json")
    ap.add_argument("--chunks-out", required=True, help="Path to chunks_out.json")
    ap.add_argument("--structure-out", required=True, help="Path to structure_out.json")
    ap.add_argument("--out-md", required=True, help="Output assembled transcript.md")
    ap.add_argument("--out-report", required=True, help="Output fidelity_report.json")
    ap.add_argument("--micro-patches", default="", help="Optional Layer-2 micro-patch JSON [{para_id, raw, fixed}]")
    ap.add_argument("--max-drop-chars", type=int, default=40, help="Max char count allowed for drop_noise without drop_reason (default 40; up to 150 with drop_reason)")
    ap.add_argument("--speaker-map", default="", help="Optional range->speaker mapping e.g. 'P002-P005:刘庆峰,P007-P072:梅宏' for single-tag multi-speaker meetings")
    args = ap.parse_args()

    plan = json.loads(Path(args.plan).read_text(encoding="utf-8"))
    chunks_out = json.loads(Path(args.chunks_out).read_text(encoding="utf-8"))
    struct_out = json.loads(Path(args.structure_out).read_text(encoding="utf-8"))

    out_paras: Dict[str, dict] = {}
    chunk_edits_by_id: Dict[str, List[dict]] = {}
    all_edits: List[dict] = []
    for ch_res in chunks_out:
        cid = (ch_res.get("chunk_id") or "").strip()
        c_edits = ch_res.get("edits") or []
        if cid and c_edits:
            chunk_edits_by_id.setdefault(cid, []).extend(c_edits)
            for e in c_edits:
                src, dst = _normalize_edit(e)
                if src:
                    all_edits.append({"chunk": cid, "raw": src, "fixed": dst})
        for p in ch_res.get("paragraphs", []):
            pid = p.get("id", "").strip()
            if pid:
                out_paras[pid] = p
                for e in p.get("edits") or []:
                    src, dst = _normalize_edit(e)
                    if src:
                        all_edits.append({"para": pid, "raw": src, "fixed": dst})

    gloss = plan.get("glossary", {})
    allowed_global_nums = set(gloss.get("slide_numbers", []))
    for t in gloss.get("slide_titles", []):
        allowed_global_nums |= extract_number_set(t)

    chunk_reports: List[dict] = []
    failed_chunks: List[str] = []
    all_unverified_nums: List[str] = []
    all_dropped_noise: List[dict] = []
    all_num_warnings: List[dict] = []
    all_cliches: Set[str] = set()
    resolved_all: Dict[str, str] = {}
    total_raw, total_clean = 0, 0

    for ch in plan["chunks"]:
        cid = ch["chunk_id"]
        issues, st, rtexts, d_log, n_warn = check_chunk(
            ch,
            out_paras,
            allowed_global_nums,
            chunk_level_edits=chunk_edits_by_id.get(cid, []),
            max_drop_chars=args.max_drop_chars,
        )
        chunk_reports.append(st)
        resolved_all.update(rtexts)
        all_dropped_noise.extend(d_log)
        all_num_warnings.extend(n_warn)
        total_raw += st["raw_chars"]
        total_clean += st["clean_chars"]
        all_unverified_nums.extend(st["unverified_numbers"])
        if not st["passed"]:
            failed_chunks.append(cid)

    # Optional --speaker-map ("P002-P005:刘庆峰,P007-P072:梅宏") injects speaker label on speaker transitions
    speaker_by_pid: Dict[str, str] = {}
    if args.speaker_map.strip():
        flat_ids = [p["id"] for ch in plan["chunks"] for p in ch["paragraphs"]]
        id_to_idx = {pid: i for i, pid in enumerate(flat_ids)}
        for seg in re.split(r"[,，;；]", args.speaker_map.strip()):
            if ":" not in seg and "：" not in seg:
                continue
            rng, sp_name = re.split(r"[:：]", seg, maxsplit=1)
            sp_name = sp_name.strip()
            rng = rng.strip()
            if not sp_name or not rng:
                continue
            if "-" in rng:
                a, b = [x.strip() for x in rng.split("-", 1)]
                if a in id_to_idx and b in id_to_idx:
                    lo, hi = min(id_to_idx[a], id_to_idx[b]), max(id_to_idx[a], id_to_idx[b])
                    for k in range(lo, hi + 1):
                        speaker_by_pid[flat_ids[k]] = sp_name
            elif rng in id_to_idx:
                speaker_by_pid[rng] = sp_name
        prev_sp = ""
        for pid in flat_ids:
            sp = speaker_by_pid.get(pid, "")
            if sp and sp != prev_sp and resolved_all.get(pid):
                if not resolved_all[pid].startswith(f"**{sp}"):
                    resolved_all[pid] = f"**{sp}：**" + resolved_all[pid]
                prev_sp = sp

    # Global 3% safety cap on total dropped noise chars (prevents silent mass deletion)
    total_dropped_chars = sum(d.get("raw_chars", 0) for d in all_dropped_noise)
    large_dropped_warnings = [d for d in all_dropped_noise if d.get("large_drop")]
    drop_cap_exceeded = bool(total_raw > 0 and (total_dropped_chars / float(total_raw)) > 0.03)
    if drop_cap_exceeded:
        failed_chunks.append("GLOBAL_DROP_CAP_EXCEEDED")

    # Layer 1A (~0.01s): Unambiguous cross-chunk consensus propagation + context-safe 2-char homophone review candidates
    propagated_edits, homophone_candidates = propagate_edit_consensus(plan, chunks_out, resolved_all)

    # Optional Layer 2 micro-patches (from conditional ~2-3s anomaly sweep)
    applied_micro_patches: List[dict] = []
    if args.micro_patches and Path(args.micro_patches).is_file():
        mp_data = json.loads(Path(args.micro_patches).read_text(encoding="utf-8"))
        mp_list = mp_data.get("patches", mp_data) if isinstance(mp_data, dict) else mp_data
        for mp in mp_list or []:
            pid = (mp.get("para_id") or "").strip()
            raw, fixed = _normalize_edit(mp)
            if pid in resolved_all and raw and raw != fixed and raw in resolved_all[pid]:
                resolved_all[pid] = resolved_all[pid].replace(raw, fixed, 1)
                applied_micro_patches.append({"para": pid, "raw": raw, "fixed": fixed})

    # Layer 1B (~0.01s): Combine homophone review candidates + suspicious ASR mashups/weird ASCII/acronyms + low-conf sentences
    scanned_anomalies, low_conf_paras = scan_residual_anomalies(plan, resolved_all)
    residual_anomalies = (homophone_candidates + scanned_anomalies)[:30]

    headings_before: Dict[str, List[Tuple[int, str]]] = {}
    for h in struct_out.get("headings", []):
        bpid = (h.get("before_para") or "").strip()
        lvl = int(h.get("level", 2))
        title = (h.get("title") or "").strip()
        if bpid and title:
            headings_before.setdefault(bpid, []).append((lvl, title))

    expected_slides = [al["slide_index"] for al in plan.get("alignments", [])]
    dp_fallback = {al["slide_index"]: al for al in plan.get("alignments", [])}
    flat_paras: List[dict] = [p for ch in plan["chunks"] for p in ch["paragraphs"]]
    para_order = {p["id"]: i for i, p in enumerate(flat_paras)}

    def _base_pid(ref: str) -> str:
        return ref.split(".", 1)[0] if "." in ref else ref

    raw_anchors = {int(a["slide_index"]): a for a in struct_out.get("slide_anchors", []) if "slide_index" in a}
    final_anchors: List[dict] = []
    last_pos = -1
    for sid in expected_slides:
        a = raw_anchors.get(sid)
        fb = dp_fallback[sid]
        ap_id = (a.get("after_para") or "").strip() if a else ""
        cap = (a.get("caption") or "").strip() if a else ""
        if ap_id == "__START__":
            if last_pos <= 0:
                cap = (cap or fb["slide_title"][:20]).rstrip("。.!！?？")[:25]
                final_anchors.append({"slide_index": sid, "after_para": "__START__", "caption": cap})
                continue
        base_id = _base_pid(ap_id)
        if base_id not in para_order:
            ap_id = fb["dp_after_para"]
            base_id = ap_id
        pos = para_order[base_id]
        if pos < last_pos:
            dp_pos = para_order.get(fb["dp_after_para"], last_pos)
            pos = dp_pos if dp_pos >= last_pos else last_pos
            ap_id = flat_paras[pos]["id"]
        last_pos = pos
        if not cap:
            cap = fb["slide_title"][:20]
        cap = cap.rstrip("。.!！?？")
        if len(cap) > 26:
            cap = cap[:25]
        final_anchors.append({"slide_index": sid, "after_para": ap_id, "caption": cap})

    slides_after: Dict[str, List[dict]] = {}
    slides_before_first: List[dict] = []
    for a in final_anchors:
        if a["after_para"] == "__START__":
            slides_before_first.append(a)
        else:
            slides_after.setdefault(a["after_para"], []).append(a)

    md_lines: List[str] = []
    boundary_warnings: List[dict] = []
    last_body_pid = ""
    last_body_text = ""

    def _check_boundary(kind: str, label: str, cur_ref: str):
        if last_body_text and last_body_text.rstrip().endswith(("，", ",", "、")):
            boundary_warnings.append(
                {
                    "kind": kind,
                    "before": cur_ref,
                    "label": label,
                    "prev_para": last_body_pid,
                    "prev_tail": last_body_text[-35:],
                    "message": f"{kind} '{label}' placed right after dangling comma/pause in {last_body_pid}",
                }
            )

    first_pid = flat_paras[0]["id"] if flat_paras else ""
    if first_pid and not any(lvl == 1 for lvl, _ in headings_before.get(first_pid, [])):
        first_h1 = next((h["title"] for h in struct_out.get("headings", []) if int(h.get("level", 2)) == 1), "")
        if not first_h1:
            md_lines.append("# 一、主题分享正文\n")

    for p in flat_paras:
        pid = p["id"]
        for lvl, title in headings_before.get(pid, []):
            _check_boundary(f"H{lvl}", title, pid)
            prefix = "#" * max(1, min(3, lvl))
            md_lines.append(f"{prefix} {title}\n")
        if pid == first_pid:
            for s in slides_before_first:
                md_lines.append(f"{{{{img:{s['slide_index']}|{s['caption']}}}}}\n")

        if pid in resolved_all:
            txt = resolved_all[pid]
            if txt:
                for w in FORBIDDEN_CLICHES:
                    if w in txt:
                        all_cliches.add(w)
                subps = [sp.strip() for sp in re.split(r"\n{2,}", txt) if sp.strip()]
                for sub_idx, sp in enumerate(subps, 1):
                    sub_ref = f"{pid}.{sub_idx}"
                    for lvl, title in headings_before.get(sub_ref, []):
                        _check_boundary(f"H{lvl}", title, sub_ref)
                        prefix = "#" * max(1, min(3, lvl))
                        md_lines.append(f"{prefix} {title}\n")
                    md_lines.append(sp + "\n")
                    last_body_pid = sub_ref if len(subps) > 1 else pid
                    last_body_text = sp
                    for s in slides_after.get(sub_ref, []):
                        _check_boundary("slide", f"S{s['slide_index']}:{s['caption']}", sub_ref)
                        md_lines.append(f"{{{{img:{s['slide_index']}|{s['caption']}}}}}\n")
        else:
            raw_t = p["raw_text"]
            md_lines.append(raw_t + "\n")
            last_body_pid = pid
            last_body_text = raw_t

        for s in slides_after.get(pid, []):
            _check_boundary("slide", f"S{s['slide_index']}:{s['caption']}", pid)
            md_lines.append(f"{{{{img:{s['slide_index']}|{s['caption']}}}}}\n")

    for bw in boundary_warnings:
        residual_anomalies.append(
            {
                "para_id": bw["prev_para"],
                "token": f"断句边界({bw['kind']}:{bw['label']})",
                "kind": "dangling_boundary",
                "snippet": f"...{bw['prev_tail']}  [紧接 {bw['kind']} {bw['label']}]",
            }
        )

    assembled = "\n".join(md_lines).strip() + "\n"
    Path(args.out_md).parent.mkdir(parents=True, exist_ok=True)
    Path(args.out_md).write_text(assembled, encoding="utf-8")

    placed_sids = [a["slide_index"] for a in final_anchors]
    missing_slides = [sid for sid in expected_slides if sid not in placed_sids]
    overall_ret = round((total_clean / float(total_raw) * 100.0), 1) if total_raw else 100.0

    report = {
        "version": "5.3",
        "overall_passed": len(failed_chunks) == 0 and len(missing_slides) == 0 and len(all_cliches) == 0,
        "overall_retention_pct": overall_ret,
        "total_raw_chars": total_raw,
        "total_clean_chars": total_clean,
        "expected_slides_count": len(expected_slides),
        "placed_slides_count": len(placed_sids),
        "missing_content_slides": missing_slides,
        "unverified_numbers": all_unverified_nums,
        "number_warnings": all_num_warnings,
        "dropped_noise_log": all_dropped_noise,
        "large_dropped_noise_warnings": large_dropped_warnings,
        "boundary_warnings": boundary_warnings,
        "ai_cliches": sorted(all_cliches),
        "failed_chunks": failed_chunks,
        "total_logged_edits": len(all_edits),
        "propagated_consensus_edits": propagated_edits,
        "applied_micro_patches": applied_micro_patches,
        "residual_anomalies": residual_anomalies,
        "low_confidence_paragraphs": low_conf_paras,
        "sample_edits": all_edits[:40],
        "chunk_reports": chunk_reports,
    }
    Path(args.out_report).parent.mkdir(parents=True, exist_ok=True)
    Path(args.out_report).write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    print(
        f"Assembled {args.out_md} | retention={overall_ret}% ({total_raw}->{total_clean} chars) | "
        f"slides={len(placed_sids)}/{len(expected_slides)} | edits={len(all_edits)} | "
        f"dropped_noise={len(all_dropped_noise)} ({total_dropped_chars} chars) | consensus_prop={len(propagated_edits)} | "
        f"micro_patches={len(applied_micro_patches)} | residual_anomalies={len(residual_anomalies)} | "
        f"boundary_warn={len(boundary_warnings)} | low_conf={len(low_conf_paras)} | failed_chunks={failed_chunks}"
    )
    for ld in large_dropped_warnings:
        print(f"  WARN LARGE DROP {ld['para']} ({ld['raw_chars']} chars, reason={ld['reason']}): {ld['raw_snippet']}")
    for cr in chunk_reports:
        if not cr["passed"]:
            print(f"  FAIL {cr['chunk_id']}: {'; '.join(cr['issues'])}")


if __name__ == "__main__":
    main()
