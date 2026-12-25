# -*- coding: utf-8 -*-
"""「选择正文」AI 重写/扩写/缩写（2026-12-03 新增）

调 OpenAI 兼容 chat/completions 接口，纯 stdlib（urllib），零新增依赖。
配置读取 backend/.env（KEY=VALUE 三行），系统环境变量兜底：
  AI_BASE_URL  如 https://api.deepseek.com/v1（不含 /chat/completions）
  AI_API_KEY   密钥
  AI_MODEL     模型名，如 deepseek-chat
每次请求现读 .env，改完直接生效，无需重启后端。
"""
import json
import os
import re
import urllib.error
import urllib.request

_ENV_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), ".env")
_TIMEOUT = 120  # 秒（maas 类网关首包/排队可能较慢，留足余量）

_MODE_PROMPT = {
    "rewrite": "对下述段落进行重写：保持原意，润色措辞使其更符合公路项目安全性评价报告的规范书面表达。",
    "expand": "对下述段落进行扩写：在原有内容基础上适度充实细化（可补充一般性工程解释），长度约为原文的1.5~2倍。",
    "condense": "对下述段落进行缩写：压缩冗长表述，保留全部关键信息与数据，长度不超过约原文的三分之二。",
    "table": ("把下述段落整理为一个标准 Markdown 表格：提炼其中的对象、指标、要点，按语义分成 2~5 列；"
              "第一行为表头，第二行为分隔行（形如 | --- | --- |），其余每行为数据行；"
              "每一行都必须以 | 开头、以 | 结尾，各行列数一致；单元格内不得换行、不得出现竖线；"
              "表格内容必须全部来自原文，不得增删数字、桩号与结论。"
              "若该段内容不适合表格化（例如仅是单句结论、无法拆分为行列结构），"
              "则只输出 NOTABLE 这一个词，不要输出其他任何内容。"),
    "flow": ("把下述段落中的工作、处理或评价过程提炼为流程步骤，输出【一行】文本箭头链，"
             "格式严格为：步骤一 → 步骤二 → 步骤三（3~9 步，每步不超过 15 个字）；"
             "只用原文信息提炼，不得编造步骤；只输出这一行，不要编号、不要解释、不要表格、不要代码块。"
             "若该段没有流程性内容，则只输出 NOTOFLOW 这一个词，不要输出其他任何内容。"),
}

_RULES = ("硬性规则：数字、桩号、指标、规范名称及条文编号、结论性判断必须与原文完全一致，"
          "不得新增、删除或改动；不得改变段落性质（评价→评价、建议→建议）。"
          "直接输出处理结果（段落文本，或按任务要求的 Markdown 表格 / 箭头链），"
          "不要任何解释、引号、代码块围栏或标题。")


_SEP_RE = re.compile(r"^\|(\s*:?-{2,}:?\s*\|)+$")
_NUM_PREFIX_RE = re.compile(r"^\s*(?:\d+[\.、)）]|[（(]\d+[）)]|[-*•])\s*")



def _plain(text):
    """去行内格式标记（规则同 generator.docx_gen._md_inline_plain）。"""
    t = re.sub(r"\*\*(.+?)\*\*", r"\1", text)
    t = re.sub(r"\*([^*\n]+)\*", r"\1", t)
    return re.sub(r"<u>(.*?)</u>", r"\1", t, flags=re.S)

def _strip_fences(s):
    """剥掉模型偶尔仍会加的 ``` 代码块围栏。"""
    s = s.strip()
    if s.startswith("```"):
        lines = s.splitlines()
        if lines and lines[0].strip().startswith("```"):
            lines = lines[1:]
        if lines and lines[-1].strip() == "```":
            lines = lines[:-1]
        s = "\n".join(lines).strip()
    return s


def _clean_table(out):
    """校验并规整 Markdown 表格输出。返回 (True, 表格文本) 或 (False, 错误信息)。"""
    s = _strip_fences(out)
    if "NOTABLE" in s.upper():
        return False, "该段内容不适合表格化（无法拆分为行列结构），未做修改"
    lines = [ln.strip() for ln in s.splitlines() if ln.strip()]
    if not lines:
        return False, "AI 未返回表格内容，请重试"
    if any(not ln.startswith("|") for ln in lines):
        return False, "AI 返回内容不是标准表格，请重试"
    if len(lines) < 3:
        return False, "AI 返回的表格行数不足（至少需表头+分隔行+1 行数据），请重试"
    if not _SEP_RE.match(lines[1]):
        return False, "AI 返回的表格缺少合法的分隔行（| --- | ... |），请重试"
    cols = len(lines[0].split("|"))
    if any(len(ln.split("|")) != cols for ln in lines):
        return False, "AI 返回的表格各行列数不一致，请重试"
    return True, "\n".join(lines)


def _clean_flow(out):
    """校验并规整流程箭头链（单行：步骤一 → 步骤二 → …）。"""
    s = _strip_fences(out)
    if "NOTOFLOW" in s.upper():
        return False, "该段内容没有可提炼的流程步骤，未做修改"
    s = re.sub(r"\s*(?:->|=>|-->|—>)\s*", " → ", s)  # 统一箭头写法
    parts = []
    for ln in s.splitlines():
        ln = _NUM_PREFIX_RE.sub("", ln.strip())
        ln = ln.strip(" →").strip()
        if ln:
            parts.append(ln)
    text = " → ".join(parts)
    if "|" in text:
        return False, "AI 返回的流程内容混入表格符号，请重试"
    if "→" not in text:
        return False, "AI 未能提取出流程步骤，请重试"
    if len(text) > 300:
        return False, "AI 返回的流程内容过长，请重试"
    return True, text


def _postprocess(mode, out):
    if mode == "table":
        return _clean_table(out)
    if mode == "flow":
        return _clean_flow(out)
    return True, out


def _load_cfg():
    cfg = {k: os.environ.get(k, "").strip()
           for k in ("AI_BASE_URL", "AI_API_KEY", "AI_MODEL")}
    if os.path.exists(_ENV_PATH):
        with open(_ENV_PATH, encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                k, _, v = line.partition("=")
                k, v = k.strip(), v.strip().strip("\"'")
                if k in cfg and v:
                    cfg[k] = v
    return cfg


def ai_text(mode, text):
    """处理一段选中正文。返回 (True, 结果文本) 或 (False, 错误信息)。"""
    cfg = _load_cfg()
    if not (cfg["AI_BASE_URL"] and cfg["AI_API_KEY"] and cfg["AI_MODEL"]):
        return False, "AI 服务未配置：请在 backend/.env 填写 AI_BASE_URL / AI_API_KEY / AI_MODEL 后重试（配置每次请求现读，无需重启）"
    if mode not in _MODE_PROMPT:
        return False, "不支持的操作类型：%s" % mode
    plain = _plain(str(text)).strip()
    if not plain:
        return False, "选中内容为空"

    url = cfg["AI_BASE_URL"].rstrip("/") + "/chat/completions"
    body = json.dumps({
        "model": cfg["AI_MODEL"],
        "temperature": 0.3,
        "messages": [
            {"role": "system",
             "content": "你是公路项目安全性评价报告的编辑助手。" + _RULES},
            {"role": "user",
             "content": _MODE_PROMPT[mode] + "\n\n原文：\n" + plain},
        ],
    }, ensure_ascii=False).encode("utf-8")
    req = urllib.request.Request(url, data=body, headers={
        "Content-Type": "application/json",
        "Authorization": "Bearer " + cfg["AI_API_KEY"],
    })
    try:
        with urllib.request.urlopen(req, timeout=_TIMEOUT) as r:
            data = json.loads(r.read().decode("utf-8"))
        out = str(data["choices"][0]["message"]["content"]).strip()
    except urllib.error.HTTPError as e:
        detail = e.read().decode("utf-8", "ignore")[:300]
        return False, "AI 服务返回 HTTP %d：%s" % (e.code, detail or e.reason)
    except urllib.error.URLError as e:
        return False, "无法连接 AI 服务：%s" % e.reason
    except (TimeoutError, OSError) as e:
        # urlopen 建连后等响应阶段超时抛 TimeoutError（非 URLError 子类）
        return False, "AI 服务响应超时（%d 秒），请稍后重试" % _TIMEOUT
    except (KeyError, IndexError, ValueError):
        return False, "AI 服务返回格式异常（非 OpenAI 兼容响应）"
    if not out:
        return False, "AI 返回内容为空"
    return _postprocess(mode, out)
