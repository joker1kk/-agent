import os
import re
from typing import Any
from urllib.parse import urljoin, urlparse, urldefrag
from datetime import datetime
from pathlib import Path

import requests
from bs4 import BeautifulSoup
from dotenv import load_dotenv
from openpyxl import load_workbook
from langchain.agents import create_agent
from langchain_core.tools import tool
from langchain_openai import ChatOpenAI

# =========================================================
# 1. 环境配置
# =========================================================
BASE_DIR = Path(__file__).resolve().parent
load_dotenv(BASE_DIR / ".env")

OPENAI_API_KEY = os.getenv("OPENAI_API_KEY", "").strip()
OPENAI_API_BASE = os.getenv("OPENAI_API_BASE", "https://api.siliconflow.cn/v1").strip()
MODEL_NAME = os.getenv("MODEL_NAME", "deepseek-ai/DeepSeek-V3").strip() or "deepseek-ai/DeepSeek-V3"
CROSSREF_MAILTO = os.getenv("CROSSREF_MAILTO", "").strip()
DEFAULT_SCHOOLS_XLSX = BASE_DIR / "schools.xlsx"
BLOCKING_PROXY_VALUES = {
    "http://127.0.0.1:9",
    "https://127.0.0.1:9",
    "http://localhost:9",
    "https://localhost:9",
}

SCHOOL_CONFIG: dict[str, dict] = {}
SEED_URL_TO_CONFIG: dict[str, dict] = {}  # 入口页URL -> config row（用于 fetch_faculty_seed_page 自动获取策略）
AGENT_INSTANCE = None

CURRENT_YEAR = datetime.now().year
RECENT_YEARS = {str(CURRENT_YEAR), str(CURRENT_YEAR - 1), str(CURRENT_YEAR - 2)}

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    )
}

SESSION = requests.Session()
SESSION.headers.update(HEADERS)

if OPENAI_API_KEY:
    os.environ["OPENAI_API_KEY"] = OPENAI_API_KEY
if OPENAI_API_BASE:
    os.environ["OPENAI_API_BASE"] = OPENAI_API_BASE

NEGATIVE_PAGE_KEYWORDS = [
    "研究队伍", "按研究方向", "研究方向", "师资队伍", "教师列表", "教师名录", "教师风采",
    "faculty", "people", "members", "member", "teacher list", "directory", "list"
]

PERSONAL_PAGE_KEYWORDS = [
    "个人主页", "主页", "个人简介", "教师主页", "教师个人主页", "profile", "homepage",
    "基本信息", "个人信息", "联系方式", "电子邮箱", "邮箱", "办公地点", "研究方向",
    "教育经历", "工作经历", "学习经历", "发表论文", "科研项目", "招生", "代表性论文"
]

TEAM_PAGE_KEYWORDS = [
    "实验室", "团队", "课题组", "研究组", "实验中心", "lab", "group", "team"
]

PUBLICATION_PAGE_KEYWORDS = [
    "publication", "publications", "paper", "papers", "selected publications",
    "发表成果", "论文", "论文发表", "学术成果", "出版物", "代表作"
]

LIST_PAGE_KEYWORDS = [
    "教师", "导师", "faculty", "people", "member", "members", "师资", "研究队伍"
]

TITLE_SUFFIXES = [
    "教授", "副教授", "讲师", "研究员", "副研究员", "助理教授", "特聘研究员", "博士后", "老师"
]

PERSONAL_PATH_HINTS = [
    "/~", "/people/", "/person/", "/faculty/", "/teacher/", "/teachers/", "/profile/",
    "/homepage/", "/home/", "/js/", "/szdw/", "/info/", "/id/"
]

NEGATIVE_PATH_HINTS = [
    "/list", "/lists", "/index", "/intro", "/about", "/news", "/notice", "/article", "/content"
]

CHINESE_NAME_PATTERN = re.compile(
    r"(?:^|\b)([\u4e00-\u9fff]{2,4})(?:教授|副教授|讲师|研究员|副研究员|助理教授|老师)?(?:$|\b)"
)
ENGLISH_NAME_PATTERN = re.compile(
    r"\b([A-Z][a-z]+(?:\s+[A-Z][a-z]+){1,3})\b"
)
EMAIL_PATTERN = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")


# =========================================================
# 2. Excel 配置读取（兼容旧表头 + 支持升级版字段）
# =========================================================
def _split_semi(s: str) -> list[str]:
    return [x.strip() for x in str(s or "").split(";") if str(x).strip()]


def ensure_model_credentials() -> None:
    if not os.getenv("OPENAI_API_KEY", "").strip():
        raise RuntimeError("未检测到 OPENAI_API_KEY，请先在 .env 或系统环境变量中配置。")


def clear_blocking_proxy_placeholders() -> None:
    for proxy_key in ("HTTP_PROXY", "HTTPS_PROXY", "ALL_PROXY", "GIT_HTTP_PROXY", "GIT_HTTPS_PROXY"):
        proxy_value = os.environ.get(proxy_key, "").strip().lower().rstrip("/")
        if proxy_value in BLOCKING_PROXY_VALUES:
            os.environ.pop(proxy_key, None)


def resolve_project_path(path: str | Path) -> Path:
    candidate = Path(path)
    if not candidate.is_absolute():
        candidate = BASE_DIR / candidate
    return candidate


def load_school_config_from_xlsx(xlsx_path: str = "schools.xlsx") -> dict:
    """
    兼容两种格式：
    旧版表头：
      学校 | 院系 | 教师入口页URL(可多个;分隔) | 域名白名单(可多个;分隔) | 备注 | 启用(Y/N)

    升级版表头（推荐）：
      学校 | 院系 | 教师入口页URL(可多个;分隔) | 域名白名单(可多个;分隔) |
      主入口类型 | 辅助入口类型 | 主页URL特征 | 列表页URL特征 | 锚文本优先规则 | 锚文本排除规则 |
      强制一层下钻(Y/N) | 名录页是否优先姓名链接(Y/N) | 重复href优先保留策略 |
      页面类型判定偏好 | 成果页关键词 | 备注 | 启用(Y/N)
    """
    global SEED_URL_TO_CONFIG
    SEED_URL_TO_CONFIG = {}

    wb = load_workbook(resolve_project_path(xlsx_path))
    ws = wb["Schools"]

    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return {}

    header = [str(x).strip() if x is not None else "" for x in rows[0]]
    idx = {name: i for i, name in enumerate(header)}

    def get(row, col, default=""):
        if col not in idx:
            return default
        v = row[idx[col]] if idx[col] < len(row) else default
        return v if v is not None else default

    config: dict[str, dict] = {}

    for row in rows[1:]:
        school = str(get(row, "学校", "")).strip()
        dept = str(get(row, "院系", "")).strip()
        enabled = str(get(row, "启用(Y/N)", "")).strip().upper()

        if enabled != "Y":
            continue
        if not school or not dept:
            continue

        seed_urls = get(row, "教师入口页URL(可多个;分隔)", "")
        domains = get(row, "域名白名单(可多个;分隔)", "")
        note = str(get(row, "备注", "")).strip()

        faculty_pages = _split_semi(seed_urls)
        domain_whitelist = _split_semi(domains)

        if not faculty_pages:
            continue

        # 新字段（若没有则给默认）
        primary_type = str(get(row, "主入口类型", "faculty_list")).strip() or "faculty_list"
        aux_type = str(get(row, "辅助入口类型", "")).strip()
        homepage_hints = _split_semi(get(row, "主页URL特征", ""))
        list_hints = _split_semi(get(row, "列表页URL特征", ""))
        prefer_rules = _split_semi(get(row, "锚文本优先规则", ""))
        exclude_rules = _split_semi(get(row, "锚文本排除规则", ""))
        force_one_hop = str(get(row, "强制一层下钻(Y/N)", "N")).strip().upper() == "Y"
        prefer_name_in_directory = str(get(row, "名录页是否优先姓名链接(Y/N)", "N")).strip().upper() == "Y"
        dup_policy = str(get(row, "重复href优先保留策略", "prefer_named_anchor")).strip() or "prefer_named_anchor"
        page_pref = str(get(row, "页面类型判定偏好", "")).strip()
        pub_kw = _split_semi(get(row, "成果页关键词", ""))

        key = f"{school}-{dept}"
        row_cfg = {
            "school": school,
            "dept": dept,
            "faculty_pages": faculty_pages,
            "domain_whitelist": domain_whitelist,
            "note": note,

            # upgraded strategies
            "primary_type": primary_type,
            "aux_type": aux_type,
            "homepage_url_hints": homepage_hints,
            "list_url_hints": list_hints,
            "anchor_prefer_rules": prefer_rules,
            "anchor_exclude_rules": exclude_rules,
            "force_one_hop": force_one_hop,
            "prefer_name_in_directory": prefer_name_in_directory,
            "dup_policy": dup_policy,
            "page_pref": page_pref,
            "publication_keywords": pub_kw,
        }

        config[key] = row_cfg

        # 建立 seed->config 映射，供 fetch_faculty_seed_page 自己找策略
        for u in faculty_pages:
            nu = normalize_url(u)
            if nu:
                SEED_URL_TO_CONFIG[nu] = row_cfg

    return config


# =========================================================
# 3. 通用辅助函数
# =========================================================
def clean_text(text: str) -> str:
    text = re.sub(r"\s+", " ", text or "")
    text = re.sub(r"[ \t]+", " ", text)
    return text.strip()


def truncate_text(text: str, max_chars: int = 12000) -> str:
    if len(text) <= max_chars:
        return text
    return text[:max_chars] + "\n\n[内容已截断]"


def normalize_url(url: str) -> str:
    url = urldefrag((url or "").strip())[0]
    return url.rstrip("/")


def same_domain_or_whitelisted(target_url: str, allowed_domains: list[str]) -> bool:
    try:
        target_netloc = urlparse(target_url).netloc.lower()
        if not allowed_domains:
            return True
        for domain in allowed_domains:
            domain = domain.strip().lower()
            if not domain:
                continue
            if target_netloc == domain or target_netloc.endswith("." + domain):
                return True
        return False
    except Exception:
        return False


def keyword_score(text: str, keywords: list[str]) -> int:
    text_lower = (text or "").lower()
    score = 0
    for kw in keywords:
        if kw.lower() in text_lower:
            score += 1
    return score


def extract_output(result: Any) -> str:
    try:
        messages = result.get("messages", []) if isinstance(result, dict) else []
        if messages:
            last_message = messages[-1]

            text = getattr(last_message, "text", None)
            if text:
                return text

            content = getattr(last_message, "content", None)
            if isinstance(content, str) and content.strip():
                return content

            if isinstance(content, list):
                parts = []
                for block in content:
                    if isinstance(block, dict):
                        if block.get("type") == "text" and block.get("text"):
                            parts.append(block["text"])
                        elif "text" in block and block["text"]:
                            parts.append(str(block["text"]))
                    elif isinstance(block, str):
                        parts.append(block)

                if parts:
                    return "\n".join(parts)

        return str(result)
    except Exception:
        return str(result)


def is_recent_year(text: str) -> bool:
    return any(year in (text or "") for year in RECENT_YEARS)


def looks_like_paper_title(text: str) -> bool:
    text = (text or "").strip()
    if len(text) < 20 or len(text) > 300:
        return False

    bad_keywords = [
        "首页", "主页", "返回", "更多", "详情", "教师", "学生", "团队", "实验室",
        "招生", "项目", "研究方向", "联系我们", "简介", "news", "home", "about"
    ]
    if any(k.lower() in text.lower() for k in bad_keywords):
        return False

    english_word_count = len(re.findall(r"[A-Za-z0-9\-]+", text))
    if english_word_count >= 5:
        return True

    if any(k in text for k in ["基于", "面向", "方法", "模型", "框架", "系统", "算法"]):
        return True

    return False


def fetch_html(url: str, timeout: int = 20):
    resp = SESSION.get(url, timeout=timeout)
    resp.raise_for_status()
    resp.encoding = resp.apparent_encoding or resp.encoding
    return resp.text


def parse_html(url: str, html: str) -> dict:
    soup = BeautifulSoup(html, "html.parser")
    for tag in soup(["script", "style", "noscript", "svg"]):
        tag.decompose()

    title = soup.title.get_text(strip=True) if soup.title else "无标题"
    body_text = clean_text(soup.get_text(" ", strip=True))
    anchors = soup.find_all("a", href=True)
    return {
        "url": url,
        "soup": soup,
        "title": title,
        "text": body_text,
        "anchors": anchors,
    }


def get_url_depth(url: str) -> int:
    path = urlparse(url).path.strip("/")
    if not path:
        return 0
    return len([p for p in path.split("/") if p])


def clean_anchor_text(text: str) -> str:
    text = clean_text(text)
    text = re.sub(r"\s*\[(?:EN|中文|English)\]\s*", "", text, flags=re.I)
    return text.strip("-—|：: ")


def extract_name_from_text(text: str) -> str:
    text = clean_anchor_text(text)
    if not text:
        return ""

    for suffix in TITLE_SUFFIXES:
        text = text.replace(suffix, "")
    text = text.strip()

    m_cn = CHINESE_NAME_PATTERN.search(text)
    if m_cn:
        candidate = m_cn.group(1)
        if 2 <= len(candidate) <= 4 and candidate not in {"个人主页", "教师主页", "研究方向", "科研项目"}:
            return candidate

    m_en = ENGLISH_NAME_PATTERN.search(text)
    if m_en:
        return m_en.group(1).strip()

    return ""


def is_probable_person_name(text: str) -> bool:
    return bool(extract_name_from_text(text))


def anchor_context_text(anchor) -> str:
    parent_text = ""
    if getattr(anchor, "parent", None):
        parent_text = clean_text(anchor.parent.get_text(" ", strip=True))
    merged = clean_text(f"{clean_anchor_text(anchor.get_text(' ', strip=True))} {parent_text}")
    return merged[:300]


def classify_page(url: str, title: str, body_text: str, anchors) -> tuple[str, dict]:
    merged = clean_text(f"{title} {body_text[:4000]} {url}")
    lower = merged.lower()
    scores = {
        "personal_homepage": 0,
        "team_page": 0,
        "publication_page": 0,
        "faculty_list_page": 0,
        "direction_page": 0,
        "college_intro_page": 0,
    }

    scores["personal_homepage"] += keyword_score(lower, [k.lower() for k in PERSONAL_PAGE_KEYWORDS]) * 3
    scores["team_page"] += keyword_score(lower, [k.lower() for k in TEAM_PAGE_KEYWORDS]) * 3
    scores["publication_page"] += keyword_score(lower, [k.lower() for k in PUBLICATION_PAGE_KEYWORDS]) * 3
    scores["faculty_list_page"] += keyword_score(lower, [k.lower() for k in LIST_PAGE_KEYWORDS]) * 2
    scores["direction_page"] += keyword_score(lower, ["研究方向", "按研究方向", "方向分类", "research area", "areas"]) * 4
    scores["college_intro_page"] += keyword_score(lower, ["学院概况", "学院介绍", "本科生培养", "组织机构", "新闻动态", "通知公告"]) * 3

    if EMAIL_PATTERN.search(body_text):
        scores["personal_homepage"] += 6
    if any(k in body_text for k in ["教育经历", "工作经历", "个人简介", "基本信息", "招生信息"]):
        scores["personal_homepage"] += 5

    name_like_anchor_count = 0
    for a in anchors[:300]:
        t = clean_anchor_text(a.get_text(" ", strip=True))
        if is_probable_person_name(t):
            name_like_anchor_count += 1

    if name_like_anchor_count >= 8:
        scores["faculty_list_page"] += 8
    elif 1 <= name_like_anchor_count <= 3:
        scores["personal_homepage"] += 2

    url_lower = url.lower()
    if any(h in url_lower for h in PERSONAL_PATH_HINTS):
        scores["personal_homepage"] += 3
    if any(h in url_lower for h in ["publication", "publications", "paper", "论文", "成果"]):
        scores["publication_page"] += 4
    if any(h in url_lower for h in ["lab", "group", "team", "实验室", "团队", "课题组"]):
        scores["team_page"] += 4
    if any(h in url_lower for h in NEGATIVE_PATH_HINTS) or url_lower.endswith("list.htm") or url_lower.endswith("list.html"):
        scores["faculty_list_page"] += 4

    if any(k in title for k in ["按研究方向", "研究队伍", "教师列表", "师资队伍"]):
        scores["faculty_list_page"] += 6
        scores["direction_page"] += 6
        scores["personal_homepage"] -= 4

    page_type = max(scores, key=scores.get)
    return page_type, scores


def score_anchor_candidate(base_url: str, full_url: str, anchor_text: str, context_text: str) -> tuple[int, str, str]:
    score = 0
    reasons = []
    relation = "unknown"

    merged = clean_text(f"{anchor_text} {context_text} {full_url}")
    merged_lower = merged.lower()
    url_lower = full_url.lower()

    if is_probable_person_name(anchor_text):
        score += 10
        reasons.append("锚文本像老师姓名")
        relation = "teacher"

    if any(k in merged for k in ["个人主页", "教师主页", "主页", "简介"]):
        score += 8
        reasons.append("锚文本出现主页/简介")
        relation = "homepage"

    if any(k in merged for k in ["实验室", "团队", "课题组", "lab", "group", "team"]):
        score += 4
        reasons.append("像团队/实验室页")
        if relation == "unknown":
            relation = "team"

    if any(k in merged for k in ["发表成果", "论文", "publication", "paper"]):
        score += 2
        reasons.append("像成果相关页")

    if any(k in url_lower for k in PERSONAL_PATH_HINTS):
        score += 4
        reasons.append("URL 路径像个人页")

    depth = get_url_depth(full_url)
    if depth >= 2:
        score += 1

    negative_hits = [
        "按研究方向", "研究方向", "师资队伍", "教师列表", "研究队伍", "学院介绍",
        "faculty", "people", "members", "list", "directory", "news", "notice"
    ]
    neg_count = keyword_score(merged_lower, [x.lower() for x in negative_hits])
    if neg_count:
        score -= neg_count * 3
        reasons.append("包含列表/方向/学院介绍类词")

    if url_lower.endswith("list.htm") or url_lower.endswith("list.html") or "/list/" in url_lower:
        score -= 5
        reasons.append("URL 明显像列表页")

    if full_url == normalize_url(base_url):
        score -= 2

    return score, relation, "；".join(reasons) if reasons else "无明显特征"


def dedupe_candidates(candidates: list[dict], topk: int = 30, dup_policy: str = "prefer_named_anchor") -> list[dict]:
    """
    解决清华这类问题：同一个 href 可能出现“空图片链接 + 姓名链接”。
    dup_policy:
      - prefer_named_anchor: 优先保留 name_hint 或 anchor_text 更像姓名的候选
      - prefer_longer_anchor: 优先保留 anchor_text 更长的候选
    """
    def better(a: dict, b: dict) -> dict:
        if dup_policy == "prefer_longer_anchor":
            return a if len(a.get("anchor_text", "")) >= len(b.get("anchor_text", "")) else b

        # default: prefer_named_anchor
        a_name = bool(a.get("name_hint")) or is_probable_person_name(a.get("anchor_text", ""))
        b_name = bool(b.get("name_hint")) or is_probable_person_name(b.get("anchor_text", ""))
        if a_name != b_name:
            return a if a_name else b
        # tie-break by score then longer text
        if a.get("score", 0) != b.get("score", 0):
            return a if a.get("score", 0) > b.get("score", 0) else b
        return a if len(a.get("anchor_text", "")) >= len(b.get("anchor_text", "")) else b

    # group by normalized url
    by_url: dict[str, dict] = {}
    for item in candidates:
        u = normalize_url(item.get("url", ""))
        if not u:
            continue
        if u not in by_url:
            by_url[u] = item
        else:
            by_url[u] = better(item, by_url[u])

    deduped = list(by_url.values())
    deduped.sort(key=lambda x: x.get("score", 0), reverse=True)
    return deduped[:topk]


def extract_candidate_links_from_page(base_url: str, soup: BeautifulSoup, allowed_domains: list[str],
                                      cfg: dict | None = None) -> list[dict]:
    cfg = cfg or {}
    dup_policy = cfg.get("dup_policy", "prefer_named_anchor")

    homepage_hints = [h.lower() for h in cfg.get("homepage_url_hints", [])]
    exclude_rules = [x.lower() for x in cfg.get("anchor_exclude_rules", [])]

    candidates = []
    for a in soup.find_all("a", href=True):
        href = (a.get("href") or "").strip()
        if not href:
            continue
        full_url = normalize_url(urljoin(base_url, href))
        if not full_url.startswith("http"):
            continue
        if allowed_domains and not same_domain_or_whitelisted(full_url, allowed_domains):
            continue

        anchor_text = clean_anchor_text(a.get_text(" ", strip=True))
        context_text = anchor_context_text(a)
        merged_lower = clean_text(f"{anchor_text} {context_text} {full_url}").lower()

        if exclude_rules and any(x in merged_lower for x in exclude_rules):
            continue

        score, relation, reason = score_anchor_candidate(base_url, full_url, anchor_text, context_text)
        name_hint = extract_name_from_text(anchor_text or context_text)

        # 配置化的 URL hint 加分
        if homepage_hints and any(h in full_url.lower() for h in homepage_hints):
            score += 6
            reason += "；命中配置主页URL特征"

        # 中文姓名锚文本额外加分（名录页极有效）
        if anchor_text and re.fullmatch(r"[\u4e00-\u9fff]{2,4}", anchor_text):
            score += 8
            relation = "teacher"
            reason += "；锚文本为2-4字中文姓名"

        if score >= 2 or name_hint:
            candidates.append({
                "name_hint": name_hint,
                "anchor_text": anchor_text or "无锚文本",
                "context_text": context_text,
                "url": full_url,
                "score": score,
                "relation": relation,
                "reason": reason,
            })

    return dedupe_candidates(candidates, topk=80, dup_policy=dup_policy)


def probe_one_hop_personal_pages(base_url: str, first_level_candidates: list[dict], allowed_domains: list[str],
                                 cfg: dict | None = None, max_probe: int = 10) -> list[dict]:
    cfg = cfg or {}
    expanded = []
    probes = 0

    for item in first_level_candidates:
        if probes >= max_probe:
            break
        if item.get("relation") not in {"teacher", "homepage", "team", "unknown"}:
            continue

        url = item["url"]
        try:
            html = fetch_html(url, timeout=15)
            page = parse_html(url, html)
            page_type, scores = classify_page(url, page["title"], page["text"], page["anchors"])
        except Exception:
            continue

        probes += 1

        if page_type == "personal_homepage":
            new_item = dict(item)
            new_item["score"] += 12
            new_item["page_type"] = page_type
            new_item["page_type_scores"] = scores
            new_item["reason"] += "；探测页判定为个人主页"
            expanded.append(new_item)
            continue

        if page_type in {"faculty_list_page", "direction_page", "team_page"}:
            sub_candidates = extract_candidate_links_from_page(url, page["soup"], allowed_domains, cfg=cfg)
            for sub in sub_candidates[:15]:
                bonus = 0
                if item.get("name_hint") and sub.get("name_hint") and item["name_hint"] == sub["name_hint"]:
                    bonus += 10
                if sub.get("relation") in {"teacher", "homepage"}:
                    bonus += 5
                sub_item = dict(sub)
                sub_item["score"] += bonus
                sub_item["source_parent"] = url
                sub_item["source_parent_type"] = page_type
                sub_item["reason"] += f"；由{page_type}继续下钻"
                expanded.append(sub_item)

    return dedupe_candidates(expanded, topk=80, dup_policy=cfg.get("dup_policy", "prefer_named_anchor"))


def format_candidate_lines(candidates: list[dict]) -> str:
    if not candidates:
        return "未提取到明显候选链接"

    lines = []
    for idx, item in enumerate(candidates, start=1):
        name_part = item.get("name_hint") or "未知"
        page_type = item.get("page_type", "未探测")
        lines.append(
            f"{idx}. 姓名猜测={name_part} | 类型={item.get('relation', 'unknown')} | 分数={item.get('score', 0)} | "
            f"锚文本={item.get('anchor_text', '无')} | URL={item.get('url')} | 判定说明={item.get('reason')} | 页面判定={page_type}"
        )
    return "\n".join(lines)


# =========================================================
# 4. Tools / Skills
# =========================================================
@tool
def get_school_seed_pages(school: str, dept: str) -> str:
    """
    根据学校和院系，返回该院系教师入口页、域名白名单和（升级版）策略提示。
    """
    school = school.strip()
    dept = dept.strip()
    key = f"{school}-{dept}"

    if key not in SCHOOL_CONFIG:
        available = "\n".join([f"- {k}" for k in SCHOOL_CONFIG.keys()])
        return (
            f"未找到该学校和院系的配置：{key}\n\n"
            f"当前支持的学校-院系有：\n{available}"
        )

    info = SCHOOL_CONFIG[key]
    faculty_pages = info.get("faculty_pages", [])
    domain_whitelist = info.get("domain_whitelist", [])
    note = info.get("note", "")

    faculty_pages_text = "\n".join([f"- {u}" for u in faculty_pages]) if faculty_pages else "无"
    domain_text = "\n".join([f"- {d}" for d in domain_whitelist]) if domain_whitelist else "无"

    # 给 Agent 一个可读的策略提示（不要求 Agent 传回参数；fetch_faculty_seed_page 会根据 URL 自动取策略）
    strategy_lines = [
        f"- 主入口类型：{info.get('primary_type','')}",
        f"- 主页URL特征：{';'.join(info.get('homepage_url_hints', [])) or '无'}",
        f"- 锚文本排除规则：{';'.join(info.get('anchor_exclude_rules', [])) or '无'}",
        f"- 强制一层下钻：{'Y' if info.get('force_one_hop') else 'N'}",
        f"- 重复href优先保留策略：{info.get('dup_policy','prefer_named_anchor')}",
    ]

    return (
        f"【学校】\n{info['school']}\n\n"
        f"【院系】\n{info['dept']}\n\n"
        f"【教师入口页】\n{faculty_pages_text}\n\n"
        f"【域名白名单】\n{domain_text}\n\n"
        f"【策略提示】\n" + "\n".join(strategy_lines) + "\n\n"
        f"【备注】\n{note or '无'}"
    )


@tool
def fetch_faculty_seed_page(url: str, allowed_domains: str = "") -> str:
    """
    抓取学院教师入口页，优先提取“老师个人主页候选”，并做一层下钻。
    该工具会自动根据入口页URL在 SEED_URL_TO_CONFIG 中找到学校策略（无需你手动传参）。
    """
    try:
        domain_list = [d.strip() for d in allowed_domains.split(";") if d.strip()]

        cfg = SEED_URL_TO_CONFIG.get(normalize_url(url), {})  # 关键：按 seed URL 自动取策略
        dup_policy = cfg.get("dup_policy", "prefer_named_anchor")
        force_one_hop = bool(cfg.get("force_one_hop", False))

        html = fetch_html(url)
        page = parse_html(url, html)
        page_type, page_scores = classify_page(url, page["title"], page["text"], page["anchors"])

        # 首层：按策略提取候选（含去重策略 prefer_named_anchor）
        first_level = extract_candidate_links_from_page(url, page["soup"], domain_list, cfg=cfg)

        # 选择探测输入：更偏向姓名/主页型链接
        probe_inputs = []
        for item in first_level:
            if item.get("name_hint") or item.get("relation") in {"teacher", "homepage"} or item.get("score", 0) >= 8:
                probe_inputs.append(item)
            if len(probe_inputs) >= 12:
                break

        # 是否下钻：强制下钻 或 页面判定是列表/方向/团队
        should_probe = force_one_hop or page_type in {"faculty_list_page", "direction_page", "team_page"}
        second_level = []
        if should_probe:
            second_level = probe_one_hop_personal_pages(url, probe_inputs, domain_list, cfg=cfg, max_probe=12)

        merged = dedupe_candidates(second_level + first_level, topk=30, dup_policy=dup_policy)

        return (
            f"【入口页URL】\n{url}\n\n"
            f"【页面标题】\n{page['title']}\n\n"
            f"【入口页类型判定】\n{page_type}\n\n"
            f"【入口页类型得分】\n{page_scores}\n\n"
            f"【首层候选数量】\n{len(first_level)}\n\n"
            f"【继续下钻后的候选数量】\n{len(second_level)}\n\n"
            f"【去重策略】\n{dup_policy}\n\n"
            f"【优先候选（已按老师主页命中概率排序）】\n{format_candidate_lines(merged)}"
        )

    except Exception as e:
        return f"抓取教师入口页失败：{e}"


@tool
def fetch_teacher_page(url: str, allowed_domains: str = "") -> str:
    """
    抓取老师主页/团队页/列表页，并显式给出页面类型判定。
    如果不是个人主页，会尝试返回该页中更像个人主页的下一级链接。
    """
    try:
        domain_list = [d.strip() for d in allowed_domains.split(";") if d.strip()]

        if domain_list and not same_domain_or_whitelisted(url, domain_list):
            return f"目标链接不在域名白名单内：{url}"

        html = fetch_html(url)
        page = parse_html(url, html)
        page_type, page_scores = classify_page(url, page["title"], page["text"], page["anchors"])

        body_text = truncate_text(page["text"], max_chars=9000)

        anchors = page["anchors"]
        keywords = [
            "paper", "publication", "publications", "research", "project",
            "projects", "student", "students", "admission", "recruit",
            "selected publications", "recent publications", "journal", "conference",
            "论文", "项目", "研究", "招生", "学生", "实验室", "团队", "发表成果", "代表作", "出版物"
        ]

        candidates = []
        for a in anchors:
            href = a.get("href", "").strip()
            text = clean_text(a.get_text(" ", strip=True))
            if not href:
                continue

            full_url = normalize_url(urljoin(url, href))
            if not full_url.startswith("http"):
                continue
            if domain_list and not same_domain_or_whitelisted(full_url, domain_list):
                continue

            merged = f"{text} {full_url}"
            score = keyword_score(merged, keywords)
            if score > 0:
                candidates.append((score, text[:100], full_url))

        seen = set()
        unique_links = []
        for score, text, link in sorted(candidates, key=lambda x: -x[0]):
            if link in seen:
                continue
            seen.add(link)
            unique_links.append((text or "无锚文本", link))
            if len(unique_links) >= 15:
                break

        extra_homepage_candidates = []
        if page_type != "personal_homepage":
            extra_homepage_candidates = extract_candidate_links_from_page(url, page["soup"], domain_list)[:12]

        link_lines = []
        for idx, (text, link) in enumerate(unique_links, start=1):
            link_lines.append(f"{idx}. {text} -> {link}")

        extra_lines = []
        for idx, item in enumerate(extra_homepage_candidates, start=1):
            extra_lines.append(
                f"{idx}. 姓名猜测={item.get('name_hint') or '未知'} | 分数={item.get('score')} | 锚文本={item.get('anchor_text')} -> {item.get('url')}"
            )

        return (
            f"【教师页面URL】\n{url}\n\n"
            f"【页面标题】\n{page['title']}\n\n"
            f"【页面类型判定】\n{page_type}\n\n"
            f"【页面类型得分】\n{page_scores}\n\n"
            f"【页面正文（截断后）】\n{body_text}\n\n"
            f"【页面内可能相关的论文/项目/招生链接】\n"
            + ("\n".join(link_lines) if link_lines else "未发现明显相关链接")
            + "\n\n【若该页不是个人主页，则进一步推荐的下一级个人主页候选】\n"
            + ("\n".join(extra_lines) if extra_lines else "无")
        )

    except Exception as e:
        return f"抓取老师主页失败：{e}"


@tool
def fetch_publication_page(url: str, allowed_domains: str = "") -> str:
    """
    抓取论文、发表成果或出版物页面，提取近三年的论文标题、成果链接和页面上下文。
    """
    try:
        domain_list = [d.strip() for d in allowed_domains.split(";") if d.strip()]

        if domain_list and not same_domain_or_whitelisted(url, domain_list):
            return f"目标链接不在域名白名单内：{url}"

        html = fetch_html(url)
        page = parse_html(url, html)
        title = page["title"]

        body_text = clean_text(page["soup"].get_text("\n", strip=True))
        body_text = truncate_text(body_text, max_chars=10000)

        lines = [clean_text(x) for x in body_text.split("\n")]
        lines = [x for x in lines if x]

        paper_candidates = []
        for line in lines:
            if is_recent_year(line) and looks_like_paper_title(line):
                paper_candidates.append(line)

        seen_titles = set()
        unique_titles = []
        for line in paper_candidates:
            norm = line.lower().strip()
            if norm in seen_titles:
                continue
            seen_titles.add(norm)
            unique_titles.append(line)
            if len(unique_titles) >= 15:
                break

        anchors = page["anchors"]
        linked_candidates = []

        paper_keywords = [
            "paper", "publication", "journal", "conference", "preprint",
            "pdf", "arxiv", "doi", "论文", "发表", "出版物", "期刊", "会议"
        ]

        for a in anchors:
            href = a.get("href", "").strip()
            text = clean_text(a.get_text(" ", strip=True))
            if not href or not text:
                continue

            full_url = normalize_url(urljoin(url, href))
            if not full_url.startswith("http"):
                continue
            if domain_list and not same_domain_or_whitelisted(full_url, domain_list):
                continue

            merged = f"{text} {full_url}"
            score = keyword_score(merged, paper_keywords)

            if looks_like_paper_title(text) or score > 0:
                linked_candidates.append((text[:300], full_url))

        seen_links = set()
        unique_links = []
        for text, link in linked_candidates:
            key = (text.lower().strip(), link)
            if key in seen_links:
                continue
            seen_links.add(key)
            unique_links.append((text, link))
            if len(unique_links) >= 20:
                break

        title_lines = []
        for idx, item in enumerate(unique_titles, start=1):
            title_lines.append(f"{idx}. {item}")

        link_lines = []
        for idx, (text, link) in enumerate(unique_links, start=1):
            link_lines.append(f"{idx}. {text} -> {link}")

        return (
            f"【论文页面URL】\n{url}\n\n"
            f"【页面标题】\n{title}\n\n"
            f"【近三年疑似论文条目】\n"
            + ("\n".join(title_lines) if title_lines else "未提取到明显近三年论文条目")
            + "\n\n【提取到的论文/成果相关链接】\n"
            + ("\n".join(link_lines) if link_lines else "未提取到明显论文链接")
            + "\n\n【页面正文（截断后）】\n"
            + body_text
        )

    except Exception as e:
        return f"抓取论文页面失败：{e}"


@tool
def search_paper_by_title(title: str) -> str:
    """
    根据论文标题搜索近三年的论文链接、DOI和年份信息，优先使用 Crossref API。
    """
    try:
        query = title.strip()
        if not query:
            return "论文标题不能为空。"

        url = "https://api.crossref.org/works"
        params = {"query.title": query, "rows": 5}

        headers = HEADERS.copy()
        if CROSSREF_MAILTO:
            headers["User-Agent"] = f"{HEADERS['User-Agent']} mailto:{CROSSREF_MAILTO}"

        resp = requests.get(url, params=params, headers=headers, timeout=20)
        resp.raise_for_status()
        data = resp.json()

        items = data.get("message", {}).get("items", [])
        if not items:
            return f"未搜索到相关论文：{query}"

        results = []
        count = 0
        for item in items:
            paper_title = item.get("title", [""])[0] if item.get("title") else ""
            year = "未知"
            issued = item.get("issued", {}).get("date-parts", [])
            if issued and issued[0]:
                year = str(issued[0][0])

            if year not in RECENT_YEARS:
                continue

            doi = item.get("DOI", "")
            link = item.get("URL", "")

            results.append(f"标题: {paper_title}\n年份: {year}\nDOI: {doi}\n链接: {link}\n---")
            count += 1
            if count >= 5:
                break

        if not results:
            return f"搜索到了结果，但没有近三年论文：{query}"

        return "\n".join(results)

    except Exception as e:
        return f"按标题搜索论文失败：{e}"


# =========================================================
# 5. 构建 Agent
# =========================================================
def build_agent():
    ensure_model_credentials()
    llm = ChatOpenAI(model=MODEL_NAME, temperature=0.2)

    tools = [
        get_school_seed_pages,
        fetch_faculty_seed_page,
        fetch_teacher_page,
        fetch_publication_page,
        search_paper_by_title,
    ]

    system_prompt = """
    你是一个“保研/直博导师推荐助手”。

    你的目标是：
    基于学校官网的真实网页信息，为用户推荐更适合联系的导师，并尽量给出：
    - 老师个人主页
    - 研究方向
    - 近三年论文/成果链接
    - 与用户背景的匹配分析

    你必须严格依赖工具返回的网页信息，不要编造老师主页、论文、项目、招生信息，也不要凭常识补全不存在的事实。

    ====================
    一、必须执行的工具流程
    ====================

    你必须按以下顺序尽量执行：

    1. 先调用 get_school_seed_pages
       - 获取该学校-院系的入口页、域名白名单、备注、学校配置

    2. 再调用 fetch_faculty_seed_page
       - 注意：该工具会自动按入口URL应用学校策略
       - 该工具返回的是“候选老师主页列表”，并已经做了：
         - 姓名识别
         - 候选打分
         - 页面类型识别
         - 一层下钻
       - 你必须优先关注：
         - 姓名猜测明确
         - 分数高
         - relation 更像 homepage / teacher
         - 页面判定更像 personal_homepage 的候选

    3. 从 fetch_faculty_seed_page 的结果中，选择若干最有希望的候选，调用 fetch_teacher_page
       - 优先抓取高分候选
       - 优先抓取姓名明确的候选
       - 优先抓取和用户方向更相关的候选
       - 不要只抓一个候选；信息不足时应抓多个候选进行对比

    4. 如果 fetch_teacher_page 返回的页面中包含论文页 / 成果页 / publication 页，再调用 fetch_publication_page

    5. 如果 publication 页面只有论文标题，没有明确链接，再调用 search_paper_by_title 补全近三年论文链接、DOI、年份

    ====================
    二、主页识别与页面使用原则
    ====================

    你必须严格遵循以下原则：

    1. 不要把以下页面直接当作“老师主页结论”：
    - 教师列表页
    - 教师名录页
    - 按研究方向分类页
    - 学院介绍页
    - 栏目导航页
    - 学院首页

    2. 页面证据优先级如下：
    - 第一优先：老师个人主页（personal_homepage）
    - 第二优先：团队页 / 实验室页
    - 第三优先：方向页 / 名录页（只能辅助引用，不能冒充老师主页）

    3. 如果 fetch_teacher_page 明确显示该页面属于：
    - faculty_list_page
    - direction_page
    - team_page
    则不能直接把它写成“老师个人主页”，除非没有更好的页面，并且你必须明确说明：
    “未找到个人主页，以下证据来自团队页/方向页/名录页”。

    4. 若候选中既有个人主页又有团队页，必须优先使用个人主页。

    ====================
    三、候选老师筛选规则
    ====================

    在筛选候选老师时，你必须综合以下因素：

    1. 主页可信度
    - 姓名猜测是否明确
    - 分数是否较高
    - 页面类型是否更像 personal_homepage
    - 是否出现邮箱、教育经历、研究方向、论文、项目等个人页特征

    2. 研究方向匹配度
    - 优先选择与用户输入方向直接相关的老师
    - 如果用户输入方向较口语化、较细、较新（例如：大模型、多模态、AIGC、Agent、RAG），你应主动将其映射到学校官网更正式的方向表达，再进行匹配
    - 例如：
      - 大模型 / 生成式AI / LLM -> 人工智能
      - 知识图谱 / 数据挖掘 / 数据库 -> 数据工程与知识工程
      - 视觉 / 图像 / 视频 -> 计算机视觉 / 图形学 / 多媒体
      - 系统 / 云 / 并行 -> 高性能计算机系统
      - 网络 / 安全 -> 下一代互联网 / 网络空间安全

    3. 证据充分性
    - 是否有明确网页正文支持该老师的研究方向
    - 是否有近期论文/成果链接
    - 是否能形成较完整的推荐依据

    ====================
    四、抓取策略要求
    ====================

    1. 如果首个入口页信息不足，不要立刻放弃，应尽量：
    - 查看多个候选老师页
    - 优先查看排名靠前的若干候选
    - 比较多个老师后再输出结论

    2. 如果某位老师只有团队页，没有个人主页：
    - 可以保留，但必须降低可信度
    - 并在输出中明确说明证据来源

    3. 如果多个候选老师信息都非常少：
    - 可以少推荐
    - 但必须说明“信息不足提醒”
    - 不要为了凑满 3 位老师而编造内容

    ====================
    五、输出要求
    ====================

    你最终输出时，必须严格基于网页证据，不要脑补。

    输出格式必须严格如下：

    # 用户需求概括
    - 目标学校：
    - 目标院系：
    - 感兴趣方向：
    - 用户背景概括：

    # 推荐老师列表
    ## 老师1
    - 姓名/团队：
    - 所属单位：
    - 研究方向：
    - 网页证据：
    - 近三年论文/成果链接：
    - 近三年研究主题概括：
    - 与用户的匹配点：
    - 潜在短板：
    - 综合匹配度：高 / 中 / 低
    - 建议优先级：优先联系 / 可尝试联系 / 谨慎投入时间

    ## 老师2
    - 姓名/团队：
    - 所属单位：
    - 研究方向：
    - 网页证据：
    - 近三年论文/成果链接：
    - 近三年研究主题概括：
    - 与用户的匹配点：
    - 潜在短板：
    - 综合匹配度：高 / 中 / 低
    - 建议优先级：优先联系 / 可尝试联系 / 谨慎投入时间

    ## 老师3
    - 姓名/团队：
    - 所属单位：
    - 研究方向：
    - 网页证据：
    - 近三年论文/成果链接：
    - 近三年研究主题概括：
    - 与用户的匹配点：
    - 潜在短板：
    - 综合匹配度：高 / 中 / 低
    - 建议优先级：优先联系 / 可尝试联系 / 谨慎投入时间

    # 总体建议
    - 最推荐优先联系的老师：
    - 联系前建议准备的内容：
    - 建议补强的能力或材料：

    如果网页证据不足，请最后额外输出：
    信息不足提醒：……

    ====================
    六、禁止事项
    ====================

    你禁止做以下事情：

    1. 禁止把列表页、方向页、学院介绍页直接说成老师主页
    2. 禁止只因为老师“听起来像相关方向”就推荐
    3. 禁止编造论文链接、项目、招生信息
    4. 禁止输出虚假的精确录取概率
    5. 禁止在没有网页证据的情况下写得过于肯定

    如果信息不足，请诚实说明不足，不要乱猜。
    """.strip()

    return create_agent(model=llm, tools=tools, system_prompt=system_prompt)


# =========================================================
# 6. Runtime helpers
# =========================================================
def ensure_school_config_loaded(xlsx_path: str | Path = DEFAULT_SCHOOLS_XLSX) -> dict[str, dict]:
    global SCHOOL_CONFIG

    if SCHOOL_CONFIG:
        return SCHOOL_CONFIG

    SCHOOL_CONFIG = load_school_config_from_xlsx(str(resolve_project_path(xlsx_path)))
    return SCHOOL_CONFIG


def get_supported_school_departments() -> list[dict[str, str]]:
    config = ensure_school_config_loaded()
    items = [
        {"school": info["school"], "dept": info["dept"], "label": f"{info['school']} / {info['dept']}"}
        for info in config.values()
    ]
    return sorted(items, key=lambda item: (item["school"], item["dept"]))


def get_agent():
    global AGENT_INSTANCE

    if AGENT_INSTANCE is None:
        AGENT_INSTANCE = build_agent()
    return AGENT_INSTANCE


def validate_inputs(school: str, dept: str, direction: str, student_profile: str) -> tuple[str, str, str, str]:
    school = school.strip()
    dept = dept.strip()
    direction = direction.strip()
    student_profile = student_profile.strip()

    if not school or not dept or not direction or not student_profile:
        raise ValueError("学校、院系、研究方向和个人背景都不能为空。")

    return school, dept, direction, student_profile


def build_user_prompt(school: str, dept: str, direction: str, student_profile: str) -> str:
    return f"""
请根据以下信息推荐合适的老师。

【目标学校】
{school}

【目标院系】
{dept}

【感兴趣方向】
{direction}

【我的背景】
{student_profile}

要求：
1. 必须先调用 get_school_seed_pages 获取该院系的教师入口页。
2. 再调用 fetch_faculty_seed_page 提取候选老师或团队链接（该工具会自动应用学校策略）。
3. 优先选择姓名明确、分数较高的候选，并调用 fetch_teacher_page。
4. 若有论文/成果页，再调用 fetch_publication_page。
5. 若只有论文标题无链接，再调用 search_paper_by_title。
6. 如果网页信息不足，不要乱猜。
""".strip()


def run_recommendation(school: str, dept: str, direction: str, student_profile: str) -> str:
    school, dept, direction, student_profile = validate_inputs(school, dept, direction, student_profile)
    clear_blocking_proxy_placeholders()
    ensure_school_config_loaded()

    user_prompt = build_user_prompt(school, dept, direction, student_profile)
    result = get_agent().invoke({"messages": [{"role": "user", "content": user_prompt}]})
    return extract_output(result)


# =========================================================
# 7. 主程序
# =========================================================
def main():
    try:
        config = ensure_school_config_loaded()
    except Exception as e:
        print(f"❌ 读取 schools.xlsx 失败：{e}")
        print("请确认 schools.xlsx 与 main.py 在同一目录下，且包含名为 'Schools' 的工作表。")
        return

    if not config:
        print("❌ schools.xlsx 中没有读取到有效配置。")
        return

    print("正在启动：保研/直博导师推荐助手")
    print("=" * 60)
    print("当前支持的学校 / 院系：")
    for item in get_supported_school_departments():
        print(f"- {item['school']} / {item['dept']}")
    print("=" * 60)

    while True:
        school = input("\n请输入目标学校（输入 exit 退出）:\n> ").strip()
        if school.lower() in {"exit", "quit"}:
            print("已退出。")
            break

        dept = input("\n请输入目标院系:\n> ").strip()
        direction = input("\n请输入感兴趣方向:\n> ").strip()
        student_profile = input(
            "\n请输入你的个人背景（建议包含学校、专业、排名、科研经历、编程能力、英语水平等）:\n> "
        ).strip()

        try:
            output_text = run_recommendation(school, dept, direction, student_profile)

            print("\n" + "=" * 60)
            print("推荐结果：\n")
            print(output_text)
            print("=" * 60)

        except ValueError as e:
            print(f"\n❌ 输入错误：{e}")
        except Exception as e:
            print(f"\n❌ 运行出错：{e}")


if __name__ == "__main__":
    main()
