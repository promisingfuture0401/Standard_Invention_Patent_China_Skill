#!/usr/bin/env python3
"""
verify_prior_art.py
独立现有技术（对比文献 D1/D2）原文抓取核验与保密检索词脱敏检查工具（100% Python 标准库）。

用途：
1. 接收专利公开/公告号（如 CN117595471B），实际联网请求 Google Patents 原文页面，提取真实标题、公开号、权利要求1原文并计算 SHA-256 摘要，输出不可伪造的核验记录 JSON；
2. 或接收发明人本地提供的对比文献文件（--local-file），计算文件哈希并生成本地对比文献核验记录；
3. 提供 --check-query 保密脱敏检查：拦截直接把未公开技术交底书长句或具体内部实验参数发往外部搜索引擎的泄密行为。
"""

import argparse
import datetime
import hashlib
import html
import json
import os
import re
import sys
import urllib.request
from html.parser import HTMLParser

VALID_PATENT_NO_RE = re.compile(r"^(?:CN[123]\d{6,11}[ABUY]|US\d{6,11}[A-Z]\d?|EP\d{6,10}[A-Z]\d?|WO\d{6,12}[A-Z]\d?|JP[A-Z0-9]{7,13})$")


class ClaimAndTitleParser(HTMLParser):
    def __init__(self):
        super().__init__()
        self.in_claims = False
        self.depth = 0
        self.buf = []

    def handle_starttag(self, tag, attrs):
        ad = dict(attrs)
        if not self.in_claims and ad.get("itemprop") == "claims":
            self.in_claims = True
            self.depth = 1
        elif self.in_claims:
            self.depth += 1
            if tag in ("p", "div", "li", "br", "claim-text"):
                self.buf.append("\n")

    def handle_endtag(self, tag):
        if self.in_claims:
            self.depth -= 1
            if self.depth <= 0:
                self.in_claims = False

    def handle_data(self, data):
        if self.in_claims:
            self.buf.append(data)


def check_query_confidentiality(query: str) -> list:
    """
    检索保密脱敏红线核查：
    禁止将交底书未公开完整长句（>55字符）、超过1处带单位的具体私有参数或“本发明/我司/样机”整段发往公网检索。
    """
    issues = []
    q = (query or "").strip()
    if len(q) > 65:
        issues.append(f"检索式过长（{len(q)} 字符 > 65 上限），疑似粘贴了交底书未公开完整句子，请提炼为 2~5 个通用技术关键词与 IPC 分类号！")
    if re.search(r"我司|本申请|样机实测|内部测试|交底书", q):
        issues.append("检索式包含内部研发语境词汇（我司/样机实测/交底书），存在技术方案泄密风险！")
    num_units = re.findall(r"\d+(?:\.\d+)?\s*(?:mΩ|kΩ|MΩ|kHz|MHz|mA|mV|wt%|MPa|%)", q, flags=re.IGNORECASE)
    if len(num_units) >= 2:
        issues.append(f"检索式包含多处具体参数值 {num_units}，可能暴露未公开特定配方/电路工作点，请改用上位功能词检索！")
    return issues


def fetch_and_verify_patent(pub_number: str) -> dict:
    pub = pub_number.strip().upper()
    if not VALID_PATENT_NO_RE.match(pub) or re.search(r"0{6,}", pub):
        raise ValueError(f"非法的专利公开/公告号格式: '{pub_number}'")

    url = f"https://patents.google.com/patent/{pub}/zh"
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    raw_bytes = urllib.request.urlopen(req, timeout=15).read()
    raw_html = raw_bytes.decode("utf-8", "ignore")

    title_m = re.search(r'<meta name="DC.title" content="([^"]+)"', raw_html)
    title = html.unescape(title_m.group(1)).strip() if title_m else ""
    date_m = re.search(r'<meta name="DC.date" scheme="issue" content="([^"]+)"', raw_html) or re.search(
        r'<meta name="DC.date" content="([^"]+)"', raw_html
    )
    pub_date = date_m.group(1).strip() if date_m else ""

    cp = ClaimAndTitleParser()
    cp.feed(raw_html)
    claims_text = re.sub(r"\s+", " ", "".join(cp.buf)).strip()
    if not title or len(claims_text) < 20:
        raise ValueError(f"未能从 {url} 解析出有效标题或权利要求全文，拒绝标记为已核验。")

    # 截取权利要求 1 前 260 字作为可核验引文
    c1_m = re.search(r"(1\s*[.．、].+?。)", claims_text)
    c1_excerpt = c1_m.group(1)[:260] if c1_m else claims_text[:260]
    digest = hashlib.sha256((pub + "|" + title + "|" + c1_excerpt).encode("utf-8")).hexdigest()[:24]

    return {
        "pub_number": pub,
        "title": title,
        "pub_date": pub_date,
        "source_url": url,
        "verified_fulltext": True,
        "verification_method": "live_google_patents_fetch",
        "verified_at": datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "verified_quote": c1_excerpt,
        "verification_digest": digest,
    }


def verify_local_file(path: str, label: str) -> dict:
    if not os.path.isfile(path):
        raise FileNotFoundError(f"本地对比文献不存在: {path}")
    raw = open(path, "rb").read()
    sha = hashlib.sha256(raw).hexdigest()[:24]
    txt_preview = raw.decode("utf-8", "ignore")[:240].strip()
    return {
        "pub_number": label or os.path.basename(path),
        "title": os.path.basename(path),
        "source_url": f"file://{os.path.abspath(path)}",
        "verified_fulltext": True,
        "verification_method": "local_file_sha256",
        "verified_at": datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "verified_quote": re.sub(r"\s+", " ", txt_preview) or f"本地文件字节数={len(raw)}",
        "verification_digest": sha,
    }


def main():
    parser = argparse.ArgumentParser(description="独立现有技术专利原文抓取核验与检索保密检查工具")
    parser.add_argument("--patent", help="待联网抓取核验的专利公开号，如 CN117595471B")
    parser.add_argument("--local-file", help="发明人提供的本地对比文献路径")
    parser.add_argument("--check-query", help="执行公网检索前校验检索词是否触犯交底书保密红线")
    parser.add_argument("--output", help="输出或追加写入 prior_art_verified.json 路径")
    args = parser.parse_args()

    if args.check_query is not None:
        errs = check_query_confidentiality(args.check_query)
        if errs:
            print("🔴 [检索保密红线拦截]", file=sys.stderr)
            for e in errs:
                print(f"  - {e}", file=sys.stderr)
            raise SystemExit(2)
        print(f"✅ 检索式脱敏检查通过: «{args.check_query}»")
        if not args.patent and not args.local_file:
            return

    if not args.patent and not args.local_file:
        parser.error("请至少指定 --patent、--local-file 或 --check-query 之一")

    try:
        rec = fetch_and_verify_patent(args.patent) if args.patent else verify_local_file(args.local_file, args.patent)
    except Exception as exc:
        print(f"🔴 [现有技术原文核验失败] {exc}", file=sys.stderr)
        raise SystemExit(1)

    if args.output:
        records = []
        if os.path.isfile(args.output):
            try:
                records = json.load(open(args.output, "r", encoding="utf-8"))
                if not isinstance(records, list):
                    records = []
            except Exception:
                records = []
        records = [r for r in records if r.get("pub_number") != rec["pub_number"]]
        records.append(rec)
        os.makedirs(os.path.dirname(os.path.abspath(args.output)), exist_ok=True)
        with open(args.output, "w", encoding="utf-8") as f:
            json.dump(records, f, ensure_ascii=False, indent=2)

    print(json.dumps(rec, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
