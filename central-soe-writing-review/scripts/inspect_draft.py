#!/usr/bin/env python3
"""提取文稿结构并生成确定性审阅线索。

支持 DOCX、PDF、Markdown 和纯文本。脚本不判断政治口径或事实真伪，
只提供稳定位置、文本哈希、篇幅统计和候选风险，供后续人工或模型复核。
"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
import tempfile
import zipfile
from collections import defaultdict
from pathlib import Path
from typing import Any, Iterable


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W_NS}

PLACEHOLDER_RE = re.compile(
    r"(?i)(?:\b(?:TBD|TODO|XX+)\b|待补(?:充)?|待核(?:实|验)?|此处补充|"
    r"【[^】]*(?:待补|待核|补充)[^】]*】|\[[^\]]*(?:待补|待核|补充)[^\]]*\])"
)
ABSOLUTE_RE = re.compile(
    r"全国首个|全球首个|世界首个|行业首个|唯一|率先|领先|第一|全部|完全|彻底|清零|百分之百|100[%％]"
)
IMPORTANT_WORDING_RE = re.compile(
    r"习近平总书记|党中央|国务院|中央[^，。；：]{0,12}(?:会议|文件|精神|要求|部署)|"
    r"政治局|党代会|全会"
)
NUMBER_RE = re.compile(
    r"(?<![A-Za-z0-9])[-+]?\d+(?:\.\d+)?(?:%|％|亿元|万元|元|亿|万|人|家|项|次|个|天|年|月|日|千伏|兆瓦时|兆瓦|千瓦时|千瓦)?"
)
SENTENCE_SPLIT_RE = re.compile(r"[。！？!?；;]\s*")
SPACE_RE = re.compile(r"\s+")


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def normalize_text(text: str) -> str:
    return SPACE_RE.sub(" ", text).strip()


def block_hash(text: str) -> str:
    return sha256_bytes(normalize_text(text).encode("utf-8"))


def require_lxml():
    try:
        from lxml import etree  # type: ignore
    except ImportError as exc:  # pragma: no cover - depends on host runtime
        raise SystemExit(
            "缺少依赖 lxml。请使用 Codex 工作区 Python，或在受控环境执行："
            "python -m pip install lxml"
        ) from exc
    return etree


def visible_docx_text(paragraph: Any) -> str:
    parts: list[str] = []
    for element in paragraph.iter():
        if element.tag == f"{{{W_NS}}}t":
            if any(
                ancestor.tag in {f"{{{W_NS}}}del", f"{{{W_NS}}}txbxContent"}
                for ancestor in element.iterancestors()
            ):
                continue
            parts.append(element.text or "")
        elif element.tag == f"{{{W_NS}}}tab":
            parts.append("\t")
        elif element.tag in {f"{{{W_NS}}}br", f"{{{W_NS}}}cr"}:
            parts.append("\n")
    return "".join(parts)


def extract_docx(path: Path) -> tuple[list[dict[str, Any]], list[str], bool]:
    if path.suffix.lower() == ".docm":
        raise SystemExit("不处理含宏的 .docm 文件。请另存为不含宏的 .docx 后重试。")
    etree = require_lxml()
    warnings: list[str] = []
    try:
        with zipfile.ZipFile(path, "r") as package:
            bad_member = package.testzip()
            if bad_member:
                raise SystemExit(f"DOCX 压缩包损坏：{bad_member}")
            if "word/document.xml" not in package.namelist():
                raise SystemExit("不是有效 DOCX：缺少 word/document.xml")
            root = etree.fromstring(package.read("word/document.xml"))
            protected = False
            if "word/settings.xml" in package.namelist():
                settings_root = etree.fromstring(package.read("word/settings.xml"))
                protection = settings_root.xpath(".//w:documentProtection", namespaces=NS)
                if protection:
                    enforcement = str(protection[0].get(f"{{{W_NS}}}enforcement", "")).lower()
                    protected = enforcement in {"1", "true", "on"}
    except zipfile.BadZipFile as exc:
        raise SystemExit("不是有效 DOCX 压缩包。") from exc

    paragraphs: list[dict[str, Any]] = []
    nodes = root.xpath(
        ".//w:body//w:p[not(ancestor::w:txbxContent)]", namespaces=NS
    )
    for index, paragraph in enumerate(nodes, start=1):
        text = visible_docx_text(paragraph)
        container = "table" if paragraph.xpath("ancestor::w:tc", namespaces=NS) else "body"
        style_values = paragraph.xpath("./w:pPr/w:pStyle/@w:val", namespaces=NS)
        style = str(style_values[0]) if style_values else ""
        paragraphs.append(
            {
                "位置": f"{container}:p{index:04d}",
                "段落序号": index,
                "容器": container,
                "样式": style,
                "文本": text,
                "块哈希": block_hash(text),
                "字符数": len(normalize_text(text)),
            }
        )
    if protected:
        warnings.append("文档已启用编辑保护：可做只读检查，但自动添加批注将被阻断。")
    return paragraphs, warnings, not protected


def read_text_file(path: Path) -> tuple[str, str]:
    try:
        return path.read_text(encoding="utf-8-sig"), "utf-8"
    except UnicodeDecodeError:
        try:
            return path.read_text(encoding="gb18030"), "gb18030"
        except UnicodeDecodeError as exc:
            raise SystemExit("文本文件既不是 UTF-8，也无法按 GB18030 解码。") from exc


def split_text_paragraphs(text: str) -> list[str]:
    normalized = text.replace("\r\n", "\n").replace("\r", "\n")
    chunks = re.split(r"\n\s*\n", normalized)
    return [chunk.strip("\n") for chunk in chunks if chunk.strip()]


def extract_text_or_markdown(path: Path) -> tuple[list[dict[str, Any]], list[str]]:
    text, encoding = read_text_file(path)
    warnings = [] if encoding == "utf-8" else ["输入按 GB18030 解码，请确认字符显示正确。"]
    paragraphs: list[dict[str, Any]] = []
    for index, paragraph in enumerate(split_text_paragraphs(text), start=1):
        paragraphs.append(
            {
                "位置": f"body:p{index:04d}",
                "段落序号": index,
                "容器": "body",
                "样式": "",
                "文本": paragraph,
                "块哈希": block_hash(paragraph),
                "字符数": len(normalize_text(paragraph)),
            }
        )
    return paragraphs, warnings


def extract_pdf(path: Path) -> tuple[list[dict[str, Any]], list[str]]:
    try:
        from pypdf import PdfReader  # type: ignore
    except ImportError as exc:  # pragma: no cover - depends on host runtime
        raise SystemExit(
            "读取 PDF 需要 pypdf。请使用 Codex 工作区 Python，或在受控环境执行："
            "python -m pip install pypdf"
        ) from exc

    reader = PdfReader(path)
    paragraphs: list[dict[str, Any]] = []
    global_index = 0
    warnings = ["PDF 只做文本提取；版式、图片文字和原位批注需另行处理。"]
    for page_number, page in enumerate(reader.pages, start=1):
        page_text = page.extract_text() or ""
        page_chunks = split_text_paragraphs(page_text) or ([page_text] if page_text else [])
        for page_index, paragraph in enumerate(page_chunks, start=1):
            global_index += 1
            paragraphs.append(
                {
                    "位置": f"page:{page_number:04d}:p{page_index:04d}",
                    "段落序号": global_index,
                    "页码": page_number,
                    "容器": "page",
                    "样式": "",
                    "文本": paragraph,
                    "块哈希": block_hash(paragraph),
                    "字符数": len(normalize_text(paragraph)),
                }
            )
    return paragraphs, warnings


def punctuation_issues(text: str) -> list[str]:
    pairs = [("“", "”"), ("‘", "’"), ("（", "）"), ("(", ")"), ("《", "》"), ("【", "】"), ("[", "]")]
    issues = []
    for left, right in pairs:
        if text.count(left) != text.count(right):
            issues.append(f"{left}{right}")
    return issues


def candidate_hints(
    paragraphs: list[dict[str, Any]], long_sentence_threshold: int
) -> list[dict[str, Any]]:
    hints: list[dict[str, Any]] = []
    duplicate_map: dict[str, list[str]] = defaultdict(list)

    for paragraph in paragraphs:
        text = str(paragraph["文本"])
        normalized = normalize_text(text)
        if len(normalized) >= 12:
            duplicate_map[normalized].append(str(paragraph["位置"]))
        if not normalized:
            continue

        placeholders = sorted(set(PLACEHOLDER_RE.findall(text)))
        if placeholders:
            hints.append(
                {
                    "类型": "未完成占位符",
                    "位置": paragraph["位置"],
                    "证据": placeholders[:10],
                    "说明": "候选提示，需人工确认是否为正式占位。",
                }
            )

        absolute_claims = sorted(set(ABSOLUTE_RE.findall(text)))
        if absolute_claims:
            hints.append(
                {
                    "类型": "绝对化表述候选",
                    "位置": paragraph["位置"],
                    "证据": absolute_claims[:20],
                    "说明": "不等于错误；请核验定义、范围、时间和权威证据。",
                }
            )

        important_wording = sorted(set(IMPORTANT_WORDING_RE.findall(text)))
        if important_wording:
            hints.append(
                {
                    "类型": "重要口径核验候选",
                    "位置": paragraph["位置"],
                    "证据": important_wording[:10],
                    "说明": "请回到当前权威原文核验，不由脚本判断正误。",
                }
            )

        sentence_lengths = [len(normalize_text(sentence)) for sentence in SENTENCE_SPLIT_RE.split(text)]
        max_sentence_length = max(sentence_lengths, default=0)
        if max_sentence_length > long_sentence_threshold:
            hints.append(
                {
                    "类型": "长句候选",
                    "位置": paragraph["位置"],
                    "证据": {"最长分句字符数": max_sentence_length, "阈值": long_sentence_threshold},
                    "说明": "需结合文种、术语和朗读效果判断是否拆分。",
                }
            )

        unmatched = punctuation_issues(text)
        if unmatched:
            hints.append(
                {
                    "类型": "成对标点数量不一致",
                    "位置": paragraph["位置"],
                    "证据": unmatched,
                    "说明": "可能跨段配对，需结合上下文复核。",
                }
            )

        numbers = NUMBER_RE.findall(text)
        if numbers:
            paragraph["数字候选"] = numbers[:30]

    for text, locations in duplicate_map.items():
        if len(locations) > 1:
            hints.append(
                {
                    "类型": "完全重复段落候选",
                    "位置": locations,
                    "证据": text[:120],
                    "说明": "可能为必要复现，需结合结构和文种判断。",
                }
            )
    return hints


def extract(path: Path) -> tuple[list[dict[str, Any]], list[str], bool]:
    suffix = path.suffix.lower()
    if suffix == ".docx":
        return extract_docx(path)
    if suffix in {".txt", ".md", ".markdown"}:
        paragraphs, warnings = extract_text_or_markdown(path)
        return paragraphs, warnings, False
    if suffix == ".pdf":
        paragraphs, warnings = extract_pdf(path)
        return paragraphs, warnings, False
    if suffix == ".docm":
        raise SystemExit("不处理含宏的 .docm。请另存为 .docx 后重试。")
    raise SystemExit("不支持该文件类型。支持：.docx、.pdf、.md、.markdown、.txt")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="提取文稿结构并生成确定性审阅线索")
    parser.add_argument("input", help="原稿路径")
    parser.add_argument("--out", required=True, help="输出 JSON 路径")
    parser.add_argument("--force", action="store_true", help="覆盖已存在的 JSON 输出")
    parser.add_argument(
        "--long-sentence",
        type=int,
        default=80,
        help="长句候选阈值，默认 80 个规范化字符",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    source = Path(args.input)
    output = Path(args.out)
    if not source.is_file():
        raise SystemExit("输入文件不存在。")
    if output.suffix.lower() != ".json":
        raise SystemExit("输出文件必须使用 .json 扩展名。")
    if source.resolve() == output.resolve():
        raise SystemExit("输出路径不能与原稿相同；必须保留原稿。")
    if output.exists() and not args.force:
        raise SystemExit("输出 JSON 已存在。确认后使用 --force 覆盖。")
    if args.long_sentence < 20:
        raise SystemExit("--long-sentence 不应小于 20。")

    paragraphs, warnings, can_annotate = extract(source)
    hints = candidate_hints(paragraphs, args.long_sentence)
    non_empty = [item for item in paragraphs if normalize_text(str(item["文本"]))]
    total_chars = sum(int(item["字符数"]) for item in paragraphs)
    source_hash = sha256_file(source)

    result = {
        "版本": "1.0",
        "源文件": {
            "文件名": source.name,
            "类型": source.suffix.lower(),
            "sha256": source_hash,
        },
        "源文件_sha256": source_hash,
        "批注能力": {
            "可生成真实Word批注": can_annotate,
            "说明": "仅 DOCX 支持原位 Word 批注；其他格式生成位置化审阅清单。",
        },
        "文档统计": {
            "段落总数": len(paragraphs),
            "非空段落数": len(non_empty),
            "规范化字符数": total_chars,
            "确定性提示数": len(hints),
        },
        "段落": paragraphs,
        "确定性提示": hints,
        "警告": warnings,
        "使用说明": [
            "确定性提示只是候选线索，不等于最终审稿结论。",
            "政治口径、事实真伪、权限和保密必须由权威来源及有权人员复核。",
            "输出包含原稿文本，应保存在受控任务目录，完成后删除。",
        ],
    }

    output.parent.mkdir(parents=True, exist_ok=True)
    temporary_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(
            mode="w",
            encoding="utf-8",
            prefix=f".{output.stem}-",
            suffix=".json",
            dir=output.parent,
            delete=False,
        ) as temporary_file:
            temporary_path = Path(temporary_file.name)
            json.dump(result, temporary_file, ensure_ascii=False, indent=2)
        temporary_path.replace(output)
        temporary_path = None
    finally:
        if temporary_path is not None and temporary_path.exists():
            temporary_path.unlink()
    print(
        f"检查完成：{source.name}；段落 {len(paragraphs)}；"
        f"非空段落 {len(non_empty)}；候选提示 {len(hints)}。"
    )
    print(f"输出文件：{output.name}")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("操作已取消。", file=sys.stderr)
        raise SystemExit(130)
