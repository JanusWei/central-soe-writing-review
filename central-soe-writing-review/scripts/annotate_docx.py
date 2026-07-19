#!/usr/bin/env python3
"""按审阅计划向 DOCX 添加真实 Word 批注，并做结构校验。"""

from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import json
import re
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import Any


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
XML_NS = "http://www.w3.org/XML/1998/namespace"
COMMENTS_REL_TYPE = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
)
COMMENTS_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
)
NS = {"w": W_NS, "pr": PKG_REL_NS, "ct": CT_NS}
SPACE_RE = re.compile(r"\s+")
LOCATION_RE = re.compile(r"^(body|table):p(\d{4,})$")

LEVEL_LABEL = {"P0": "阻断", "P1": "必改", "P2": "建议", "P3": "润色"}
REQUIRED_COMMENT_FIELDS = {
    "编号",
    "位置",
    "块哈希",
    "锚点",
    "级别",
    "类别",
    "问题",
    "依据或风险",
    "建议",
    "需要人工复核",
}


def require_lxml():
    try:
        from lxml import etree  # type: ignore
    except ImportError as exc:  # pragma: no cover - depends on host runtime
        raise SystemExit(
            "缺少依赖 lxml。请使用 Codex 工作区 Python，或在受控环境执行："
            "python -m pip install lxml"
        ) from exc
    return etree


def w(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def normalize_text(text: str) -> str:
    return SPACE_RE.sub(" ", text).strip()


def block_hash(text: str) -> str:
    return hashlib.sha256(normalize_text(text).encode("utf-8")).hexdigest()


def visible_docx_text(paragraph: Any) -> str:
    parts: list[str] = []
    for element in paragraph.iter():
        if element.tag == w("t"):
            if any(
                ancestor.tag in {w("del"), w("txbxContent")}
                for ancestor in element.iterancestors()
            ):
                continue
            parts.append(element.text or "")
        elif element.tag == w("tab"):
            parts.append("\t")
        elif element.tag in {w("br"), w("cr")}:
            parts.append("\n")
    return "".join(parts)


def xml_bytes(root: Any, etree: Any) -> bytes:
    return etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone="yes"
    )


def load_json(path: Path) -> dict[str, Any]:
    try:
        data = json.loads(path.read_text(encoding="utf-8-sig"))
    except json.JSONDecodeError as exc:
        raise SystemExit(f"批注计划 JSON 无法解析：第 {exc.lineno} 行，第 {exc.colno} 列。") from exc
    if not isinstance(data, dict):
        raise SystemExit("批注计划顶层必须是 JSON 对象。")
    return data


def validate_plan_shape(plan: dict[str, Any]) -> list[dict[str, Any]]:
    if plan.get("版本") != "1.0":
        raise SystemExit("批注计划“版本”必须为 1.0。")
    source_hash = plan.get("源文件_sha256")
    if not isinstance(source_hash, str) or not re.fullmatch(r"[0-9a-fA-F]{64}", source_hash):
        raise SystemExit("批注计划缺少有效的“源文件_sha256”。")
    comments = plan.get("批注")
    if not isinstance(comments, list) or not comments:
        raise SystemExit("批注计划“批注”必须是非空数组。")

    ids: set[str] = set()
    locations: set[str] = set()
    validated: list[dict[str, Any]] = []
    for index, item in enumerate(comments, start=1):
        if not isinstance(item, dict):
            raise SystemExit(f"第 {index} 条批注必须是对象。")
        missing = sorted(REQUIRED_COMMENT_FIELDS - set(item))
        if missing:
            raise SystemExit(f"第 {index} 条批注缺少字段：{', '.join(missing)}")
        identifier = item["编号"]
        location = item["位置"]
        level = item["级别"]
        if not isinstance(identifier, str) or not identifier.strip():
            raise SystemExit(f"第 {index} 条批注“编号”无效。")
        if identifier in ids:
            raise SystemExit(f"批注编号重复：{identifier}")
        ids.add(identifier)
        if not isinstance(location, str) or not LOCATION_RE.fullmatch(location):
            raise SystemExit(f"第 {index} 条批注“位置”格式无效：{location!r}")
        if location in locations:
            raise SystemExit(f"同一段落只能有一个主批注，重复位置：{location}")
        locations.add(location)
        if level not in LEVEL_LABEL:
            raise SystemExit(f"第 {index} 条批注“级别”必须为 P0、P1、P2 或 P3。")
        if level == "P0" and item.get("需要人工复核") is not True:
            raise SystemExit(f"第 {index} 条 P0 批注必须标记“需要人工复核”为 true。")
        if not isinstance(item.get("需要人工复核"), bool):
            raise SystemExit(f"第 {index} 条批注“需要人工复核”必须为布尔值。")
        for field in ("块哈希", "锚点", "类别", "问题", "依据或风险", "建议"):
            if not isinstance(item.get(field), str) or not item[field].strip():
                raise SystemExit(f"第 {index} 条批注“{field}”必须是非空字符串。")
        if not re.fullmatch(r"[0-9a-fA-F]{64}", item["块哈希"]):
            raise SystemExit(f"第 {index} 条批注“块哈希”无效。")
        for optional in ("建议改写", "核验要求"):
            value = item.get(optional)
            if value is not None and not isinstance(value, str):
                raise SystemExit(f"第 {index} 条批注“{optional}”必须是字符串或 null。")
        validated.append(item)
    return validated


def read_package(path: Path, etree: Any) -> tuple[dict[str, bytes], Any, Any, Any, Any]:
    try:
        with zipfile.ZipFile(path, "r") as package:
            bad_member = package.testzip()
            if bad_member:
                raise SystemExit(f"DOCX 压缩包损坏：{bad_member}")
            files = {info.filename: package.read(info.filename) for info in package.infolist()}
    except zipfile.BadZipFile as exc:
        raise SystemExit("不是有效 DOCX 压缩包。") from exc

    required = {"word/document.xml", "[Content_Types].xml"}
    missing = required - set(files)
    if missing:
        raise SystemExit(f"不是有效 DOCX，缺少：{', '.join(sorted(missing))}")

    document_root = etree.fromstring(files["word/document.xml"])
    content_types_root = etree.fromstring(files["[Content_Types].xml"])

    rels_name = "word/_rels/document.xml.rels"
    if rels_name in files:
        rels_root = etree.fromstring(files[rels_name])
    else:
        rels_root = etree.Element(f"{{{PKG_REL_NS}}}Relationships", nsmap={None: PKG_REL_NS})

    if "word/comments.xml" in files:
        comments_root = etree.fromstring(files["word/comments.xml"])
    else:
        comments_root = etree.Element(w("comments"), nsmap={"w": W_NS})
    return files, document_root, content_types_root, rels_root, comments_root


def paragraph_records(document_root: Any) -> tuple[list[Any], list[dict[str, Any]]]:
    nodes = document_root.xpath(
        ".//w:body//w:p[not(ancestor::w:txbxContent)]", namespaces=NS
    )
    records: list[dict[str, Any]] = []
    for index, paragraph in enumerate(nodes, start=1):
        text = visible_docx_text(paragraph)
        container = "table" if paragraph.xpath("ancestor::w:tc", namespaces=NS) else "body"
        records.append(
            {
                "位置": f"{container}:p{index:04d}",
                "文本": text,
                "块哈希": block_hash(text),
            }
        )
    return list(nodes), records


def validate_plan_against_source(
    plan: dict[str, Any], comments: list[dict[str, Any]], source: Path, records: list[dict[str, Any]]
) -> list[int]:
    actual_source_hash = sha256_file(source)
    if plan["源文件_sha256"].lower() != actual_source_hash.lower():
        raise SystemExit("源文件 SHA-256 与批注计划不一致，原稿可能已经变化。")

    record_map = {record["位置"]: (index, record) for index, record in enumerate(records)}
    target_indexes: list[int] = []
    for item in comments:
        location = item["位置"]
        if location not in record_map:
            raise SystemExit(f"批注位置不存在：{location}")
        index, record = record_map[location]
        if item["块哈希"].lower() != record["块哈希"].lower():
            raise SystemExit(f"段落块哈希不一致：{location}")
        text = str(record["文本"])
        anchor = item["锚点"]
        occurrences = text.count(anchor)
        if occurrences == 0:
            raise SystemExit(f"锚点不在目标段落中：{location}，锚点={anchor!r}")
        if occurrences > 1:
            raise SystemExit(f"锚点在目标段落中出现多次，无法唯一确认：{location}")
        if not normalize_text(text):
            raise SystemExit(f"不能向空段落添加批注：{location}")
        target_indexes.append(index)
    return target_indexes


def relationship_targets_comments(relationship: Any) -> bool:
    target = relationship.get("Target")
    target_mode = relationship.get("TargetMode")
    return target == "comments.xml" and target_mode in {None, "Internal"}


def ensure_relationship(rels_root: Any, etree: Any) -> None:
    existing = rels_root.xpath(
        "./pr:Relationship[@Type=$rel_type]", namespaces=NS, rel_type=COMMENTS_REL_TYPE
    )
    valid = [relationship for relationship in existing if relationship_targets_comments(relationship)]
    if len(existing) == 1 and len(valid) == 1:
        return
    if existing:
        targets = ", ".join(str(item.get("Target", "")) for item in existing)
        raise SystemExit(
            "检测到批注关系重复或未指向 comments.xml，无法安全追加批注。"
            f"现有目标：{targets or '<空>'}"
        )
    numeric_ids: list[int] = []
    for relationship in rels_root.xpath("./pr:Relationship", namespaces=NS):
        match = re.fullmatch(r"rId(\d+)", relationship.get("Id", ""))
        if match:
            numeric_ids.append(int(match.group(1)))
    relationship = etree.SubElement(rels_root, f"{{{PKG_REL_NS}}}Relationship")
    relationship.set("Id", f"rId{max(numeric_ids, default=0) + 1}")
    relationship.set("Type", COMMENTS_REL_TYPE)
    relationship.set("Target", "comments.xml")


def ensure_content_type(content_types_root: Any, etree: Any) -> None:
    existing = content_types_root.xpath(
        "./ct:Override[@PartName='/word/comments.xml']", namespaces=NS
    )
    if len(existing) == 1:
        existing[0].set("ContentType", COMMENTS_CONTENT_TYPE)
        return
    if len(existing) > 1:
        raise SystemExit("检测到重复的 comments.xml 内容类型声明，无法安全追加批注。")
    override = etree.SubElement(content_types_root, f"{{{CT_NS}}}Override")
    override.set("PartName", "/word/comments.xml")
    override.set("ContentType", COMMENTS_CONTENT_TYPE)


def next_comment_id(comments_root: Any) -> int:
    ids: list[int] = []
    for comment in comments_root.xpath("./w:comment", namespaces=NS):
        try:
            ids.append(int(comment.get(w("id"))))
        except (TypeError, ValueError):
            continue
    return max(ids, default=-1) + 1


def ensure_not_protected(files: dict[str, bytes], etree: Any) -> None:
    settings = files.get("word/settings.xml")
    if settings is None:
        return
    settings_root = etree.fromstring(settings)
    protections = settings_root.xpath(".//w:documentProtection", namespaces=NS)
    if not protections:
        return
    enforcement = str(protections[0].get(w("enforcement"), "")).lower()
    if enforcement in {"1", "true", "on"}:
        raise SystemExit("文档已启用编辑保护，已阻断自动添加批注。请在获授权后解除保护并另存副本。")


def insert_comment_anchor(paragraph: Any, comment_id: int, etree: Any) -> None:
    range_start = etree.Element(w("commentRangeStart"))
    range_start.set(w("id"), str(comment_id))
    insert_at = 1 if len(paragraph) and paragraph[0].tag == w("pPr") else 0
    paragraph.insert(insert_at, range_start)

    range_end = etree.Element(w("commentRangeEnd"))
    range_end.set(w("id"), str(comment_id))
    paragraph.append(range_end)

    reference_run = etree.SubElement(paragraph, w("r"))
    run_properties = etree.SubElement(reference_run, w("rPr"))
    run_style = etree.SubElement(run_properties, w("rStyle"))
    run_style.set(w("val"), "CommentReference")
    reference = etree.SubElement(reference_run, w("commentReference"))
    reference.set(w("id"), str(comment_id))


def comment_lines(item: dict[str, Any]) -> list[str]:
    level = item["级别"]
    lines = [
        f"[{level}][{item['类别']}][{LEVEL_LABEL[level]}]",
        f"问题：{item['问题'].strip()}",
        f"风险：{item['依据或风险'].strip()}",
        f"建议：{item['建议'].strip()}",
    ]
    replacement = item.get("建议改写")
    if isinstance(replacement, str) and replacement.strip():
        lines.append(f"建议改写：{replacement.strip()}")
    verification = item.get("核验要求")
    if isinstance(verification, str) and verification.strip():
        lines.append(f"核验：{verification.strip()}")
    if item.get("需要人工复核") is True:
        lines.append("处理：需人工复核。")
    return lines


def append_comment_body(
    comments_root: Any,
    comment_id: int,
    item: dict[str, Any],
    author: str,
    initials: str,
    etree: Any,
) -> None:
    comment = etree.SubElement(comments_root, w("comment"))
    comment.set(w("id"), str(comment_id))
    comment.set(w("author"), author)
    comment.set(w("initials"), initials)
    timestamp = dt.datetime.now(dt.timezone.utc).replace(microsecond=0).isoformat()
    comment.set(w("date"), timestamp.replace("+00:00", "Z"))

    for line in comment_lines(item):
        paragraph = etree.SubElement(comment, w("p"))
        paragraph_properties = etree.SubElement(paragraph, w("pPr"))
        paragraph_style = etree.SubElement(paragraph_properties, w("pStyle"))
        paragraph_style.set(w("val"), "CommentText")
        run = etree.SubElement(paragraph, w("r"))
        text = etree.SubElement(run, w("t"))
        text.set(f"{{{XML_NS}}}space", "preserve")
        text.text = line


def write_package(
    source: Path,
    temporary: Path,
    overrides: dict[str, bytes],
) -> None:
    with zipfile.ZipFile(source, "r") as input_package, zipfile.ZipFile(
        temporary, "w", zipfile.ZIP_DEFLATED
    ) as output_package:
        existing_names: set[str] = set()
        for info in input_package.infolist():
            existing_names.add(info.filename)
            data = overrides.get(info.filename, input_package.read(info.filename))
            output_package.writestr(info, data)
        for name, data in overrides.items():
            if name not in existing_names:
                output_package.writestr(name, data)


def validate_comment_structure(path: Path, expected_ids: list[int] | None = None) -> dict[str, Any]:
    etree = require_lxml()
    try:
        with zipfile.ZipFile(path, "r") as package:
            bad_member = package.testzip()
            if bad_member:
                raise ValueError(f"ZIP 成员损坏：{bad_member}")
            names = set(package.namelist())
            required = {
                "word/document.xml",
                "word/comments.xml",
                "word/_rels/document.xml.rels",
                "[Content_Types].xml",
            }
            missing = required - names
            if missing:
                raise ValueError(f"缺少批注部件：{', '.join(sorted(missing))}")
            document_root = etree.fromstring(package.read("word/document.xml"))
            comments_root = etree.fromstring(package.read("word/comments.xml"))
            rels_root = etree.fromstring(package.read("word/_rels/document.xml.rels"))
            content_types_root = etree.fromstring(package.read("[Content_Types].xml"))
    except (zipfile.BadZipFile, ValueError) as exc:
        raise SystemExit(f"批注结构校验失败：{exc}") from exc

    relationship_candidates = rels_root.xpath(
        "./pr:Relationship[@Type=$rel_type]", namespaces=NS, rel_type=COMMENTS_REL_TYPE
    )
    relationships = [
        relationship
        for relationship in relationship_candidates
        if relationship_targets_comments(relationship)
    ]
    if len(relationship_candidates) != 1 or len(relationships) != 1:
        raise SystemExit("批注结构校验失败：主文档的 comments.xml 关系缺失、重复或目标错误。")
    override_candidates = content_types_root.xpath(
        "./ct:Override[@PartName='/word/comments.xml']", namespaces=NS
    )
    overrides = content_types_root.xpath(
        "./ct:Override[@PartName='/word/comments.xml' and @ContentType=$content_type]",
        namespaces=NS,
        content_type=COMMENTS_CONTENT_TYPE,
    )
    if len(override_candidates) != 1 or len(overrides) != 1:
        raise SystemExit("批注结构校验失败：comments 内容类型缺失、重复或错误。")

    comment_ids = {
        int(value)
        for value in comments_root.xpath("./w:comment/@w:id", namespaces=NS)
        if str(value).lstrip("-").isdigit()
    }
    start_ids = [
        int(value)
        for value in document_root.xpath(".//w:commentRangeStart/@w:id", namespaces=NS)
        if str(value).lstrip("-").isdigit()
    ]
    end_ids = [
        int(value)
        for value in document_root.xpath(".//w:commentRangeEnd/@w:id", namespaces=NS)
        if str(value).lstrip("-").isdigit()
    ]
    reference_ids = [
        int(value)
        for value in document_root.xpath(".//w:commentReference/@w:id", namespaces=NS)
        if str(value).lstrip("-").isdigit()
    ]
    ids_to_check = set(expected_ids) if expected_ids is not None else set(start_ids + end_ids + reference_ids)
    for comment_id in sorted(ids_to_check):
        if comment_id not in comment_ids:
            raise SystemExit(f"批注结构校验失败：批注 {comment_id} 缺少正文。")
        comment_nodes = comments_root.xpath(
            "./w:comment[@w:id=$comment_id]", namespaces=NS, comment_id=str(comment_id)
        )
        if len(comment_nodes) != 1:
            raise SystemExit(f"批注结构校验失败：批注 {comment_id} 正文节点数量不是 1。")
        comment_node = comment_nodes[0]
        author = str(comment_node.get(w("author"), "")).strip()
        date = str(comment_node.get(w("date"), "")).strip()
        body = "".join(comment_node.xpath(".//w:t/text()", namespaces=NS)).strip()
        if not author:
            raise SystemExit(f"批注结构校验失败：批注 {comment_id} 缺少作者。")
        if not date:
            raise SystemExit(f"批注结构校验失败：批注 {comment_id} 缺少日期。")
        if not body:
            raise SystemExit(f"批注结构校验失败：批注 {comment_id} 正文为空。")
        if start_ids.count(comment_id) != 1:
            raise SystemExit(f"批注结构校验失败：批注 {comment_id} 起点数量不是 1。")
        if end_ids.count(comment_id) != 1:
            raise SystemExit(f"批注结构校验失败：批注 {comment_id} 终点数量不是 1。")
        if reference_ids.count(comment_id) != 1:
            raise SystemExit(f"批注结构校验失败：批注 {comment_id} 引用数量不是 1。")

    return {
        "comments_xml批注数": len(comment_ids),
        "主文档批注数": len(set(start_ids + end_ids + reference_ids)),
        "本次校验批注数": len(ids_to_check),
        "关系有效": True,
        "内容类型有效": True,
    }


def apply_annotations(args: argparse.Namespace) -> None:
    source = Path(args.input)
    plan_path = Path(args.review_plan)
    output = Path(args.out)
    if not source.is_file():
        raise SystemExit("输入 DOCX 不存在。")
    if source.suffix.lower() == ".docm":
        raise SystemExit("不处理含宏的 .docm。请另存为 .docx 后重试。")
    if source.suffix.lower() != ".docx" or output.suffix.lower() != ".docx":
        raise SystemExit("输入和输出都必须使用 .docx 扩展名。")
    if not plan_path.is_file():
        raise SystemExit("批注计划不存在。")
    if source.resolve() == output.resolve():
        raise SystemExit("输出路径不能与原稿相同；必须保留原稿。")
    if output.exists() and not args.force:
        raise SystemExit("输出文件已存在。确认后使用 --force 覆盖。")

    etree = require_lxml()
    plan = load_json(plan_path)
    comments = validate_plan_shape(plan)
    files, document_root, content_types_root, rels_root, comments_root = read_package(
        source, etree
    )
    ensure_not_protected(files, etree)
    paragraphs, records = paragraph_records(document_root)
    target_indexes = validate_plan_against_source(plan, comments, source, records)
    original_visible_text = [record["文本"] for record in records]

    ensure_relationship(rels_root, etree)
    ensure_content_type(content_types_root, etree)
    next_id = next_comment_id(comments_root)
    created_ids: list[int] = []
    for item, paragraph_index in zip(comments, target_indexes):
        comment_id = next_id
        next_id += 1
        insert_comment_anchor(paragraphs[paragraph_index], comment_id, etree)
        append_comment_body(
            comments_root,
            comment_id,
            item,
            author=args.author,
            initials=args.initials,
            etree=etree,
        )
        created_ids.append(comment_id)

    overrides = {
        "word/document.xml": xml_bytes(document_root, etree),
        "word/comments.xml": xml_bytes(comments_root, etree),
        "word/_rels/document.xml.rels": xml_bytes(rels_root, etree),
        "[Content_Types].xml": xml_bytes(content_types_root, etree),
    }

    output.parent.mkdir(parents=True, exist_ok=True)
    temporary_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(
            prefix=f".{output.stem}-", suffix=".docx", dir=output.parent, delete=False
        ) as temporary_file:
            temporary_path = Path(temporary_file.name)
        write_package(source, temporary_path, overrides)
        validation = validate_comment_structure(temporary_path, expected_ids=created_ids)

        with zipfile.ZipFile(temporary_path, "r") as package:
            rendered_document = etree.fromstring(package.read("word/document.xml"))
        _, new_records = paragraph_records(rendered_document)
        new_visible_text = [record["文本"] for record in new_records]
        if new_visible_text != original_visible_text:
            raise SystemExit("批注后可见正文发生变化，已阻断输出。")

        if output.exists() and not args.force:
            raise SystemExit("输出文件已存在，未覆盖。")
        temporary_path.replace(output)
        temporary_path = None
    finally:
        if temporary_path is not None and temporary_path.exists():
            temporary_path.unlink()

    print(
        f"批注完成：新增 {len(created_ids)} 条；原稿未覆盖；"
        f"可见正文一致；结构校验通过。"
    )
    print(f"输出文件：{output.name}")
    print(json.dumps(validation, ensure_ascii=False))


def check_annotations(path: Path) -> None:
    if not path.is_file():
        raise SystemExit("待校验 DOCX 不存在。")
    result = validate_comment_structure(path)
    print("批注结构校验通过。")
    print(json.dumps(result, ensure_ascii=False))


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="向 DOCX 添加真实 Word 批注并校验结构")
    parser.add_argument("input", help="原稿或待校验 DOCX")
    parser.add_argument("review_plan", nargs="?", help="UTF-8 JSON 批注计划")
    parser.add_argument("--out", help="带批注 DOCX 输出路径")
    parser.add_argument("--author", default="AI文稿评审", help="批注作者")
    parser.add_argument("--initials", default="AI", help="批注作者缩写")
    parser.add_argument("--force", action="store_true", help="覆盖已存在的输出文件")
    parser.add_argument("--check", action="store_true", help="只校验现有 DOCX 批注结构")
    args = parser.parse_args()
    if args.check:
        if args.review_plan or args.out:
            parser.error("--check 模式不需要批注计划或 --out。")
    elif not args.review_plan or not args.out:
        parser.error("添加批注时必须提供批注计划和 --out。")
    return args


def main() -> None:
    args = parse_args()
    if args.check:
        check_annotations(Path(args.input))
    else:
        apply_annotations(args)


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("操作已取消。", file=sys.stderr)
        raise SystemExit(130)
