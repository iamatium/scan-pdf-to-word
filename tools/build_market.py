"""打包 WorkBuddy 技能市场（开放平台）上传用的 zip。

用法: python tools/build_market.py [输出目录]
默认输出到 <repo>/dist/scan-pdf-to-word-workbuddy-v{version}.zip

说明: 仓库根目录的 SKILL.md 只保留跨客户端通用字段；市场要求的展示字段由本脚本在打包时注入。
"""
import json
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
OUT = Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else ROOT / "dist"

META = {
    "display_name": "扫描版PDF转WORD",
    "display_name_en": "Scanned PDF to Word",
    "description_zh": "扫描版/影印版 PDF 转流式可编辑 Word 并按原版版式精排：MinerU 云端 OCR、题号与选项全角点悬挂对齐、公式字符化、物理量正斜体、插图复位、灰度与页码页眉还原。",
    "description_en": (
        "Convert scanned or photocopied PDFs into fully editable Word documents faithful to the original "
        "layout: MinerU cloud OCR, hanging-indent question and option alignment, character-based formulas, "
        "physics typography, image placement restoration, grayscale illustrations, headers and page numbers."
    ),
    "author": "iamatium",
    "examples_zh": [
        "把这份扫描版 PDF 转成可编辑 Word，版式尽量和原书一样",
        "把桌面上的 a152.pdf 转成 Word，保留原题号、插图和页码",
        "这本影印教辅转成 docx，公式和图片位置要对齐原版",
    ],
    "examples_en": [
        "Convert this scanned PDF into an editable Word document matching the original layout",
        "Turn a152.pdf into Word with original question numbers, figures and page numbers",
        "Convert a photocopied textbook to docx while keeping formulas and figure positions",
    ],
}


def split_frontmatter(text: str):
    lines = text.splitlines()
    if not lines or lines[0].strip() != "---":
        raise SystemExit("SKILL.md 缺少 YAML frontmatter")
    for i in range(1, len(lines)):
        if lines[i].strip() == "---":
            return lines[1:i], "\n".join(lines[i + 1 :]).lstrip("\n")
    raise SystemExit("SKILL.md frontmatter 未闭合")


def q(s: str) -> str:
    return json.dumps(s, ensure_ascii=False)


def main():
    version = json.loads((ROOT / "package.json").read_text(encoding="utf-8"))["version"]
    meta_lines, body = split_frontmatter((ROOT / "SKILL.md").read_text(encoding="utf-8"))
    meta = {}
    for line in meta_lines:
        if ":" in line and not line.startswith((" ", "\t")):
            k, v = line.split(":", 1)
            meta[k.strip()] = v.strip()

    fm = [
        "---",
        f"name: {meta['name']}",
        f"display_name: {q(META['display_name'])}",
        f"display_name_en: {q(META['display_name_en'])}",
        f"description: {q(meta['description'])}",
        f"description_zh: {q(META['description_zh'])}",
        f"description_en: {q(META['description_en'])}",
        f"version: {version}",
        f"author: {q(META['author'])}",
        "examples_zh:",
        *[f"  - {q(x)}" for x in META["examples_zh"]],
        "examples_en:",
        *[f"  - {q(x)}" for x in META["examples_en"]],
        "---",
        "",
    ]
    skill_md = "\n".join(fm) + body + "\n"

    try:
        import yaml

        parsed = yaml.safe_load("\n".join(fm[1:-2]))
        required = [
            "name", "display_name", "display_name_en", "description",
            "description_zh", "description_en", "version", "author",
        ]
        missing = [k for k in required if not parsed.get(k)]
        if missing:
            raise SystemExit(f"frontmatter 缺字段: {missing}")
        if len(parsed.get("examples_zh", [])) > 3 or len(parsed.get("examples_en", [])) > 3:
            raise SystemExit("examples 超过 3 条")
        print("yaml 校验通过，字段:", ", ".join(parsed.keys()))
    except ImportError:
        print("未安装 PyYAML，跳过 yaml 校验")

    files = {"SKILL.md": skill_md}
    for sub in ("references", "scripts"):
        d = ROOT / sub
        if d.is_dir():
            for p in sorted(d.rglob("*")):
                if p.is_file() and "__pycache__" not in p.parts:
                    files[p.relative_to(ROOT).as_posix()] = p.read_text(encoding="utf-8")

    OUT.mkdir(parents=True, exist_ok=True)
    zip_path = OUT / f"scan-pdf-to-word-workbuddy-v{version}.zip"
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as z:
        for rel, content in files.items():
            z.writestr(rel, content)
    size = zip_path.stat().st_size
    assert size < 3 * 1024 * 1024, "zip 超过 3MB"
    print(f"生成: {zip_path}  ({size} 字节)")
    for rel in files:
        print("  ", rel)


if __name__ == "__main__":
    main()
