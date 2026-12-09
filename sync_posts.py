"""
Auto-sync script for Arjun SE's 100 Days of Embedded Systems posts.
Scans D:\DESKTOP CONTENT\POSTS for .pptx and .pdf files, extracts Slide 1 titles,
copies new/updated decks into your portfolio repo's posts/ folder,
generates posts/manifest.json, and pushes to GitHub (triggering Cloudflare auto-deploy).

Optional (recommended) for automatic Slide 1 title extraction:
    pip install python-pptx
"""

import json
import re
import shutil
import subprocess
from pathlib import Path

SOURCE_DIR = Path(r"D:\DESKTOP CONTENT\POSTS")
REPO_DIR = Path(r"D:\DESKTOP CONTENT\Placements\website\Arjun_SE_Cloudflare_Pages_Site_v2")
POSTS_OUT = REPO_DIR / "posts"
SUPPORTED_EXTS = {".pptx", ".pdf"}


def clean_text(text: str) -> str:
    """Keep website copy free of em dashes, en dashes, hyphens, and colons."""
    cleaned = re.sub(r"[-—–:]+", " ", text)
    return re.sub(r"\s+", " ", cleaned).strip()


def extract_pptx_info(pptx_path: Path):
    """Read Slide 1 title and body keywords from a PowerPoint file if python-pptx is installed."""
    try:
        from pptx import Presentation
        prs = Presentation(str(pptx_path))
        texts = []
        for slide in list(prs.slides)[:3]:
            for shape in slide.shapes:
                if getattr(shape, "has_text_frame", False):
                    t = shape.text.strip()
                    if t:
                        texts.append(t)
        if texts:
            first_line = texts[0].splitlines()[0].strip()
            title = clean_text(first_line)
            full_text = " ".join(texts).lower()
            return title if len(title) >= 3 else clean_text(pptx_path.stem), full_text
    except Exception:
        pass
    return clean_text(pptx_path.stem), pptx_path.stem.lower()


def detect_tags(full_text: str):
    tags = []
    labels = []
    rules = [
        ("verilog", "Verilog", ["verilog", "rtl", "fpga", "vivado", "fsm", "flip flop", "counter", "mux", "adder", "gate", "digital", "vhdl", "vlsi"]),
        ("c", "Embedded C", ["embedded c", "pointer", "malloc", "struct", "bitwise", "volatile", "static", "interrupt", "isr", "memory", "c programming"]),
        ("stm32", "STM32", ["stm32", "cortex", "arm", "gpio", "uart", "spi", "i2c", "can", "adc", "pwm", "timer", "dma", "hal", "bare metal"]),
        ("linux", "Linux", ["linux", "driver", "kernel", "gdb", "makefile", "gcc", "bash", "posix", "socket", "rtos", "freertos"]),
    ]
    for tag, label, keywords in rules:
        if any(kw in full_text for kw in keywords):
            tags.append(tag)
            labels.append(label)
    if not tags:
        tags = ["c"]
        labels = ["Embedded Systems"]
    return tags, ", ".join(labels)


def parse_day(stem: str):
    m = re.search(r"day\s*([0-9]+(?:\s*\+\s*[0-9]+)?)", stem, re.I)
    if m:
        raw = re.sub(r"\s+", "", m.group(1))
        first_num = int(re.findall(r"\d+", raw)[0])
        return f"Day {raw}", first_num
    nums = re.findall(r"\d+", stem)
    sort_num = int(nums[0]) if nums else 0
    return clean_text(stem), sort_num


def main():
    if not SOURCE_DIR.exists():
        raise FileNotFoundError(f"Source folder not found: {SOURCE_DIR}")
    if not REPO_DIR.exists():
        raise FileNotFoundError(f"Website repo folder not found: {REPO_DIR}")

    POSTS_OUT.mkdir(parents=True, exist_ok=True)
    entries = []
    active_names = set()

    for src in sorted(SOURCE_DIR.iterdir()):
        if not src.is_file():
            continue
        if src.name.startswith("~$") or src.suffix.lower() not in SUPPORTED_EXTS:
            continue

        dest = POSTS_OUT / src.name
        active_names.add(src.name)

        if not dest.exists() or src.stat().st_mtime > dest.stat().st_mtime:
            shutil.copy2(src, dest)
            print(f"Copied: {src.name}")

        day_label, sort_key = parse_day(src.stem)
        if src.suffix.lower() == ".pptx":
            title, full_text = extract_pptx_info(src)
        else:
            title, full_text = clean_text(src.stem), src.stem.lower()

        # Avoid duplicating the day prefix inside the title
        if title.lower() == day_label.lower() or title.lower().replace(" ", "") == src.stem.lower().replace(" ", ""):
            title = f"Embedded Systems Study Deck {day_label}"

        tags, labels = detect_tags(full_text)
        size_kb = max(1, round(src.stat().st_size / 1024))

        entries.append({
            "day": day_label,
            "sort": sort_key,
            "title": title,
            "tags": tags,
            "labels": f"{labels}, {size_kb} KB",
            "file": f"posts/{src.name}",
            "ext": src.suffix.lower().lstrip("."),
            "summary": f"Downloadable {src.suffix.upper().lstrip('.')} study deck from the 100 Days of Embedded Systems series covering {labels}."
        })

    # Remove stale files in posts/ that were deleted from SOURCE_DIR
    for existing in POSTS_OUT.iterdir():
        if existing.name != "manifest.json" and existing.name not in active_names:
            existing.unlink()
            print(f"Removed deleted file: {existing.name}")

    entries.sort(key=lambda x: (x["sort"], x["day"]), reverse=True)
    manifest_path = POSTS_OUT / "manifest.json"
    manifest_path.write_text(json.dumps(entries, indent=2, ensure_ascii=False), encoding="utf-8")
    print(f"Updated manifest.json with {len(entries)} posts.")

    # Commit and push to GitHub only if there are changes
    status = subprocess.run(
        ["git", "status", "--porcelain", "posts"],
        cwd=REPO_DIR,
        capture_output=True,
        text=True,
        check=True
    ).stdout.strip()

    if status:
        subprocess.run(["git", "add", "posts"], cwd=REPO_DIR, check=True)
        subprocess.run(["git", "commit", "-m", f"Auto sync {len(entries)} LinkedIn study posts"], cwd=REPO_DIR, check=True)
        subprocess.run(["git", "push"], cwd=REPO_DIR, check=True)
        print("Pushed changes to GitHub. Cloudflare will auto-deploy in ~30 seconds.")
    else:
        print("No new or modified posts to push.")


if __name__ == "__main__":
    main()
