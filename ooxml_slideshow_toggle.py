# ooxml_slideshow_toggle.py
import argparse
import csv
import io
import shutil
import sys
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED

CT_PRESENTATION = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
CT_SLIDESHOW    = "application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml"
CONTENT_TYPES   = "[Content_Types].xml"
PRESENTATION_OVERRIDES = (
    # 종종 구현에 따라 다를 수 있어 두 표현 모두 대비
    CT_PRESENTATION,
    "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
)
SLIDESHOW_OVERRIDES = (
    CT_SLIDESHOW,
    "application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml",
)

def read_entry(zf: ZipFile, name: str) -> bytes | None:
    try:
        with zf.open(name, "r") as f:
            return f.read()
    except KeyError:
        return None

def write_zip_with_replacement(src: Path, dst: Path, to_slideshow: bool) -> tuple[bool, str]:
    """
    src OOXML(zip)을 열어 [Content_Types].xml의 presentation/slideshow ContentType을 치환해서 dst로 저장.
    """
    if not src.exists():
        return False, "SRC_NOT_FOUND"

    with ZipFile(src, "r") as zin:
        ct_bytes = read_entry(zin, CONTENT_TYPES)
        if ct_bytes is None:
            return False, "NO_CONTENT_TYPES"

        # 문자열 교체 준비
        try:
            text = ct_bytes.decode("utf-8")
            encoding = "utf-8"
        except UnicodeDecodeError:
            # 가끔 UTF-8이 아닌 경우가 있으나 OOXML은 보통 UTF-8. 그래도 백업 전략.
            text = ct_bytes.decode("utf-8", errors="replace")
            encoding = "utf-8"

        before = text

        if to_slideshow:
            # presentation -> slideshow 로 치환
            for token in PRESENTATION_OVERRIDES:
                text = text.replace(token, CT_SLIDESHOW)
        else:
            # slideshow -> presentation 으로 치환
            for token in SLIDESHOW_OVERRIDES:
                text = text.replace(token, CT_PRESENTATION)

        if text == before:
            # 치환이 없었다면 이미 원하는 상태이거나, 메인 파트 매핑이 비표준일 수 있음
            # 그래도 패키지 재저장만 하고 종료
            replaced = False
        else:
            replaced = True

        # 새 ZIP 만들기
        with ZipFile(dst, "w", ZIP_DEFLATED) as zout:
            # 모든 엔트리를 그대로 복사하되, [Content_Types].xml만 교체 쓰기
            for item in zin.infolist():
                if item.filename == CONTENT_TYPES:
                    data = text.encode(encoding)
                    zout.writestr(item, data)
                else:
                    zout.writestr(item, zin.read(item.filename))

    return True, "REPLACED" if replaced else "UNCHANGED"

def process_one(path: Path, mode: str, overwrite: bool) -> tuple[str, Path | None, str]:
    """
    mode: 'to_ppsx' | 'to_pptx'
    결과: (status, dst_path, reason)
    """
    suffix = path.suffix.lower()
    if mode == "to_ppsx" and suffix != ".pptx":
        return "skip", None, "NOT_PPTX"
    if mode == "to_pptx" and suffix != ".ppsx":
        return "skip", None, "NOT_PPSX"

    dst = path.with_suffix(".ppsx" if mode == "to_ppsx" else ".pptx")
    if dst.exists() and not overwrite:
        return "skip", dst, "EXISTS"

    tmp = dst.with_suffix(dst.suffix + ".tmp")

    ok, detail = write_zip_with_replacement(
        src=path, dst=tmp, to_slideshow=(mode == "to_ppsx")
    )
    if not ok:
        if tmp.exists():
            tmp.unlink(missing_ok=True)
        return "error", None, detail

    # 완성된 tmp를 교체
    if dst.exists():
        dst.unlink()
    tmp.replace(dst)
    return "ok", dst, detail

def iter_targets(root: Path, recurse: bool, mode: str):
    pattern = "**/*" if recurse else "*"
    for p in root.glob(pattern):
        if p.is_file():
            s = p.suffix.lower()
            if mode == "to_ppsx" and s == ".pptx":
                yield p
            elif mode == "to_pptx" and s == ".ppsx":
                yield p

def main():
    ap = argparse.ArgumentParser(description="OOXML ContentType 기반 PPTX↔PPSX 전환기 (PowerPoint 호환 강화)")
    ap.add_argument("--root", required=True, help="대상 최상위 폴더")
    ap.add_argument("--recurse", action="store_true", help="하위 폴더까지 처리")
    ap.add_argument("--overwrite", action="store_true", help="목표 파일이 존재하면 덮어쓰기")
    ap.add_argument("--dry-run", action="store_true", help="실제 쓰기 없이 시뮬레이션")
    ap.add_argument("--log", default="ooxml_toggle_log.csv", help="로그 CSV 경로")
    # 동작 선택
    ap.add_argument("--to-ppsx", action="store_true", help="PPTX → PPSX 로 전환")
    ap.add_argument("--to-pptx", action="store_true", help="PPSX → PPTX 로 전환")
    args = ap.parse_args()

    if not (args.to_ppsx ^ args.to_pptx):
        print("[fatal] 하나만 선택하세요: --to-ppsx 또는 --to-pptx")
        sys.exit(2)

    root = Path(args.root).resolve()
    if not root.exists():
        print(f"[fatal] 경로 없음: {root}")
        sys.exit(2)

    mode = "to_ppsx" if args.to_ppsx else "to_pptx"
    targets = list(iter_targets(root, args.recurse, mode))
    print(f"[info] 대상 파일 수: {len(targets)}")

    with open(args.log, "w", newline="", encoding="utf-8") as fp:
        wr = csv.writer(fp)
        wr.writerow(["src_full", "dst_full", "status", "detail"])

        for src in targets:
            dst = src.with_suffix(".ppsx" if mode == "to_ppsx" else ".pptx")

            if args.dry_run:
                wr.writerow([str(src), str(dst), "dry-run", ""])
                print(f"[dry-run] {src.name} -> {dst.name}")
                continue

            status, out, detail = process_one(src, mode, args.overwrite)
            wr.writerow([str(src), "" if out is None else str(out), status, detail])

            if status == "ok":
                print(f"[ok] {src.name} -> {out.name} ({detail})")
            elif status == "skip":
                print(f"[skip] {src.name} ({detail})")
            else:
                print(f"[error] {src.name}: {detail}")

    print(f"[done] 로그: {Path(args.log).resolve()}")

if __name__ == "__main__":
    main()
