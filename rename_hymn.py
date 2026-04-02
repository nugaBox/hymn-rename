# rename_hymn.py
import argparse
import csv
import re
from pathlib import Path

FORBIDDEN = r'[\\/:*?"<>|]'  # Windows 금칙문자

def parse_name(base: str):
    """
    기대 포맷: '<num>장_<title>_새찬송가악보_PPT' (뒤 꼬리표는 없어도 동작)
    - 첫 토큰: 번호 추출 (\d+)
    - 두 번째 토큰: 제목(공백 제거)
    - 세 번째 이후는 무시
    """
    parts = base.split('_')
    if len(parts) < 2:
        return None, None

    num_token = parts[0]
    m = re.search(r'(\d+)', num_token)
    if not m:
        return None, None
    num = m.group(1)

    title_raw = parts[1]
    title_no_spaces = re.sub(r'\s+', '', title_raw)
    title_clean = re.sub(FORBIDDEN, '', title_no_spaces)
    if not title_clean:
        return None, None

    return num, title_clean

def rename_one(path: Path, overwrite: bool):
    base = path.stem  # 확장자 제외
    ext = path.suffix  # .pptx (그대로 유지)
    num, title = parse_name(base)
    if not num or not title:
        return "skip", "pattern_mismatch", None

    new_name = f"찬{num}_{title}{ext}"
    dst = path.with_name(new_name)

    if dst.exists() and not overwrite:
        return "skip", "exists", dst

    if dst.exists() and overwrite:
        dst.unlink()

    path.rename(dst)
    return "ok", "", dst

def iter_files(root: Path, recurse: bool):
    pattern = "**/*.pptx" if recurse else "*.pptx"
    for p in root.glob(pattern):
        if p.is_file():
            yield p

def main():
    ap = argparse.ArgumentParser(description="찬송가 PPTX 파일명 규칙 리네임: '<번호>장_제목_...' → '찬<번호>_<제목(공백제거)>.pptx'")
    ap.add_argument("--root", required=True, help="대상 최상위 폴더")
    ap.add_argument("--recurse", action="store_true", help="하위 폴더까지 처리")
    ap.add_argument("--overwrite", action="store_true", help="동일 이름 존재 시 덮어쓰기")
    ap.add_argument("--dry-run", action="store_true", help="실제 변경 없이 시뮬레이션")
    ap.add_argument("--log", default="rename_hymn_log.csv", help="로그 CSV 경로")
    args = ap.parse_args()

    root = Path(args.root).resolve()
    if not root.exists():
        print(f"[fatal] 경로 없음: {root}")
        return

    files = list(iter_files(root, args.recurse))
    print(f"[info] 대상 .pptx 파일 수: {len(files)}")

    with open(args.log, "w", newline="", encoding="utf-8") as fp:
        wr = csv.writer(fp)
        wr.writerow(["src_full", "dst_full", "status", "reason"])

        for src in files:
            if args.dry_run:
                # 미리 미리 목표 이름만 계산
                base = src.stem
                num, title = parse_name(base)
                if not num or not title:
                    wr.writerow([str(src), "", "skip", "pattern_mismatch"])
                    print(f"[skip] 패턴 불일치: {src.name}")
                    continue
                dst = src.with_name(f"찬{num}_{title}{src.suffix}")
                wr.writerow([str(src), str(dst), "dry-run", ""])
                print(f"[dry-run] {src.name} -> {dst.name}")
                continue

            status, reason, dst = rename_one(src, args.overwrite)
            wr.writerow([str(src), "" if dst is None else str(dst), status, reason])
            if status == "ok":
                print(f"[rename] {src.name} -> {dst.name}")
            elif status == "skip":
                print(f"[skip] {src.name} ({reason})")
            else:
                print(f"[error] {src.name}: {reason}")

    print(f"[done] 완료. 로그: {Path(args.log).resolve()}")

if __name__ == "__main__":
    main()
