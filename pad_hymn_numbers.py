# pad_hymn_numbers.py
import argparse
import csv
import re
from pathlib import Path

PATTERN = re.compile(r'^찬(?P<num>\d+)_(?P<title>.+)$', re.UNICODE)

def iter_files(root: Path, recurse: bool, exts: list[str]):
    pattern = "**/*" if recurse else "*"
    for p in root.glob(pattern):
        if p.is_file() and p.suffix.lower() in exts:
            yield p

def extract_num(base: str):
    m = PATTERN.match(base)
    if not m:
        return None, None
    return m.group("num"), m.group("title")

def format_new_name(num: str, title: str, width: int):
    num_int = int(num)  # 선행 0 제거 후 정수로
    return f"찬{str(num_int).zfill(width)}_{title}"

def safe_rename(src: Path, dst: Path, overwrite: bool):
    if dst.exists():
        if not overwrite:
            return False, "exists"
        dst.unlink()
    src.rename(dst)
    return True, ""

def main():
    ap = argparse.ArgumentParser(description="찬{번호}_{제목}.(pptx|ppsx) 파일들의 번호를 자릿수에 맞춰 0채움(예: 29 → 029)")
    ap.add_argument("--root", required=True, help="대상 최상위 폴더")
    ap.add_argument("--recurse", action="store_true", help="하위 폴더까지 처리")
    ap.add_argument("--overwrite", action="store_true", help="목표 파일이 존재하면 덮어쓰기")
    ap.add_argument("--dry-run", action="store_true", help="실제 변경 없이 시뮬레이션")
    ap.add_argument("--width", type=int, default=0, help="자리수(예: 3). 0이면 자동 계산")
    ap.add_argument("--include-ppsx", action="store_true", help=".ppsx도 함께 처리")
    ap.add_argument("--log", default="pad_numbers_log.csv", help="로그 CSV 경로")
    args = ap.parse_args()

    root = Path(args.root).resolve()
    if not root.exists():
        print(f"[fatal] 경로 없음: {root}")
        return

    exts = [".pptx"]
    if args.include_ppsx:
        exts.append(".ppsx")

    files = list(iter_files(root, args.recurse, exts))
    print(f"[info] 대상 파일 수: {len(files)}")

    # 자동 자리수 계산: 폴더 내 최대 번호의 자릿수
    max_digits = 0
    if args.width <= 0:
        for f in files:
            num, title = extract_num(f.stem)
            if num is not None:
                d = len(str(int(num)))
                max_digits = max(max_digits, d)
        # 645까지 있다면 3자리가 맞음. 최소 3자리로 고정하려면 아래 줄을 원하는 값으로 설정
        width = max(3, max_digits) if max_digits > 0 else 3
    else:
        width = args.width

    print(f"[info] 적용 자리수(width): {width}")

    with open(args.log, "w", newline="", encoding="utf-8") as fp:
        wr = csv.writer(fp)
        wr.writerow(["src_full", "dst_full", "status", "reason"])

        for src in files:
            base = src.stem
            ext = src.suffix
            num, title = extract_num(base)
            if num is None:
                wr.writerow([str(src), "", "skip", "pattern_mismatch"])
                print(f"[skip] 패턴 불일치: {src.name}")
                continue

            new_base = format_new_name(num, title, width)
            if new_base == base:
                wr.writerow([str(src), str(src), "skip", "already_padded"])
                continue

            dst = src.with_name(new_base + ext)

            if args.dry_run:
                wr.writerow([str(src), str(dst), "dry-run", ""])
                print(f"[dry-run] {src.name} -> {dst.name}")
                continue

            ok, reason = safe_rename(src, dst, args.overwrite)
            wr.writerow([str(src), str(dst), "ok" if ok else "skip", reason])
            if ok:
                print(f"[rename] {src.name} -> {dst.name}")
            else:
                print(f"[skip] {src.name} ({reason})")

    print(f"[done] 완료. 로그: {Path(args.log).resolve()}")

if __name__ == "__main__":
    main()
