import argparse
import csv
import os
import shutil
import subprocess
import sys
import time
from pathlib import Path

def which_soffice(user_path: str | None) -> Path | None:
    # 1) 사용자 지정 경로 우선
    if user_path:
        p = Path(user_path)
        if p.exists():
            return p
    # 2) 일반 설치 경로 후보
    candidates = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    for c in candidates:
        if Path(c).exists():
            return Path(c)
    # 3) PATH 검색
    for p in os.environ.get("PATH", "").split(os.pathsep):
        exe = Path(p) / "soffice.exe"
        if exe.exists():
            return exe
    return None

def run_soffice_convert(soffice: Path, src: Path, outdir: Path, dry_run=False, timeout=120):
    """
    soffice --headless --convert-to pptx --outdir <outdir> <src>
    """
    if dry_run:
        return 0, "DRYRUN"
    cmd = [
        str(soffice),
        "--headless",
        "--convert-to", "pptx",
        "--outdir", str(outdir),
        str(src),
    ]
    try:
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
        return res.returncode, (res.stdout + res.stderr).strip()
    except subprocess.TimeoutExpired:
        return 124, "TIMEOUT"
    except Exception as e:
        return 1, f"EXC: {e}"

def ensure_parent(p: Path):
    p.parent.mkdir(parents=True, exist_ok=True)

def safe_rename(src: Path, dst: Path, overwrite=False, dry_run=False):
    if dst.exists():
        if not overwrite:
            return False, "EXISTS"
        if not dry_run:
            dst.unlink()
    if dry_run:
        return True, "DRYRUN"
    src.rename(dst)
    return True, "RENAMED"

def main():
    parser = argparse.ArgumentParser(description="Batch convert PPT→PPTX (LibreOffice) and rename PPTX→PPSX.")
    parser.add_argument("--root", required=True, help="처리할 최상위 폴더")
    parser.add_argument("--recurse", action="store_true", help="하위 폴더까지 처리")
    parser.add_argument("--overwrite", action="store_true", help="대상 파일이 있어도 덮어쓰기/덮어쓰기 rename")
    parser.add_argument("--dry-run", action="store_true", help="실제 쓰기 없이 시뮬레이션")
    parser.add_argument("--skip-ppsx", action="store_true", help="pptx→ppsx 단계는 생략")
    parser.add_argument("--soffice", default=None, help="soffice.exe 경로 수동 지정(옵션)")
    parser.add_argument("--log", default="convert_log.csv", help="로그 CSV 경로(기본: convert_log.csv)")
    parser.add_argument("--timeout", type=int, default=180, help="개별 변환 타임아웃(초) 기본 180")
    args = parser.parse_args()

    root = Path(args.root).resolve()
    if not root.exists():
        print(f"[fatal] 경로 없음: {root}")
        sys.exit(2)

    soffice = which_soffice(args.soffice)
    if not soffice:
        print("[fatal] soffice.exe 를 찾을 수 없음. LibreOffice 설치 또는 --soffice 로 경로 지정 필요.")
        sys.exit(3)

    # 수집
    if args.recurse:
        files = list(root.rglob("*"))
    else:
        files = list(root.glob("*"))

    ppts = [Path(f) for f in files if f.is_file() and f.suffix.lower() == ".ppt"]
    pptxs = [Path(f) for f in files if f.is_file() and f.suffix.lower() == ".pptx"]

    print(f"[info] PPT 개수: {len(ppts)} / PPTX 개수: {len(pptxs)}")
    ensure_parent(Path(args.log))

    start_all = time.time()
    with open(args.log, "w", newline="", encoding="utf-8") as fp:
        wr = csv.writer(fp)
        wr.writerow(["phase","status","src","dst","detail","elapsed_sec"])

        # 1) PPT → PPTX (LibreOffice 변환)
        for src in ppts:
            dst = src.with_suffix(".pptx")
            if dst.exists() and not args.overwrite:
                wr.writerow(["ppt_to_pptx","skip_exists",str(src),str(dst),"EXISTS",0])
                print(f"[skip] 이미 존재: {dst}")
                continue

            print(f"[convert] {src} -> {dst}")
            t0 = time.time()
            code, detail = run_soffice_convert(soffice, src, src.parent, dry_run=args.dry_run, timeout=args.timeout)
            elapsed = round(time.time()-t0, 2)

            # LibreOffice는 outdir에 새 파일 생성. 동일 이름이 생성되었는지 확인
            out_created = dst.exists() or args.dry_run
            status = "ok" if (code == 0 and out_created) else "error"
            wr.writerow(["ppt_to_pptx",status,str(src),str(dst),detail,elapsed])

        # 2) PPTX → PPSX (확장자만 변경)
        if not args.skip_ppsx:
            # 변환된 파일 포함 최신 목록 재수집
            if args.recurse:
                pptxs_now = [p for p in root.rglob("*.pptx")]
            else:
                pptxs_now = [p for p in root.glob("*.pptx")]

            for src in pptxs_now:
                dst = src.with_suffix(".ppsx")
                if dst.exists() and not args.overwrite:
                    wr.writerow(["pptx_to_ppsx","skip_exists",str(src),str(dst),"EXISTS",0])
                    print(f"[skip] 대상 존재: {dst}")
                    continue

                print(f"[rename] {src} -> {dst}")
                t0 = time.time()
                ok, detail = safe_rename(src, dst, overwrite=args.overwrite, dry_run=args.dry_run)
                elapsed = round(time.time()-t0, 2)
                wr.writerow(["pptx_to_ppsx","ok" if ok else "skip",str(src),str(dst),detail,elapsed])

    print(f"[done] 전체 완료. 로그: {Path(args.log).resolve()}  (총 {round(time.time()-start_all,2)}초)")
    print("[hint] ppsx는 pptx와 파일 구조가 동일하며, 더블클릭 시 바로 슬라이드쇼가 실행된다.")

if __name__ == "__main__":
    main()
