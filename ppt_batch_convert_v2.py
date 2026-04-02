import argparse
import csv
import os
import subprocess
import sys
import time
from pathlib import Path

# --------- 유틸 ---------
def which_soffice(user_path: str | None) -> Path | None:
    if user_path:
        p = Path(user_path)
        if p.exists():
            return p
    candidates = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    for c in candidates:
        if Path(c).exists():
            return Path(c)
    for p in os.environ.get("PATH", "").split(os.pathsep):
        exe = Path(p) / "soffice.exe"
        if exe.exists():
            return exe
    return None

def run_soffice_convert(soffice: Path, src: Path, outdir: Path,
                        fmt: str, filter_name: str | None = None,
                        timeout=180, dry_run=False):
    """
    LibreOffice 변환 실행
    fmt: 'pptx' 또는 'ppsx' 등
    filter_name: LibreOffice 필터명 (예: 'Impress MS PowerPoint 2007 XML AutoPlay')
    """
    if dry_run:
        return 0, "DRYRUN"

    if filter_name:
        convert_arg = f"{fmt}:{filter_name}"
    else:
        convert_arg = fmt

    cmd = [
        str(soffice),
        "--headless",
        "--convert-to", convert_arg,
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

def walk_files(root: Path, recurse: bool, exts: tuple[str, ...]):
    if recurse:
        it = root.rglob("*")
    else:
        it = root.glob("*")
    for p in it:
        if p.is_file() and p.suffix.lower() in exts:
            yield p

# --------- 메인 파이프라인 ---------
def phase_ppt_to_pptx(soffice: Path, files: list[Path], wr, overwrite=False, dry_run=False, timeout=180):
    print(f"[phase] PPT → PPTX (LibreOffice)")
    for src in files:
        dst = src.with_suffix(".pptx")
        if dst.exists() and not overwrite:
            wr.writerow(["ppt_to_pptx", "skip_exists", str(src), str(dst), "EXISTS", 0])
            print(f"[skip] {dst} already exists")
            continue
        t0 = time.time()
        # PPTX 필터(명시적으로 지정해 안정성 확보)
        code, detail = run_soffice_convert(
            soffice, src, src.parent,
            fmt="pptx", filter_name="Impress MS PowerPoint 2007 XML",
            timeout=timeout, dry_run=dry_run
        )
        elapsed = round(time.time() - t0, 2)
        ok = (code == 0) and (dst.exists() or dry_run)
        wr.writerow(["ppt_to_pptx", "ok" if ok else "error", str(src), str(dst), detail, elapsed])
        print(f"[convert:{'ok' if ok else 'err'}] {src.name} -> {dst.name}")

def phase_pptx_to_ppsx_proper(soffice: Path, files: list[Path], wr, overwrite=False, dry_run=False, timeout=180):
    print(f"[phase] PPTX → PPSX (LibreOffice AutoPlay 필터)")
    # LibreOffice의 공식 필터명: 둘 다 ppsx를 내보냄. 1차 실패 시 2차 시도.
    filters = [
        "Impress MS PowerPoint 2007 XML AutoPlay",
        "Impress Office Open XML AutoPlay",
    ]
    for src in files:
        dst = src.with_suffix(".ppsx")
        if dst.exists() and not overwrite:
            wr.writerow(["pptx_to_ppsx", "skip_exists", str(src), str(dst), "EXISTS", 0])
            print(f"[skip] {dst} already exists")
            continue

        # 기존에 rename으로 만들어진 잘못된 ppsx가 있다면 먼저 제거(overwrite일 때)
        if overwrite and dst.exists() and not dry_run:
            dst.unlink()

        # 필터 시도
        t0 = time.time()
        last_detail = ""
        ok = False
        for f in filters:
            code, detail = run_soffice_convert(
                soffice, src, src.parent, fmt="ppsx", filter_name=f,
                timeout=timeout, dry_run=dry_run
            )
            last_detail = f"{f} -> code={code}; {detail}"
            # 변환 성공 판단: 코드 0 + 결과 파일 존재
            if code == 0 and (dst.exists() or dry_run):
                ok = True
                break

        elapsed = round(time.time() - t0, 2)
        wr.writerow(["pptx_to_ppsx", "ok" if ok else "error", str(src), str(dst), last_detail, elapsed])
        print(f"[convert:{'ok' if ok else 'err'}] {src.name} -> {dst.name}")

def phase_revert_ppsx_to_pptx(files: list[Path], wr, overwrite=False, dry_run=False):
    print(f"[phase] PPSX → PPTX (확장자 원복)")
    for src in files:
        dst = src.with_suffix(".pptx")
        t0 = time.time()
        ok, detail = safe_rename(src, dst, overwrite=overwrite, dry_run=dry_run)
        elapsed = round(time.time() - t0, 2)
        wr.writerow(["ppsx_to_pptx", "ok" if ok else "skip", str(src), str(dst), detail, elapsed])
        print(f"[rename:{'ok' if ok else 'skip'}] {src.name} -> {dst.name} ({detail})")

def main():
    ap = argparse.ArgumentParser(description="PPT→PPTX, PPTX→PPSX(정식), PPSX→PPTX(원복) 배치 변환기")
    ap.add_argument("--root", required=True, help="처리할 최상위 폴더")
    ap.add_argument("--recurse", action="store_true", help="하위 폴더까지 처리")
    ap.add_argument("--overwrite", action="store_true", help="대상 존재 시 덮어쓰기/선삭제")
    ap.add_argument("--dry-run", action="store_true", help="실제 쓰기 없이 시뮬레이션")
    ap.add_argument("--soffice", default=None, help="soffice.exe 경로(미지정 시 자동 탐색)")
    ap.add_argument("--timeout", type=int, default=180, help="개별 변환 타임아웃(초)")
    ap.add_argument("--log", default="convert_log.csv", help="CSV 로그 경로")

    # 실행 단계 선택
    ap.add_argument("--do-ppt-to-pptx", action="store_true", help="PPT를 PPTX로 변환")
    ap.add_argument("--do-pptx-to-ppsx", action="store_true", help="PPTX를 PPSX(정식)로 변환")
    ap.add_argument("--revert-ppsx", action="store_true", help="PPSX를 PPTX로 원복(확장자 되돌리기)")

    args = ap.parse_args()

    root = Path(args.root).resolve()
    if not root.exists():
        print(f"[fatal] 경로 없음: {root}")
        sys.exit(2)

    soffice = which_soffice(args.soffice)
    if not soffice:
        print("[fatal] soffice.exe 를 찾을 수 없음. LibreOffice 설치 또는 --soffice 로 경로 지정 필요.")
        sys.exit(3)

    # 대상 파일 수집
    ppt_files   = list(walk_files(root, args.recurse, (".ppt",)))
    pptx_files  = list(walk_files(root, args.recurse, (".pptx",)))
    ppsx_files  = list(walk_files(root, args.recurse, (".ppsx",)))

    print(f"[info] PPT: {len(ppt_files)}  PPTX: {len(pptx_files)}  PPSX: {len(ppsx_files)}")
    ensure_parent(Path(args.log))

    start_all = time.time()
    with open(args.log, "w", newline="", encoding="utf-8") as fp:
        wr = csv.writer(fp)
        wr.writerow(["phase","status","src","dst","detail","elapsed_sec"])

        if args.do_ppt_to_pptx:
            phase_ppt_to_pptx(soffice, ppt_files, wr,
                              overwrite=args.overwrite, dry_run=args.dry_run, timeout=args.timeout)

        if args.do_pptx_to_ppsx:
            # 최신 PPTX 재수집(앞 단계에서 갓 생성된 파일 포함)
            pptx_files = list(walk_files(root, args.recurse, (".pptx",)))
            phase_pptx_to_ppsx_proper(soffice, pptx_files, wr,
                                      overwrite=args.overwrite, dry_run=args.dry_run, timeout=args.timeout)

        if args.revert_ppsx:
            ppsx_files = list(walk_files(root, args.recurse, (".ppsx",)))
            phase_revert_ppsx_to_pptx(ppsx_files, wr,
                                      overwrite=args.overwrite, dry_run=args.dry_run)

    print(f"[done] 전체 완료: {round(time.time()-start_all,2)}초  로그: {Path(args.log).resolve()}")

if __name__ == "__main__":
    main()
