# GitHub 에 올릴 파일을 한 폴더(github_upload)에 모은다. 올릴 때마다 실행하세요.
#   - 프로그램 파일 + templates/fixed 의 양식 + version.json(현재 APP_VERSION 자동 기록)
#   - settings.json, _cache, _backup, error_log.txt 는 넣지 않는다(내 설정·임시파일)
import json
import os
import re
import shutil
import sys

BASE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(BASE, "github_upload")
CODE = ["hwp_table_inserter.py", "hwp_table_builder.py", "hwp_updater.py", "hwp_access.py"]
EXTRA = ["run_inserter.bat", "build_exe.bat", "prepare_github_upload.py", "prepare_github_upload.bat"]  # 올리되 자동 교체 목록에는 안 넣음


def version():
    src = open(os.path.join(BASE, "hwp_table_inserter.py"), encoding="utf-8").read()
    m = re.search(r'APP_VERSION\s*=\s*"([^"]+)"', src)
    return m.group(1) if m else "0"


def docs(sub):
    root = os.path.join(BASE, sub)
    out = []
    for d, _, fs in os.walk(root):
        for f in fs:
            if f.lower().endswith((".hwpx", ".hwp")) and not f.startswith("~"):
                out.append(os.path.relpath(os.path.join(d, f), root).replace("\\", "/"))
    return sorted(out)


def font_files():
    """글꼴(Pretendard) 파일: 이 폴더의 fonts, 없으면 한 단계 위(# God-Jaek)의 fonts 에서 찾는다"""
    for d in (os.path.join(BASE, "fonts"), os.path.join(os.path.dirname(BASE), "fonts")):
        names = [f for f in ("Pretendard-Regular.otf", "Pretendard-Bold.otf", "Pretendard-LICENSE.txt") if os.path.isfile(os.path.join(d, f))]
        if names:
            return d, names
    return "", []


def main():
    if os.path.isdir(OUT):
        shutil.rmtree(OUT)
    os.makedirs(OUT)
    ver = version()
    note = input("이번 업데이트 설명 (한 줄, 그냥 Enter 하면 비움): ").strip() if sys.stdin.isatty() else ""
    for f in CODE + EXTRA:
        p = os.path.join(BASE, f)
        if os.path.exists(p):
            shutil.copy2(p, os.path.join(OUT, f))
        elif f in CODE:
            print("없는 파일:", f)
            return 1
    tpl, fix = docs("templates"), docs("fixed")
    for sub, names in (("templates", tpl), ("fixed", fix)):
        for n in names:
            dst = os.path.join(OUT, sub, *n.split("/"))
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            shutil.copy2(os.path.join(BASE, sub, *n.split("/")), dst)
    fdir, fnames = font_files()
    if fnames:
        os.makedirs(os.path.join(OUT, "fonts"))
        for n in fnames:
            shutil.copy2(os.path.join(fdir, n), os.path.join(OUT, "fonts", n))
    else:
        print("글꼴 파일을 찾지 못했습니다(fonts 폴더) — 글꼴은 올라가지 않습니다")
    with open(os.path.join(OUT, "version.json"), "w", encoding="utf-8") as fh:
        json.dump({"version": ver, "notes": note, "files": CODE, "templates": tpl, "fixed": fix, "fonts": fnames}, fh, ensure_ascii=False, indent=1)
    print("\n버전 %s / 프로그램 파일 %d개 / 견본 %d개 / 고정 %d개 / 글꼴 %d개" % (ver, len(CODE), len(tpl), len(fix), len(fnames)))
    print("폴더:", OUT)
    print("이 폴더 안의 내용 전부를 GitHub 저장소에 올리세요(같은 이름은 덮어쓰기).")
    return 0


if __name__ == "__main__":
    code = main()
    if sys.stdin.isatty():
        input("\nEnter 를 누르면 닫습니다")
    sys.exit(code)
