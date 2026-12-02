# 표 삽입기 자동 업데이트 (표준 라이브러리만 사용)
#
# GitHub 저장소의 version.json 을 읽어 지금 버전과 비교하고, 새 버전이면 파일을 내려받아 바꾼다.
#   - 프로그램 파일(.py/.pyw/.bat): 모두 내려받아 문법 확인까지 마친 뒤에만 바꾼다. 옛 파일은 _backup 폴더에 남긴다.
#   - 표 양식(templates/fixed): 내 PC에 없는 것만 새로 받는다. 이미 있는 파일은 절대 덮어쓰지 않는다.
#   - settings.json 은 건드리지 않는다.
#
# version.json 예:
# {"version": "1.1", "notes": "법령 표 개선",
#  "files": ["hwp_table_inserter.py", "hwp_table_builder.py", "hwp_updater.py"],
#  "templates": ["기본 표(연회색).hwpx"], "fixed": ["제목-1(빨강).hwpx"],
#  "fonts": ["Pretendard-Regular.otf", "Pretendard-Bold.otf"]}   # 글꼴은 fonts 폴더에 없는 것만 받는다
import json
import os
import re
import shutil
import time
import urllib.parse
import urllib.request

TIMEOUT = 8
CODE_EXT = (".py", ".pyw", ".bat")
DOC_EXT = (".hwpx", ".hwp")
FONT_EXT = (".otf", ".ttf", ".txt")


def normalize_repo(text):
    """'https://github.com/계정/저장소' 나 '계정/저장소' 를 '계정/저장소' 로 정리한다. 맞지 않으면 ''"""
    t = (text or "").strip()
    t = re.sub(r"^https?://(www\.)?github\.com/", "", t)
    t = re.sub(r"\.git$", "", t).strip("/")
    parts = t.split("/")
    if len(parts) >= 2:
        t = parts[0] + "/" + parts[1]
    return t if re.fullmatch(r"[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+", t) else ""


def parse_ver(s):
    out = []
    for p in str(s).strip().lstrip("vV").split("."):
        try:
            out.append(int(p))
        except ValueError:
            out.append(0)
    return tuple(out)


def is_newer(remote, local):
    a, b = parse_ver(remote), parse_ver(local)
    n = max(len(a), len(b))
    return a + (0,) * (n - len(a)) > b + (0,) * (n - len(b))


def raw_url(repo, branch, path):
    return "https://raw.githubusercontent.com/%s/%s/%s" % (repo, urllib.parse.quote(branch), urllib.parse.quote(path.replace("\\", "/")))


def fetch(url):
    req = urllib.request.Request(url, headers={"User-Agent": "hwp-table-inserter-updater"})
    with urllib.request.urlopen(req, timeout=TIMEOUT) as r:
        return r.read()


def safe_rel(path, exts, max_depth):
    """저장소 안의 상대 경로가 안전한지 확인해 '/' 로 정리해서 돌려준다. 안전하지 않으면 None"""
    p = str(path).replace("\\", "/").strip("/")
    parts = p.split("/")
    if not p or len(parts) > max_depth:
        return None
    for x in parts:
        if x in ("", ".", "..") or ":" in x:
            return None
    if not p.lower().endswith(exts):
        return None
    return p


def check(repo, branch, local_version):
    """새 버전 확인. 돌려주는 값: {'ok':bool, 'newer':bool, 'version':str, 'notes':str, 'manifest':dict, 'error':str}"""
    try:
        repo = normalize_repo(repo)
        if not repo:
            return {"ok": False, "error": "저장소 주소가 올바르지 않습니다"}
        # 주소 끝에 시각을 붙여 중간에 낀 임시 저장본을 피한다
        data = fetch(raw_url(repo, branch, "version.json") + "?t=%d" % int(time.time()))
        m = json.loads(data.decode("utf-8-sig"))
        ver = str(m.get("version", "")).strip()
        if not ver:
            return {"ok": False, "error": "version.json 에 version 이 없습니다"}
        return {"ok": True, "newer": is_newer(ver, local_version), "version": ver, "notes": str(m.get("notes", "")), "manifest": m}
    except Exception as e:  # 인터넷이 막혔거나 주소가 틀린 경우 — 조용히 실패해도 프로그램은 그대로 쓴다
        return {"ok": False, "error": "%s: %s" % (type(e).__name__, e)}


def doc_keys(manifest):
    """version.json 에 적힌 모든 양식을 'templates/이름' 'fixed/이름' 꼴로 돌려준다(이름이 안전한 것만)"""
    out = []
    for key in ("templates", "fixed"):
        for f in manifest.get(key, []):
            rel = safe_rel(f, DOC_EXT, 3)
            if rel is not None:
                out.append(key + "/" + rel)
    return out


def missing_docs(base_dir, manifest, seen):
    """내 PC에 없고, 이미 한 번 받았다가 내가 지운 것도 아닌 양식 목록(새로 올라온 양식)"""
    seen = set(seen or [])
    out = []
    for k in doc_keys(manifest):
        if k in seen:
            continue
        if not os.path.exists(os.path.join(base_dir, *k.split("/"))):
            out.append(k)
    return out


def fetch_docs(base_dir, repo, branch, keys, res):
    """양식 파일을 내려받는다(이미 있는 파일은 덮어쓰지 않는다). 실패해도 나머지는 계속"""
    for k in keys:
        dst = os.path.join(base_dir, *k.split("/"))
        if os.path.exists(dst):
            continue
        try:
            data = fetch(raw_url(repo, branch, k))
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            with open(dst, "wb") as fh:
                fh.write(data)
            res["added"].append(k)
        except Exception as e:
            res["warn"].append("양식 받기 실패: %s (%s)" % (k, type(e).__name__))


def missing_fonts(base_dir, manifest):
    """version.json 의 fonts 목록 중 내 PC 의 fonts 폴더(프로그램 폴더 또는 한 단계 위)에 없는 글꼴 파일 이름들"""
    out = []
    for f in manifest.get("fonts", []):
        rel = safe_rel(f, FONT_EXT, 1)
        if rel is None:
            continue
        if not any(os.path.exists(os.path.join(d, "fonts", rel)) for d in (base_dir, os.path.dirname(base_dir))):
            out.append(rel)
    return out


def fetch_fonts(base_dir, repo, branch, manifest, res=None):
    """없는 글꼴 파일만 fonts 폴더에 받는다(있으면 덮어쓰지 않는다). 실패해도 프로그램은 그대로 쓴다. 받은 파일 이름 목록을 돌려준다"""
    res = res if res is not None else {"added": [], "warn": []}
    repo = normalize_repo(repo)
    got = []
    for rel in missing_fonts(base_dir, manifest):
        try:
            data = fetch(raw_url(repo, branch, "fonts/" + rel))
            if len(data) < 1000:
                raise ValueError("파일이 너무 작음")
            dst = os.path.join(base_dir, "fonts", rel)
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            with open(dst + ".new", "wb") as fh:
                fh.write(data)
            os.replace(dst + ".new", dst)
            res["added"].append("fonts/" + rel)
            got.append(rel)
        except Exception as e:
            res["warn"].append("글꼴 받기 실패: %s (%s)" % (rel, type(e).__name__))
    return got


def apply_docs(base_dir, repo, branch, manifest, keys):
    """양식만 추가한다(프로그램은 그대로). 돌려주는 값은 apply 와 같은 꼴"""
    res = {"ok": True, "updated": [], "added": [], "warn": [], "error": ""}
    fetch_docs(base_dir, normalize_repo(repo), branch, keys, res)
    return res


def apply(base_dir, repo, branch, manifest, local_version):
    """내려받아 바꾼다. 돌려주는 값: {'ok':bool, 'updated':[...], 'added':[...], 'warn':[...], 'error':str}"""
    repo = normalize_repo(repo)
    res = {"ok": False, "updated": [], "added": [], "warn": [], "error": ""}
    try:
        code = []
        for f in manifest.get("files", []):
            rel = safe_rel(f, CODE_EXT, 1)
            if rel is None:
                res["warn"].append("건너뜀(이름 이상): %s" % f)
                continue
            code.append(rel)
        if not code:
            res["error"] = "바꿀 프로그램 파일이 목록에 없습니다"
            return res

        # 1) 프로그램 파일을 전부 먼저 받아 검사한다(하나라도 실패하면 아무것도 바꾸지 않는다)
        blobs = {}
        for rel in code:
            data = fetch(raw_url(repo, branch, rel))
            if rel.endswith((".py", ".pyw")):
                compile(data.decode("utf-8-sig"), rel, "exec")  # 문법 오류가 있으면 여기서 멈춘다
            blobs[rel] = data

        # 2) 옛 파일 백업 후 교체
        stamp = time.strftime("%Y%m%d_%H%M%S")
        bdir = os.path.join(base_dir, "_backup", "v%s_%s" % (local_version, stamp))
        for rel, data in blobs.items():
            dst = os.path.join(base_dir, rel)
            if os.path.exists(dst):
                os.makedirs(bdir, exist_ok=True)
                shutil.copy2(dst, os.path.join(bdir, rel))
            tmp = dst + ".new"
            with open(tmp, "wb") as fh:
                fh.write(data)
            os.replace(tmp, dst)
            res["updated"].append(rel)

        # 3) 표 양식: 없는 것만 추가(실패해도 업데이트 자체는 성공)
        for key in ("templates", "fixed"):
            for f in manifest.get(key, []):
                if safe_rel(f, DOC_EXT, 3) is None:
                    res["warn"].append("건너뜀(이름 이상): %s" % f)
        fetch_docs(base_dir, repo, branch, doc_keys(manifest), res)
        fetch_fonts(base_dir, repo, branch, manifest, res)      # 4) 글꼴: 없는 것만
        res["ok"] = True
        return res
    except Exception as e:
        res["error"] = "%s: %s" % (type(e).__name__, e)
        return res
