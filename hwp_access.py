# 표 삽입기 접속 승인 (표준 라이브러리만 사용)
# 딸깍 지도·법령 뷰어와 같은 승인 서버(Apps Script)를 쓴다. 소속·이름으로 요청 → 관리자가 승인해야 쓸 수 있다.
# 요청에는 '[표삽입] ' 표시가 붙어 관리자 화면에서 구분된다.
import json
import re
import secrets
import urllib.parse
import urllib.request

URL = "https://script.google.com/macros/s/AKfycbz0L4xw4vzUfsn_TgFKn1h41ANo-Iyy6owntaMn6CWlG_FGMw8nzdK82XwF-_tjNC2H/exec"
PREFIX = "[표삽입] "
TIMEOUT = 15
DEVICES = ["노트북", "PC", "기타"]


def new_id():
    return secrets.token_hex(16)  # 32자리 16진수 (법령 뷰어와 같은 형식)


def call(params, url=None):
    """서버에 묻고 JSON(dict)을 돌려준다. 연결 실패·형식 오류는 예외"""
    q = dict(params)
    q["cb"] = "cb"
    full = (url or URL) + "?" + urllib.parse.urlencode(q, quote_via=urllib.parse.quote)
    req = urllib.request.Request(full, headers={"User-Agent": "hwp-table-inserter"})
    with urllib.request.urlopen(req, timeout=TIMEOUT) as r:  # script.google.com 의 이동(302)은 자동으로 따라간다
        text = r.read().decode("utf-8", "replace")
    m = re.match(r"^\s*[\w$.]*\((.*)\)\s*;?\s*$", text, re.S)
    if not m:
        raise ValueError("서버 응답을 읽지 못했습니다")
    d = json.loads(m.group(1))
    return d if isinstance(d, dict) else {}


def request(acc_id, org, name, device, url=None):
    return call({"a": "req", "id": acc_id, "o": PREFIX + org, "n": "%s · %s" % (name, device)}, url)


def status(acc_id, url=None):
    return call({"a": "st", "id": acc_id}, url)


def check_admin(key, url=None):
    return bool(call({"a": "chk", "k": key}, url).get("ok"))
