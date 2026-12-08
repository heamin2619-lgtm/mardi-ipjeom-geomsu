# -*- coding: utf-8 -*-
"""
[담당자 전용] 수정한 파일을 서명해서 GitHub 에 올리고, 배포용 zip 도 새로 만든다.
  처음 한 번:  py tools\\publish_update.py --make-key   (서명 열쇠 만들기)
  수정 후:    "업데이트_올리기.bat" 더블클릭
서명 열쇠(비밀 열쇠)는 저장소 밖 %APPDATA%\\마르디_입점검수_서명키 에만 둔다. 절대 공유/업로드 금지.
"""
import argparse
import base64
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import zipfile
from datetime import datetime

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
KEY_DIR = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), "마르디_입점검수_서명키")
KEY_PATH = os.path.join(KEY_DIR, "private_key.pem")
DIST = os.path.join(os.path.dirname(REPO), "배포파일")

sys.path.insert(0, REPO)
from update import ALLOWED  # noqa: E402

REQUIRES = {"pandas": "pandas>=2.2,<4", "openpyxl": "openpyxl>=3.1,<4", "xlrd": "xlrd>=2.0,<3",
            "playwright": "playwright>=1.49,<2", "keyring": "keyring>=25,<27",
            "cryptography": "cryptography>=42,<47"}
ZIP_FILES = sorted(ALLOWED | {"2_입점검수_실행.bat", "manifest.json"})
UPDATE_README = """입점검수 자동화 업데이트 방법 (이미 쓰고 있는 노트북용, 5분)
=====================================

1) 이 zip 안의 파일을 전부 복사합니다. (★업데이트_방법.txt 는 빼도 됨)
2) 지금 쓰는 "입점검수_자동화" 폴더에 붙여넣습니다.
   "파일 바꾸기" 창이 뜨면 [대상 폴더의 파일 덮어쓰기] 를 누릅니다.
   ※ config.ini 는 이 zip 에 없으니 내 설정은 그대로 남습니다.
3) "1_설치.bat" 을 한 번 실행합니다. (부품 추가 설치, 1~2분)
   파란 경고창이 뜨면 [추가 정보] → [실행]
4) 평소처럼 "2_입점검수_실행.bat" (바탕화면 "입점검수") 실행

이번 한 번만 하면, 다음부터는 실행할 때 자동으로 최신 버전으로 바뀝니다.
(검은 창 맨 위에 [업데이트 확인] 이 나옵니다)
"""


def make_key():
    from cryptography.hazmat.primitives import serialization
    from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey
    if os.path.exists(KEY_PATH):
        print("이미 서명 열쇠가 있습니다:", KEY_PATH)
    else:
        os.makedirs(KEY_DIR, exist_ok=True)
        k = Ed25519PrivateKey.generate()
        with open(KEY_PATH, "wb") as f:
            f.write(k.private_bytes(serialization.Encoding.PEM, serialization.PrivateFormat.PKCS8,
                                    serialization.NoEncryption()))
        print("서명 열쇠를 만들었습니다:", KEY_PATH)
    pub = base64.b64encode(load_key().public_key().public_bytes(
        serialization.Encoding.Raw, serialization.PublicFormat.Raw)).decode()
    path = os.path.join(REPO, "update.py")
    text = open(path, encoding="utf-8").read()
    text = re.sub(r'PUBLIC_KEY_B64 = "[^"]*"', f'PUBLIC_KEY_B64 = "{pub}"', text)
    open(path, "w", encoding="utf-8", newline="\n").write(text)
    print("update.py 에 공개 열쇠를 넣었습니다:", pub)


def load_key():
    from cryptography.hazmat.primitives import serialization
    if not os.path.exists(KEY_PATH):
        sys.exit(f"서명 열쇠가 없습니다: {KEY_PATH}\n  처음이면 --make-key, 다른 노트북이면 백업해 둔 열쇠를 이 위치에 복사하세요.")
    return serialization.load_pem_private_key(open(KEY_PATH, "rb").read(), password=None)


def sign_manifest(note):
    files = {}
    for name in sorted(ALLOWED):
        p = os.path.join(REPO, name)
        if os.path.exists(p):
            files[name] = hashlib.sha256(open(p, "rb").read()).hexdigest()
    now = datetime.now()
    m = {"version": int(now.strftime("%Y%m%d%H%M")), "label": now.strftime("%Y-%m-%d %H:%M"),
         "note": note, "files": files, "requires": REQUIRES}
    raw = json.dumps(m, ensure_ascii=False, indent=1).encode("utf-8")
    sig = base64.b64encode(load_key().sign(raw)).decode()
    open(os.path.join(REPO, "manifest.json"), "wb").write(raw)
    open(os.path.join(REPO, "manifest.sig"), "w", encoding="ascii").write(sig)
    return m


def build_zip():
    os.makedirs(DIST, exist_ok=True)
    out = os.path.join(DIST, "입점검수_자동화.zip")
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for name in ZIP_FILES:
            z.write(os.path.join(REPO, name), f"입점검수_자동화/{name}")
        z.write(os.path.join(REPO, "config_기본.ini"), "입점검수_자동화/config.ini")
    # 이미 쓰고 있는 사람용: config.ini 없이 바뀐 파일만
    upd = os.path.join(DIST, "업데이트용_파일만.zip")
    with zipfile.ZipFile(upd, "w", zipfile.ZIP_DEFLATED) as z:
        for name in ZIP_FILES:
            z.write(os.path.join(REPO, name), name)
        z.writestr("★업데이트_방법.txt", ("﻿" + UPDATE_README).replace("\n", "\r\n").encode("utf-8"))
    return out, upd


def git(*args):
    r = subprocess.run(["git", "-C", REPO, *args], capture_output=True, text=True, encoding="utf-8")
    if r.returncode:
        sys.exit("git 오류: " + (r.stderr or r.stdout))
    return r.stdout


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--make-key", action="store_true")
    ap.add_argument("--no-push", action="store_true", help="서명과 zip 만 만들고 올리지 않기")
    ap.add_argument("-m", "--note", help="무엇을 바꿨는지 (매장 화면에 표시됨)")
    a = ap.parse_args()
    if a.make_key:
        make_key()
        return
    if "__PUBLIC_KEY__" in open(os.path.join(REPO, "update.py"), encoding="utf-8").read():
        sys.exit("update.py 에 공개 열쇠가 없습니다. 먼저 --make-key 를 실행하세요.")
    note = a.note or input("무엇을 바꿨나요? (매장 화면에 표시됨): ").strip() or "기능 개선"
    m = sign_manifest(note)
    out, upd = build_zip()
    print(f"서명 완료: 버전 {m['label']}  ({len(m['files'])}개 파일)")
    print("배포용 zip:", out)
    if a.no_push:
        return
    git("add", "-A")
    git("commit", "-m", f"업데이트 {m['label']}: {note}")
    git("push")
    print("GitHub 에 올렸습니다. 매장에서는 다음 실행 때 자동으로 바뀝니다. (반영까지 최대 5분)")


if __name__ == "__main__":
    main()
