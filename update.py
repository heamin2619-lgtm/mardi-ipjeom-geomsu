# -*- coding: utf-8 -*-
"""
입점검수 자동화 - 자동 업데이트
  실행할 때마다 GitHub 에 새 버전이 있는지 확인하고, 있으면 받아서 바꿉니다.
  - 담당자의 서명(Ed25519)이 맞는 파일만 설치합니다. 서명이 틀리면 아무것도 바꾸지 않습니다.
  - 인터넷이 안 되거나 문제가 생기면 지금 버전 그대로 실행합니다.
  - config.ini(내 정보), 저장된 비밀번호, 결과 파일은 절대 건드리지 않습니다.
"""
import base64
import hashlib
import json
import os
import shutil
import subprocess
import sys
import urllib.parse
import urllib.request

HERE = os.path.dirname(os.path.abspath(__file__))
REPO_RAW = "https://raw.githubusercontent.com/heamin2619-lgtm/mardi-ipjeom-geomsu/main/"
PUBLIC_KEY_B64 = "nbxOl2CZx4eHm1JXHLZ6zrQsLXCcxcsTgZKOoyWAK7s="

# 업데이트로 바꿀 수 있는 파일 (이 밖의 파일은 서명이 맞아도 무시)
# 2_입점검수_실행.bat 은 실행 중인 파일이라 바꾸지 않음
ALLOWED = {
    "check.py", "update.py", "1_설치.bat", "3_비밀번호_다시입력.bat",
    "4_이_노트북에서_정보삭제.bat", "★설치_및_사용_설명서.txt", "설명서.html",
}


def fetch(name, timeout=8):
    url = REPO_RAW + urllib.parse.quote(name)
    req = urllib.request.Request(url, headers={"User-Agent": "mardi-updater", "Cache-Control": "no-cache"})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read()


def local_version():
    try:
        with open(os.path.join(HERE, "manifest.json"), "rb") as f:
            return int(json.loads(f.read()).get("version", 0))
    except Exception:
        return 0


def verify(data, sig_b64):
    from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PublicKey
    key = Ed25519PublicKey.from_public_bytes(base64.b64decode(PUBLIC_KEY_B64))
    key.verify(base64.b64decode(sig_b64.strip()), data)  # 틀리면 예외


def ensure_packages(requires):
    """새 버전에 필요한 부품이 없으면 설치 (서명된 목록만)"""
    for module, spec in requires.items():
        try:
            __import__(module)
        except ImportError:
            print(f"  필요한 부품 설치 중: {spec}")
            subprocess.run([sys.executable, "-m", "pip", "install", spec, "--quiet"], check=False)


def main():
    try:
        sys.stdout.reconfigure(errors="replace")
    except Exception:
        pass
    print("[업데이트 확인]")
    try:
        raw = fetch("manifest.json")
        verify(raw, fetch("manifest.sig").decode("ascii"))
        m = json.loads(raw.decode("utf-8"))
        ver = int(m["version"])
        if ver <= local_version():
            print("  최신 버전입니다.\n")
            return
        new = {}
        for name, sha in m["files"].items():
            if name not in ALLOWED or os.path.basename(name) != name:
                continue
            data = fetch(name)
            if hashlib.sha256(data).hexdigest() != sha:
                raise ValueError(f"{name} 내용이 서명과 다릅니다")
            new[name] = data
        ensure_packages(m.get("requires", {}))
        backup = os.path.join(HERE, "_이전버전")
        os.makedirs(backup, exist_ok=True)
        for name, data in new.items():
            path = os.path.join(HERE, name)
            if os.path.exists(path):
                with open(path, "rb") as f:
                    if f.read() == data:
                        continue
                shutil.copy2(path, os.path.join(backup, name))
            tmp = path + ".new"
            with open(tmp, "wb") as f:
                f.write(data)
            os.replace(tmp, path)
        with open(os.path.join(HERE, "manifest.json"), "wb") as f:
            f.write(raw)
        print(f"  새 버전으로 업데이트했습니다. ({m.get('label', ver)})")
        if m.get("note"):
            print(f"  바뀐 점: {m['note']}")
        print()
    except Exception as e:
        print(f"  업데이트를 확인하지 못했습니다. 지금 버전으로 실행합니다. ({type(e).__name__})\n")


if __name__ == "__main__":
    main()
