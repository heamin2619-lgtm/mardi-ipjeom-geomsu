# -*- coding: utf-8 -*-
"""
마르디 입점검수 자동화
  1) good-md 사이트에 로그인해서 '매장입점검수' 출고 내역을 기간으로 조회(엑셀 다운로드와 같은 데이터)
  2) 카톡으로 받은 패킹리스트 엑셀들을 읽어서
  3) 출고번호별로 자동 매칭 → 바코드별 수량 비교 → 결과 엑셀 생성

사용:  py check.py                     (설정은 config.ini)
       py check.py --site-file 매장입점_xxx.xlsx   (사이트 로그인 없이, 직접 받은 엑셀로 비교)
"""
import argparse
import configparser
import glob
import os
import re
import sys
import time
import unicodedata
import xml.etree.ElementTree as ET
from datetime import date, datetime, timedelta

import pandas as pd

HERE = os.path.dirname(os.path.abspath(__file__))
BASE_URL = "https://fashion.good-md.com:5180"
LOGIN_PAGE = BASE_URL + "/fashion/index.html"
API_URL = BASE_URL + "/fashionsvr/chul/chul41/getSIpgoList"
NS = "{http://www.nexacroplatform.com/platform/dataset}"


# ───────────────────────── 설정 ─────────────────────────
def desktop_dir():
    """실제 바탕화면 경로 (OneDrive 로 옮겨진 바탕화면도 찾음)"""
    try:
        import ctypes
        buf = ctypes.create_unicode_buffer(260)
        if ctypes.windll.shell32.SHGetFolderPathW(None, 0x10, None, 0, buf) == 0 and os.path.isdir(buf.value):
            return buf.value
    except Exception:
        pass
    return os.path.join(os.path.expanduser("~"), "Desktop")


def load_config():
    cfg = configparser.ConfigParser()
    path = os.path.join(HERE, "config.ini")
    if not os.path.exists(path):
        sys.exit("config.ini 파일이 없습니다.")
    # 메모장 저장 방식에 따라 인코딩이 달라질 수 있어 차례로 시도
    for enc in ("utf-8-sig", "cp949", "utf-16"):
        try:
            cfg = configparser.ConfigParser()
            cfg.read(path, encoding=enc)
            if cfg.has_section("설정"):
                break
        except Exception:
            continue
    if not cfg.has_section("설정"):
        sys.exit("config.ini 를 읽지 못했습니다. 첫 줄이 [설정] 인지 확인해 주세요.")
    c = cfg["설정"]
    home = os.path.expanduser("~")
    folder = c.get("패킹리스트폴더", "").strip() or os.path.join(home, "Documents", "카카오톡 받은 파일")
    return {
        "com": c.get("회사코드", "").strip(),
        "id": c.get("아이디", "").strip(),
        "pw": c.get("비밀번호", "").strip(),
        "grp": c.get("그룹코드", "").strip(),
        "sto": c.get("매장코드", "").strip(),
        "path": path,
        "days": c.getint("조회기간일수", 14),
        "wait": c.getint("로그인대기초", 300),
        "pk_days": c.getint("패킹리스트최근일수", 7),
        "folder": os.path.expandvars(folder),
        "out": os.path.expandvars(c.get("결과폴더", "").strip() or desktop_dir()),
    }


# ───────────────────────── 비밀번호 (Windows 자격 증명 관리자에 암호화 보관) ─────────────────────────
KEY_SERVICE = "마르디_입점검수_good-md"


def _blank_config_password(path):
    """config.ini 에 적힌 비밀번호를 지운다 (보관함으로 옮긴 뒤)"""
    raw = open(path, "rb").read()
    for enc in ("utf-8-sig", "cp949", "utf-16"):
        try:
            text = raw.decode(enc)
            break
        except Exception:
            continue
    else:
        return False
    new = re.sub(r"(?m)^(\s*비밀번호\s*=).*$", r"\1", text)
    if new != text:
        with open(path, "w", encoding=enc, newline="") as f:
            f.write(new)
    return True


def get_password(cfg, reset=False):
    import getpass
    import keyring

    user = f"{cfg['com']}:{cfg['id']}"
    if cfg["pw"]:  # 예전 방식(config.ini 에 직접 적음) → 보관함으로 옮기고 config.ini 에서는 지움
        keyring.set_password(KEY_SERVICE, user, cfg["pw"])
        if _blank_config_password(cfg["path"]):
            print("  ※ config.ini 의 비밀번호를 Windows 보관함(암호화)으로 옮기고 파일에서는 지웠습니다.")
        return cfg["pw"]
    pw = None if reset else keyring.get_password(KEY_SERVICE, user)
    if pw:
        return pw
    print()
    print("  good-md 비밀번호를 입력해 주세요. (처음 한 번만 / 비밀번호 바꿨을 때)")
    print("  ※ 입력해도 화면에 글자가 안 보이는 게 정상입니다. 다 치고 Enter.")
    for _ in range(3):
        a = getpass.getpass("  비밀번호: ")
        b = getpass.getpass("  한 번 더: ")
        if a and a == b:
            keyring.set_password(KEY_SERVICE, user, a)
            print("  저장 완료 (이 Windows 계정에서만 꺼낼 수 있게 암호화 보관됩니다)\n")
            return a
        print("  두 번 입력한 비밀번호가 다르거나 비어 있습니다. 다시 입력해 주세요.")
    sys.exit("비밀번호를 저장하지 못했습니다.")


def forget_password(cfg):
    import keyring
    try:
        keyring.delete_password(KEY_SERVICE, f"{cfg['com']}:{cfg['id']}")
        print("저장된 비밀번호를 삭제했습니다.")
    except Exception:
        print("저장된 비밀번호가 없습니다.")


# ───────────────────────── 사이트 조회 ─────────────────────────
def get_token(cfg):
    """브라우저(Edge)를 띄워 로그인하고, 사이트가 쓰는 인증 토큰을 가져온다."""
    from playwright.sync_api import sync_playwright

    token = {}
    p = sync_playwright().start()
    # 전용 프로필 폴더를 써서 사이트가 기억하는 정보(회사코드, 기기 인증 등)를 유지
    profile = os.path.join(HERE, "browser_profile")
    browser = None
    for ch in ("msedge", "chrome", None):
        try:
            browser = p.chromium.launch_persistent_context(profile, channel=ch, headless=False,
                                                           viewport={"width": 1280, "height": 860})
            break
        except Exception:
            continue
    if browser is None:
        p.stop()
        sys.exit("Edge/Chrome 브라우저를 열지 못했습니다.")
    page = browser.pages[0] if browser.pages else browser.new_page()

    def on_request(req):
        auth = req.headers.get("authorization", "")
        if auth.lower().startswith("bearer ") and len(auth) > 25:
            token["v"] = auth

    def on_dialog(d):  # 사이트가 띄우는 확인창(중복 로그인 등)은 내용을 보여주고 [확인]
        print(f"  [사이트 알림] {d.message}")
        try:
            d.accept()
        except Exception:
            pass

    page.on("request", on_request)
    page.on("dialog", on_dialog)
    page.goto(LOGIN_PAGE)

    print(f"  설정 확인: 회사코드 {len(cfg['com'])}자 / 아이디 {len(cfg['id'])}자 / 비밀번호 {'있음' if cfg['pw'] else '없음'}")
    if not cfg["com"]:
        print("  ※ config.ini 에 회사코드가 비어 있습니다. (로그인 화면 첫 번째 칸 값)")
    if cfg["id"] and cfg["pw"]:
        try:
            pre = "#mainframe_VFrameSet_LoginFrame_form_div_login_"
            # 입력칸은 사이트 특성상 숨김 상태일 때가 있어서 로그인 버튼이 보이는 걸로 준비 확인
            page.locator(pre + "btn_login").wait_for(state="visible", timeout=30000)
            page.wait_for_timeout(1500)  # 화면 준비 대기

            def put(sel, value):
                box = page.locator(pre + sel + "_input")
                page.locator(pre + sel).click()  # 칸(틀)을 눌러 입력칸 활성화
                box.press("Control+a")
                box.press("Backspace")
                box.press_sequentially(value, delay=40)  # 실제 키보드처럼 한 글자씩 입력
                page.keyboard.press("Tab")

            if cfg["com"]:
                put("com_cd", cfg["com"])
            put("user_id", cfg["id"])
            put("passwd", cfg["pw"])
            got = [len(page.locator(pre + s + "_input").input_value()) for s in ("com_cd", "user_id", "passwd")]
            print(f"  입력 확인: 회사코드 {got[0]}자 / 아이디 {got[1]}자 / 비밀번호 {'OK' if got[2] == len(cfg['pw']) else '입력 안 됨'}")
            page.locator(pre + "btn_login").click()
            print("  자동 로그인 버튼 누름...")
        except Exception as e:
            print("  자동 로그인 입력 실패:", str(e).splitlines()[0])

    print("  (자동 로그인이 안 되면 열린 브라우저 창에서 직접 로그인해 주세요. 최대 5분 대기)")
    shot = os.path.join(HERE, "로그인_진단화면.png")  # 로그인 실패 때만 남음 (프로그램 폴더)
    t0, last_shot = time.time(), 0
    while "v" not in token and time.time() - t0 < cfg["wait"]:
        page.wait_for_timeout(1000)
        try:  # 비밀번호 변경 안내 팝업 닫기
            later = page.get_by_text("나중에 변경하기")
            if later.count() and later.first.is_visible():
                later.first.click()
        except Exception:
            pass
        if time.time() - last_shot > 15:  # 로그인이 안 되면 15초마다 화면을 저장 (원인 확인용)
            last_shot = time.time()
            try:
                page.screenshot(path=shot)
            except Exception:
                pass
    if "v" not in token:
        try:
            page.screenshot(path=shot)
        except Exception:
            pass
        browser.close(); p.stop()
        sys.exit("로그인을 확인하지 못했습니다.\n"
                 f"  로그인 화면을 저장했습니다: {shot}\n"
                 "  - 비밀번호를 바꿨다면 '3_비밀번호_다시입력.bat' 을 실행해 주세요.\n"
                 "  - 그래도 안 되면 이 그림 파일과 검은 창 화면을 담당자에게 보내 주세요.")
    if os.path.exists(shot):
        try:
            os.remove(shot)
        except Exception:
            pass
    return token["v"], page, browser, p


def build_body(cfg, d_from, d_to):
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<Root xmlns="http://www.nexacroplatform.com/platform/dataset"><Parameters></Parameters>
<Dataset id="DS_COND"><ColumnInfo>
<Column id="from_date" type="STRING" size="256"/><Column id="to_date" type="STRING" size="256"/>
<Column id="grp_cd" type="STRING" size="256"/><Column id="sto_cd" type="STRING" size="256"/>
<Column id="conf_gbn" type="STRING" size="256"/></ColumnInfo>
<Rows><Row><Col id="from_date">{d_from:%Y%m%d}</Col><Col id="to_date">{d_to:%Y%m%d}</Col>
<Col id="grp_cd">{cfg['grp']}</Col><Col id="sto_cd">{cfg['sto']}</Col><Col id="conf_gbn"></Col></Row></Rows></Dataset>
<Dataset id="DS_GDS_COND"><ColumnInfo><Column id="style_cd" type="STRING" size="256"/></ColumnInfo><Rows><Row></Row></Rows></Dataset>
</Root>"""


def parse_xml(text):
    root = ET.fromstring(text)
    err = root.find(f"{NS}Parameters/{NS}Parameter[@id='ErrorCode']")
    if err is not None and err.text not in ("0", None):
        msg = root.find(f"{NS}Parameters/{NS}Parameter[@id='ErrorMsg']")
        raise RuntimeError(f"사이트 오류 {err.text}: {msg.text if msg is not None else ''}")
    rows = []
    for r in root.iter(f"{NS}Row"):
        rows.append({c.get("id"): (c.text or "") for c in r})
    return rows


def fetch_site(cfg, d_from, d_to):
    token, page, browser, p = get_token(cfg)
    print("  로그인 확인. 출고 내역 조회 중...")
    resp = page.request.post(
        API_URL,
        data=build_body(cfg, d_from, d_to).encode("utf-8"),
        headers={"Content-Type": "text/xml", "Authorization": token},
    )
    rows = parse_xml(resp.text())
    browser.close(); p.stop()

    df = pd.DataFrame(rows)
    if df.empty:
        return df
    df = df.rename(columns={
        "chulDate": "출고일자", "chulNo": "출고번호", "baseNm": "창고", "styleCd": "스타일",
        "gdsNm": "상품명", "colorCd": "칼라", "szCd": "SZ", "gdsCd1": "바코드",
        "chulCnt": "출고", "chulConfCnt": "입점", "confDate": "입점일자", "confGbn": "확정",
        "chulMemo": "메모", "stoNm": "매장",
    })
    df["출고"] = pd.to_numeric(df["출고"], errors="coerce").fillna(0).astype(int)
    df["입점"] = pd.to_numeric(df["입점"], errors="coerce").fillna(0).astype(int)
    df["확정"] = df["확정"].map({"1": "확정", "0": "미확정"}).fillna(df["확정"])
    for col in ("출고일자", "입점일자"):
        df[col] = df[col].str.replace(r"^(\d{4})(\d{2})(\d{2})$", r"\1-\2-\3", regex=True)
    keep = ["매장", "출고일자", "출고번호", "창고", "확정", "입점일자", "스타일", "상품명", "칼라", "SZ", "바코드", "출고", "입점", "메모"]
    return df[[k for k in keep if k in df.columns]]


def load_site_file(path):
    """사이트에서 직접 받은 '매장입점_*.xlsx' 로 대체할 때"""
    raw = pd.read_excel(path, header=None)
    hdr = raw.index[raw.iloc[:, 0].astype(str).str.strip() == "No"][0]
    cols = [str(x).strip() for x in raw.iloc[hdr]]
    df = raw.iloc[hdr + 1:].copy()
    df.columns = cols
    df = df[pd.to_numeric(df["No"], errors="coerce").notna()]
    df = df.rename(columns={"출고수량": "출고", "스타일명": "상품명", "구분": "확정", "출고메모": "메모"})
    for col in ("출고", "입점"):
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0).astype(int)
    for col in ("출고일자", "입점일자"):
        df[col] = pd.to_datetime(df[col], errors="coerce").dt.strftime("%Y-%m-%d").fillna("")
    df["출고번호"] = df["출고번호"].astype(str).str.replace(r"\.0$", "", regex=True)
    keep = ["출고일자", "출고번호", "창고", "확정", "입점일자", "스타일", "상품명", "칼라", "SZ", "바코드", "출고", "입점", "메모"]
    return df[[k for k in keep if k in df.columns]]


# ───────────────────────── 패킹리스트 ─────────────────────────
def norm_barcode(s):
    s = s.astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
    return s.where(s.str.fullmatch(r"\d{8,14}"), None)


def read_packing(path):
    """패킹리스트 엑셀 → 바코드/상품명/색상/사이즈/수량. 형식이 아니면 None"""
    try:
        sheets = pd.read_excel(path, header=None, sheet_name=None)
    except Exception:
        return None
    parts = []
    for raw in sheets.values():
        hit = raw.apply(lambda r: r.astype(str).str.strip().eq("바코드").any(), axis=1)
        if not hit.any():
            continue
        h = hit[hit].index[0]
        names = [str(x).strip() for x in raw.loc[h]]
        def col(*keys):
            for i, n in enumerate(names):
                if any(k in n for k in keys):
                    return i
            return None
        ib, iq = col("바코드"), col("수량")
        if ib is None or iq is None:
            continue
        df = pd.DataFrame({
            "바코드": norm_barcode(raw.iloc[h + 1:, ib]),
            "수량": pd.to_numeric(raw.iloc[h + 1:, iq], errors="coerce"),
        })
        for label, keys in (("상품명", ("상품명", "품명")), ("색상", ("색상", "칼라", "컬러")),
                            ("사이즈", ("사이즈", "SZ")), ("박스", ("박스",))):
            i = col(*keys)
            df[label] = raw.iloc[h + 1:, i].astype(str).str.strip() if i is not None else ""
        parts.append(df[df["바코드"].notna() & df["수량"].notna()])
    if not parts:
        return None
    return pd.concat(parts)


def file_date_hint(name):
    """파일명에서 날짜 추출: '20261112' / '11월12일' / '11.12' """
    name = unicodedata.normalize("NFKC", name)
    m = re.search(r"(20\d{2})(\d{2})(\d{2})", name)
    if m:
        return int(m[2]), int(m[3])
    m = re.search(r"(\d{1,2})\s*월\s*(\d{1,2})\s*일", name)
    if m:
        return int(m[1]), int(m[2])
    return None


def find_packing_files(cfg, extra):
    files = list(extra)
    if not files:
        limit = time.time() - cfg["pk_days"] * 86400
        for f in glob.glob(os.path.join(cfg["folder"], "*.xls*")):
            base = os.path.basename(f)
            if base.startswith(("~$", "매장입점", "입점검수결과")):
                continue
            if os.path.getmtime(f) >= limit:
                files.append(f)
    out = []
    for f in sorted(files, key=os.path.getmtime):
        pk = read_packing(f)
        if pk is not None and len(pk):
            out.append((f, pk))
    return out


# ───────────────────────── 매칭 & 비교 ─────────────────────────
def match(site, packs):
    """출고번호 하나하나를 가장 잘 맞는 패킹리스트에 배정"""
    groups = {no: g for no, g in site.groupby("출고번호")}
    assign = {i: [] for i in range(len(packs))}
    hints = [file_date_hint(os.path.basename(path)) for path, _ in packs]
    for no, g in groups.items():
        g_qty = g.groupby("바코드")["출고"].sum()
        # 전각 문자(＊１２／８　) → 반각(*12/8 ) 으로 바꿔서 비교 (한글 입력기 전각 모드로 쓴 메모 대응)
        memo = unicodedata.normalize("NFKC", " ".join(g["메모"].astype(str).unique()))

        def date_ok(h):
            return bool(re.search(rf"(?<!\d)0?{h[0]}\s*/\s*0?{h[1]}(?!\d)", memo))

        # 1순위: 파일명 날짜 = 출고메모 날짜 인 패킹리스트만 후보 (같은 날짜 여러 개면 바코드로 구분)
        cands = [i for i, h in enumerate(hints) if h and date_ok(h)]
        need = 0.3
        if not cands:  # 날짜가 맞는 파일이 없으면 날짜 없는 파일만 바코드로 판단
            cands = [i for i, h in enumerate(hints) if not h]
            need = 0.6
        best, best_cov = None, 0
        for i in cands:
            pk_bc = set(packs[i][1]["바코드"])
            cov = g_qty[g_qty.index.isin(pk_bc)].sum() / max(g_qty.sum(), 1)
            if cov > best_cov:
                best, best_cov = i, cov
        if best is not None and best_cov >= need:
            assign[best].append(no)
    return assign


def compare(site, pk, nos):
    s = site[site["출고번호"].isin(nos)]
    a = pk.groupby("바코드").agg(패킹수량=("수량", "sum"), 패킹상품명=("상품명", "first"),
                                색상=("색상", "first"), 사이즈=("사이즈", "first"), 박스=("박스", lambda x: ",".join(sorted(set(map(str, x))))))
    b = s.groupby("바코드").agg(출고수량=("출고", "sum"), 상품명=("상품명", "first"), 칼라=("칼라", "first"), SZ=("SZ", "first"))
    m = a.join(b, how="outer")
    m["패킹수량"] = m["패킹수량"].fillna(0).astype(int)
    m["출고수량"] = m["출고수량"].fillna(0).astype(int)
    m["상품명"] = m["상품명"].fillna(m["패킹상품명"])
    m["차이(패킹-출고)"] = m["패킹수량"] - m["출고수량"]

    def status(r):
        if r["출고수량"] == 0:
            return "패킹에만 있음"
        if r["패킹수량"] == 0:
            return "출고요청에만 있음"
        return "일치" if r["차이(패킹-출고)"] == 0 else "수량 다름"

    m["결과"] = m.apply(status, axis=1)
    m = m.reset_index()
    m["정렬"] = (m["결과"] == "일치").astype(int)
    m = m.sort_values(["정렬", "상품명"]).drop(columns=["정렬", "패킹상품명"])
    return m[["결과", "바코드", "상품명", "칼라", "색상", "SZ", "사이즈", "박스", "패킹수량", "출고수량", "차이(패킹-출고)"]]


# ───────────────────────── 결과 저장 ─────────────────────────
def save(site, packs, assign, out_dir, d_from, d_to):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    os.makedirs(out_dir, exist_ok=True)
    path = os.path.join(out_dir, f"입점검수결과_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
    summary, details, used = [], [], set()

    for i, (f, pk) in enumerate(packs):
        nos = assign[i]
        used.update(nos)
        name = os.path.basename(f)
        if not nos:
            summary.append({"패킹리스트": name, "출고번호": "(못 찾음)", "출고메모": "", "확정": "",
                            "패킹합계": int(pk["수량"].sum()), "출고합계": 0, "차이": int(pk["수량"].sum()),
                            "안 맞는 품목수": "", "판정": "× 출고건 못 찾음"})
            continue
        m = compare(site, pk, nos)
        g = site[site["출고번호"].isin(nos)]
        bad = int((m["결과"] != "일치").sum())
        summary.append({
            "패킹리스트": name, "출고번호": ", ".join(map(str, nos)),
            "출고메모": " / ".join(g["메모"].astype(str).unique()),
            "확정": "/".join(g["확정"].astype(str).unique()),
            "패킹합계": int(m["패킹수량"].sum()), "출고합계": int(m["출고수량"].sum()),
            "차이": int(m["패킹수량"].sum() - m["출고수량"].sum()),
            "안 맞는 품목수": bad, "판정": "○ 일치" if bad == 0 else "× 불일치",
        })
        details.append((name, m))

    rest = site[~site["출고번호"].isin(used)]
    if len(rest):
        r = rest.groupby(["출고번호", "출고일자", "창고", "확정", "메모"], as_index=False)["출고"].sum()
        for _, x in r.iterrows():
            summary.append({"패킹리스트": "(패킹리스트 없음)", "출고번호": x["출고번호"], "출고메모": x["메모"],
                            "확정": x["확정"], "패킹합계": "", "출고합계": int(x["출고"]), "차이": "",
                            "안 맞는 품목수": "", "판정": f"참고: {x['출고일자']} 출고"})

    red = PatternFill("solid", fgColor="FFC7CE")
    green = PatternFill("solid", fgColor="C6EFCE")
    head = PatternFill("solid", fgColor="DDEBF7")

    def style(ws, judge_col=None):
        for c in ws[1]:
            c.font = Font(bold=True); c.fill = head; c.alignment = Alignment(horizontal="center")
        for idx, col in enumerate(ws.columns, 1):
            width = max(len(str(c.value or "")) for c in col)
            ws.column_dimensions[get_column_letter(idx)].width = min(max(8, width * 1.3 + 2), 60)
        ws.freeze_panes = "A2"
        if judge_col:
            for row in ws.iter_rows(min_row=2):
                v = str(row[judge_col - 1].value or "")
                fill = green if ("일치" == v or "○" in v) else red if (v and "참고" not in v) else None
                if fill:
                    for c in row:
                        c.fill = fill

    with pd.ExcelWriter(path, engine="openpyxl") as w:
        sm = pd.DataFrame(summary)
        sm.to_excel(w, sheet_name="요약", index=False, startrow=0)
        ws = w.sheets["요약"]
        style(ws, judge_col=list(sm.columns).index("판정") + 1)
        ws.cell(row=len(sm) + 3, column=1, value=f"출고일자 조회기간: {d_from} ~ {d_to}")

        names = set()
        for name, m in details:
            sn = re.sub(r"[\[\]\*\?/\\:]", "", re.sub(r"^TalkFile_|\.xls.*$", "", name))[:28] or "시트"
            while sn in names:
                sn = sn[:26] + str(len(names))
            names.add(sn)
            m.to_excel(w, sheet_name=sn, index=False)
            style(w.sheets[sn], judge_col=1)

        site.to_excel(w, sheet_name="출고원본(사이트)", index=False)
        style(w.sheets["출고원본(사이트)"])
    return path, summary


# ───────────────────────── main ─────────────────────────
def main():
    try:
        sys.stdout.reconfigure(errors="replace")
    except Exception:
        pass
    ap = argparse.ArgumentParser()
    ap.add_argument("--site-file", help="사이트에서 직접 받은 매장입점 엑셀 (로그인 생략)")
    ap.add_argument("--days", type=int, help="출고일자 조회기간(일)")
    ap.add_argument("--no-open", action="store_true", help="결과 엑셀 자동으로 열지 않기")
    ap.add_argument("--reset-password", action="store_true", help="저장된 비밀번호를 새로 입력")
    ap.add_argument("--forget-password", action="store_true", help="저장된 비밀번호 삭제")
    ap.add_argument("packing", nargs="*", help="패킹리스트 파일 (생략하면 설정 폴더에서 자동으로 찾음)")
    args = ap.parse_args()
    cfg = load_config()

    if args.forget_password:
        forget_password(cfg)
        return
    if not args.site_file:
        missing = [k for k, v in (("회사코드", cfg["com"]), ("아이디", cfg["id"]),
                                  ("그룹코드", cfg["grp"]), ("매장코드", cfg["sto"])) if not v]
        if missing:
            sys.exit(f"config.ini 에 {', '.join(missing)} 이(가) 비어 있습니다. 설명서 3~4단계를 보고 적어 주세요.")
        cfg["pw"] = get_password(cfg, reset=args.reset_password)
        if args.reset_password:
            print("비밀번호를 새로 저장했습니다. 이제 '2_입점검수_실행.bat' 으로 실행하세요.")
            return

    d_to = date.today()
    d_from = d_to - timedelta(days=args.days or cfg["days"])

    print("[1/3] 패킹리스트 찾는 중...")
    packs = find_packing_files(cfg, args.packing)
    if not packs:
        sys.exit(f"패킹리스트를 못 찾았습니다. 폴더 확인: {cfg['folder']}")
    for f, pk in packs:
        print(f"   - {os.path.basename(f)}  ({len(pk)}행, {int(pk['수량'].sum())}개)")

    print("[2/3] 출고요청 내역 가져오는 중...")
    if args.site_file:
        site = load_site_file(args.site_file)
        d_from, d_to = site["출고일자"].min(), site["출고일자"].max()
    else:
        site = fetch_site(cfg, d_from, d_to)
    if site.empty:
        sys.exit(f"조회된 출고 내역이 없습니다. config.ini 의 매장코드({cfg['sto']}) / 그룹코드({cfg['grp']})가 맞는지 확인해 주세요.")
    if "매장" in site.columns:
        print(f"   - 매장: {', '.join(sorted(site['매장'].dropna().astype(str).unique()))}  (매장코드 {cfg['sto']})")
    # 비어 있는 칸(예: 메모 없는 출고건)을 빈 글자로 채워 비교 중 오류 방지
    for col in site.columns:
        if col not in ("출고", "입점"):
            site[col] = site[col].fillna("").astype(str).replace("nan", "")
    site["바코드"] = norm_barcode(site["바코드"])
    print(f"   - {len(site)}행, 출고번호 {site['출고번호'].nunique()}건")

    print("[3/3] 비교 중...")
    assign = match(site, packs)
    path, summary = save(site, packs, assign, cfg["out"], d_from, d_to)

    print("\n================ 결과 ================")
    for s in summary:
        if s["패킹리스트"] == "(패킹리스트 없음)":
            continue
        print(f" {s['판정']}  {s['패킹리스트']}  (패킹 {s['패킹합계']} / 출고 {s['출고합계']}, 출고번호 {s['출고번호']})")
    print(f"\n결과 파일: {path}")
    if not args.no_open:
        os.startfile(path)


if __name__ == "__main__":
    main()
