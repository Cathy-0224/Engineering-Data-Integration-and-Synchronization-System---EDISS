"""ECRI 公告信 → 取 FW zip → FTP 解出 .fnl → 更新 Excel"""
import os, re, shutil, socket, subprocess, time, zipfile, posixpath, sys
from copy import copy
from datetime import datetime, timedelta
from ftplib import FTP
from io import StringIO

import pandas as pd
import pythoncom
import win32com.client
from bs4 import BeautifulSoup
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from selenium import webdriver
from selenium.common.exceptions import TimeoutException, WebDriverException
from selenium.webdriver.common.by import By
from selenium.webdriver.edge.options import Options
from selenium.webdriver.support.ui import WebDriverWait

from collections import defaultdict
from pathlib import Path
import paramiko

# ===================== 設定 =====================
OUTPUT_FILE = r"C:\Users\11508291\Desktop\mailUpdata\table.xlsx"
MAILBOX_NAME = "Cathy_KS__Liang@wistron.com"
SBGR_FOLDER_NAME = "SBGR"
MAIL_LOOKBACK_DAYS = 100

EDGE_EXE = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
EDGE_PROFILE_DIR = r"C:\EdgeProfile\ECRI"
EDGE_PORT = 9222
ECRI_HOME_URL = "https://ecri.wistron.com/"
EDGE_START_WAIT = 30      # 等 Edge 啟動（秒）
ECRI_WAIT = 20            # 等頁面就緒（秒）
ECRI_EXTRA_WAIT = 3       # 頁面載入後緩衝（秒）
LOGIN_WAIT = 600          # 等人工登入（秒）

SHEET_NAME = None         # None = 使用作用中工作表
HEADER_ROW = 1
PENDING = "待補"
FTP_HOST = "SBGEC.wistron.com"
FTP_ACCOUNTS = {}         # 例外型號，如 {"K24V4": ("user", "pwd")}

ECRI_URL_RE = re.compile(r"https://ecri\.wistron\.com/[^\s<>\"']+", re.I)
ZIP_XPATH = "//*[contains(translate(normalize-space(text()),'ZIP','zip'),'.zip')]"
HEADER_XPATH = "//*[normalize-space(text())='FW Type']"
LOGIN_URL_WORDS = ("login.microsoftonline.com", "/login", "signin", "sign-in",
                   "logout", "sessionexpired", "session-expired")
LOGIN_TEXT_WORDS = ("SESSION EXPIRED", "SESSION TIMEOUT", "LOGIN EXPIRED", "PLEASE LOGIN",
                    "PLEASE SIGN IN", "UNAUTHORIZED", "ACCESS DENIED", "重新登入",
                    "請重新登入", "登入逾時", "登入已逾時", "連線逾時", "工作階段已過期", "尚未登入")
READY_WORDS = ("DATA MANAGEMENT", "EC MAINTAIN", "EC VIEW", "REPAIR MANAGEMENT",
               "MAC MANAGEMENT", "FW / BIOS", "FW TYPE", "LATEST VER.")

WORK_DIR = Path(os.path.dirname(OUTPUT_FILE))
DOWNLOAD_DIR = WORK_DIR / "download"
LOG_DIR = WORK_DIR / "log"

TE_HOST = "10.42.80.218"
TE_PORT = 22
TE_USER = os.environ.get("TE_USER", "")
TE_PASS = os.environ.get("TE_PASS", "")
TE_TARGET_DIR_NAME = "TEST"

UPLOAD_EXTS = {
    "FRU": {".spec", ".txt", ".fnl"},                               # spec / _parsed_fru.txt / _signed.fnl
    "RM":  {".fnl", ".elf", ".hex", ".spec", ".map", ".html"},      # 根目錄 + Docs 內檔案
}

UPLOAD_TO_TE = True        # True = 連線 TE Server 上傳，False = 只下載解壓縮到本機

# ===================== 文字處理 =====================
def norm(v):
    """None / NaN → ""；其餘壓縮空白"""
    return "" if v is None or pd.isna(v) else " ".join(str(v).split())


def find_ecri_url(html):
    """先找 <a href>，找不到再搜整份純文字"""
    soup = BeautifulSoup(html, "html.parser")
    for a in soup.find_all("a", href=True):
        m = ECRI_URL_RE.search(a["href"])
        if m:
            return m.group(0)
    m = ECRI_URL_RE.search(soup.get_text(" "))
    return m.group(0) if m else ""


def zip_name(text, kind):
    """RM：任何 .zip；FRU：僅限數字開頭（排除 SE - / MICRON - 等）"""
    text = norm(text)
    if re.match(r"^\d", text):
        text = re.sub(r"-\s+(?=\w)", "-", text)
    elif kind == "FRU":
        return ""
    m = re.match(r"^(.*?\.zip)(?:\s|$)", text, re.I)
    return m.group(1) if m else ""


def add_fw(items, fw_type, raw):
    """符合條件就加入 items，格式 (kind, zip檔名)"""
    kind = {"RM": "RM", "RMFW": "RM", "FRU": "FRU"}.get(norm(fw_type).upper())
    name = kind and zip_name(raw, kind)
    if name and (kind, name) not in items:
        items.append((kind, name))
        print(f"保留 FW：{kind} = {name}")


def pick_zip(items, kind):
    names = [n for k, n in items if k == kind]
    if len(names) > 1:
        print(f"警告：同一封 EC 有多個 {kind} zip：{names}，只取第一個")
    return names[0] if names else ""


def srbg_rework_is_yes(html):
    for table in BeautifulSoup(html, "html.parser").find_all("table"):
        rows = table.find_all("tr")
        if len(rows) < 2:
            continue
        heads = [norm(c.get_text(" ")).upper() for c in rows[0].find_all(["th", "td"])]
        if "SRBG REWORK" in heads:
            i = heads.index("SRBG REWORK")
            for r in rows[1:]:
                cells = r.find_all(["th", "td"])
                if len(cells) > i and norm(cells[i].get_text(" ")).upper() == "YES":
                    return True
            return False
    return False


# ===================== Edge / Selenium =====================
def port_open():
    try:
        with socket.create_connection(("127.0.0.1", EDGE_PORT), timeout=1):
            return True
    except OSError:
        return False


def get_driver():
    """附加到專用 Edge（尚未啟動就先啟動）。Edge 獨立執行，程式結束不會被關閉"""
    if not port_open():
        if not os.path.exists(EDGE_EXE):
            print(f"找不到 Edge：{EDGE_EXE}")
            return None
        os.makedirs(EDGE_PROFILE_DIR, exist_ok=True)
        subprocess.Popen(
            [EDGE_EXE, f"--remote-debugging-port={EDGE_PORT}",
             f"--user-data-dir={EDGE_PROFILE_DIR}", "--no-first-run",
             "--no-default-browser-check", "--start-maximized", ECRI_HOME_URL],
            stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            creationflags=subprocess.CREATE_NEW_PROCESS_GROUP)
        for _ in range(EDGE_START_WAIT * 2):
            if port_open():
                break
            time.sleep(0.5)
        else:
            print("Edge debugger 啟動逾時")
            return None
    try:
        opt = Options()
        opt.add_experimental_option("debuggerAddress", f"127.0.0.1:{EDGE_PORT}")
        driver = webdriver.Edge(options=opt)
        driver.set_page_load_timeout(20)
        return driver
    except WebDriverException as exc:
        print(f"無法附加 Edge：{exc}")
        return None


def alive(driver):
    try:
        driver.window_handles, driver.current_url
        return True
    except Exception:
        return False


def page_text(driver):
    try:
        return norm(driver.find_element(By.TAG_NAME, "body").text).upper()
    except WebDriverException:
        return ""


def need_login(driver):
    """目前是否為登入 / 登出 / 逾時頁"""
    url = driver.current_url.lower()
    if any(k in url for k in LOGIN_URL_WORDS):
        return True
    if any(k in page_text(driver) for k in LOGIN_TEXT_WORDS):
        return True
    return any(e.is_displayed() for e in driver.find_elements(By.CSS_SELECTOR, "input[type='password']"))


def ecri_ready(driver):
    return not need_login(driver) and any(k in page_text(driver) for k in READY_WORDS)


def wait_for_login(driver, url):
    """等使用者在 Edge 完成登入。等待期間不刷新頁面，避免干擾 MFA"""
    print(f"\n{'=' * 60}\n請在 ECRI 專用 Edge 完成登入（最長 {LOGIN_WAIT // 60} 分鐘）\n{'=' * 60}")
    reopened = False
    end = time.time() + LOGIN_WAIT
    while time.time() < end:
        try:
            cur = driver.current_url.lower()
            if "login.microsoftonline.com" in cur:
                # 登出完成頁不會自動回 ECRI，只重開首頁一次
                if "logout" in cur and not reopened:
                    reopened = True
                    time.sleep(3)
                    try:
                        driver.get(ECRI_HOME_URL)
                    except TimeoutException:
                        pass
            elif ecri_ready(driver):
                try:
                    driver.get(url)
                except TimeoutException:
                    pass
                time.sleep(ECRI_EXTRA_WAIT)
                if ecri_ready(driver):
                    print("登入成功")
                    return True
        except WebDriverException as exc:
            print(f"等待登入時 Session 失效：{exc}")
            return False
        time.sleep(2)
    print("等待登入逾時")
    return False


def ensure_login(driver, url):
    try:
        WebDriverWait(driver, ECRI_WAIT).until(lambda d: ecri_ready(d) or need_login(d))
    except TimeoutException:
        pass
    return ecri_ready(driver) or wait_for_login(driver, url)


def extract_fw_items(driver):
    """方法 1：解析 FW Type / Latest Ver. 表格；方法 2：備援，用 .zip 元素找所屬列"""
    items = []
    for table in driver.find_elements(By.TAG_NAME, "table"):
        try:
            rows = [[norm(c.text) for c in r.find_elements(By.XPATH, "./th|./td")]
                    for r in table.find_elements(By.XPATH, ".//tr")]
        except WebDriverException:
            continue
        for i, row in enumerate(rows):
            up = [x.upper() for x in row]
            latest = next((j for j, x in enumerate(up)
                           if x.rstrip(".") in ("LATEST VER", "LASTEST VER")), None)
            if "FW TYPE" in up and latest is not None:
                t = up.index("FW TYPE")
                for r in rows[i + 1:]:
                    if len(r) > max(t, latest):
                        add_fw(items, r[t], r[latest])
                break
    if items:
        return items

    print("表格解析無結果，改用 ZIP 元素搜尋")
    for el in driver.find_elements(By.XPATH, ZIP_XPATH):
        try:
            raw = norm(el.text)
            if raw.lower().count(".zip") != 1:
                continue
            for anc in reversed(el.find_elements(By.XPATH, "./ancestor::*[position() <= 6]")):
                text = norm(anc.text).upper()
                if text.lower().count(".zip") != 1:
                    break
                m = re.search(r"(^|\s)(FRU|RMFW|RM)(\s|$)", text)
                if m:
                    add_fw(items, m.group(2), raw)
                    break
        except WebDriverException:
            continue
    return items


_ecri_tab = None


def fetch_fw_items(driver, url):
    """回傳 FW 清單；None 表示 ECRI 無法使用（需停止後續處理）"""
    global _ecri_tab
    try:
        if _ecri_tab not in driver.window_handles:
            driver.switch_to.new_window("tab")
            _ecri_tab = driver.current_window_handle
        else:
            driver.switch_to.window(_ecri_tab)

        print(f"開啟 ECRI：{url}")
        try:
            driver.get(url)
        except TimeoutException:
            print("載入逾時，仍繼續檢查")
        time.sleep(ECRI_EXTRA_WAIT)

        if not ensure_login(driver, url):
            return None

        for _ in range(30):                      # 往下捲動直到出現 FW Type 表頭
            heads = driver.find_elements(By.XPATH, HEADER_XPATH)
            if heads:
                driver.execute_script("arguments[0].scrollIntoView({block:'center'});", heads[0])
                break
            driver.execute_script("window.scrollBy(0, 600);")
            time.sleep(0.7)

        end = time.time() + 30                   # 等 .zip 資料列載入
        while time.time() < end:
            if any(e.is_displayed() for e in driver.find_elements(By.XPATH, ZIP_XPATH)):
                break
            time.sleep(1)

        return extract_fw_items(driver)
    except WebDriverException as exc:
        print(f"ECRI WebDriver 錯誤：{exc}")
        return None


# ===================== log檔 =====================
class Tee:
    """print 同時寫到畫面與 log 檔，每行加時間戳"""
    def __init__(self, path):
        self.console = sys.__stdout__
        self.f = open(path, "a", encoding="utf-8")
        self.newline = True

    def write(self, s):
        try:
            self.console.write(s)
        except UnicodeEncodeError:
            self.console.write(s.encode("ascii", "replace").decode("ascii"))

        for part in s.splitlines(True):
            if self.newline and part.strip():
                self.f.write(datetime.now().strftime("[%H:%M:%S] "))
            self.f.write(part)
            self.newline = part.endswith("\n")
        self.f.flush()

    def flush(self):
        try:
            self.console.flush()
        except Exception:
            pass
        self.f.flush()


def setup_log():
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    path = LOG_DIR / f"run_{datetime.now():%Y%m%d_%H%M%S}.log"
    sys.stdout = Tee(path)
    print(f"Log 檔：{path}")


# ===================== FTP 下載 / 解壓縮 =====================
_ftp_pool = {}                     # prefix -> FTP 連線
FW_DONE = {}                       # (prefix, kind, zip) -> (fnl名稱, 檔案清單)
UPLOADS = {}                       # (kind, zip) -> 要上傳的本機檔案清單
UPLOAD_PNS = defaultdict(set)      # (kind, zip) -> 用這包的 PN，log 比對用


def download_zip(prefix, kind, zip_file, zip_path):
    """從 FTP 下載完整 zip 存到本機，成功回傳 True"""
    try:
        ftp = get_ftp(prefix)
        if ftp is None:
            return False
        ftp.cwd(f"/OAM/{kind}")
        names = [n.replace("\\", "/").split("/")[-1] for n in ftp.nlst()]
        match = next((n for n in names if n.lower() == zip_file.lower()), None)
        if not match:
            print(f"FTP 找不到：/OAM/{kind}/{zip_file}")
            return False
        zip_path.parent.mkdir(parents=True, exist_ok=True)
        tmp = zip_path.with_suffix(".part")
        with open(tmp, "wb") as f:
            ftp.retrbinary(f"RETR {match}", f.write)
        tmp.replace(zip_path)
        print(f"已下載：{zip_path}")
        return True
    except Exception as exc:
        print(f"FTP 下載失敗 ({prefix}/{kind}/{zip_file})：{exc}")
        _ftp_pool.pop(prefix, None)
        return False


def extract_zip(zip_path, kind):
    """解壓縮到本機，只留需要上傳的副檔名（不論在哪一層資料夾，一律攤平）。
    回傳 (要寫進 Excel 的 .fnl 檔名, 檔案清單)"""
    out_dir = zip_path.with_suffix("")
    out_dir.mkdir(exist_ok=True)
    exts, files = UPLOAD_EXTS[kind], []
    with zipfile.ZipFile(zip_path) as zf:
        for info in zf.infolist():
            name = os.path.basename(info.filename)       # 同時避免 zip-slip
            if info.is_dir() or not name or os.path.splitext(name)[1].lower() not in exts:
                continue
            dest = out_dir / name
            if dest in files:
                print(f"警告：{zip_path.name} 內有同名檔案，後者覆蓋前者：{name}")
            with zf.open(info) as src, open(dest, "wb") as dst:
                shutil.copyfileobj(src, dst)
            if dest not in files:
                files.append(dest)
    fnls = [f.name for f in files if f.suffix.lower() == ".fnl"]
    if not fnls:
        print(f"{zip_path.name} 內沒有 .fnl")
    # RM 內有 BL1 與 APP 兩個 fnl：優先寫入不含 BL1 的（APP）
    main_fnl = next((n for n in fnls if "_BL1" not in n.upper()), fnls[0] if fnls else "")
    print(f"解壓縮 {zip_path.name}：{len(files)} 個檔案待上傳，fnl={main_fnl or '無'}")
    return main_fnl, files


def prepare_fw(pn, model, kind, zip_file):
    """下載 + 解壓縮（同一包只做一次），並記錄 PN 與 zip 的對應"""
    prefix = norm(model).split("_")[0]
    if not prefix or not zip_file:
        print(f"[{pn}] {kind} 略過：Model 或 zip 為空")
        return ""
    key = (prefix, kind, zip_file.lower())
    if key not in FW_DONE:
        zip_path = DOWNLOAD_DIR / prefix / kind / zip_file
        if zip_path.exists() and not zipfile.is_zipfile(zip_path):
            print(f"本機 zip 損毀，重新下載：{zip_path}")
            zip_path.unlink()
        if zip_path.exists():
            print(f"使用本機已下載：{zip_path}")
        elif not download_zip(prefix, kind, zip_file, zip_path):
            FW_DONE[key] = ("", [])
            print(f"[{pn}] {kind}: {zip_file} -> 失敗")
            return ""
        FW_DONE[key] = extract_zip(zip_path, kind)

    fnl, files = FW_DONE[key]
    if files:
        UPLOADS.setdefault((kind, zip_file), files)
        UPLOAD_PNS[(kind, zip_file)].add(pn)
    print(f"[{pn}] {kind}: {zip_file} -> {fnl or '無 fnl'}")
    return fnl


def get_ftp(prefix):
    ftp = _ftp_pool.get(prefix)
    if ftp:
        try:
            ftp.voidcmd("NOOP")
            return ftp
        except Exception:
            _ftp_pool.pop(prefix, None)
    if prefix.upper() in FTP_ACCOUNTS:
        accounts = [FTP_ACCOUNTS[prefix.upper()]]
    else:  # dict.fromkeys 去除重複帳密
        accounts = list(dict.fromkeys(
            [(prefix, prefix), (prefix.lower(), prefix.lower()), (prefix.upper(), prefix.upper())]))
    for user, pwd in accounts:
        try:
            ftp = FTP(FTP_HOST, timeout=30)
            ftp.login(user, pwd)
            _ftp_pool[prefix] = ftp
            return ftp
        except Exception as exc:
            print(f"FTP 登入失敗 ({user})：{exc}")
    return None

# ===================== TE Server 上傳 =====================
def upload_to_te():
    """所有 zip 處理完後，一次連線全部上傳"""
    if not UPLOADS:
        print("沒有需要上傳的檔案")
        return {}
    
    if not UPLOAD_TO_TE:
        print("設定 UPLOAD_TO_TE = False，僅下載解壓縮到本機，不上傳 TE Server")
        for (kind,zip_file), files in UPLOADS.items():
            pns = ", ".join(sorted(UPLOAD_PNS[(kind, zip_file)]))
            print(f" {kind} / {zip_file} (PN:{pns})")
            for f in files:
                print(f"  -{f.name}")
        return {k: "未上傳" for k in UPLOADS}
    result = {}        # (kind, zip) -> "OK" / 錯誤訊息
    ssh = None
    sftp = None
    try:
        ssh = paramiko.SSHClient()
        ssh.set_missing_host_key_policy(paramiko.AutoAddPolicy())
        ssh.connect(TE_HOST, TE_PORT, TE_USER, TE_PASS, timeout=20)
        sftp = ssh.open_sftp()

        start = sftp.normalize(".")                         # 預設 /data/samba/btc1
        target = posixpath.join(posixpath.dirname(start.rstrip("/")), TE_TARGET_DIR_NAME)
        print(f"SSH 登入預設目錄：{start} → 上傳目的地：{target}")
        try:
            sftp.chdir(target)
        except IOError:
            print(f"目的地不存在，嘗試建立：{target}")
            sftp.mkdir(target)
            sftp.chdir(target)

        for (kind, zip_file), files in UPLOADS.items():
            pns = ", ".join(sorted(UPLOAD_PNS[(kind, zip_file)]))
            print(f"\n上傳 {kind} / {zip_file}（PN: {pns}）")
            ok = True
            for f in files:
                remote = posixpath.join(target, f.name)
                try:
                    sftp.put(str(f), remote)
                    if sftp.stat(remote).st_size != f.stat().st_size:
                        raise IOError("上傳後大小不一致")
                    print(f"  OK  {f.name}")
                except Exception as exc:
                    ok = False
                    print(f"  FAIL {f.name}：{exc}")
            result[(kind, zip_file)] = "OK" if ok else "有檔案失敗"
    except Exception as exc:
        print(f"TE Server 連線/上傳失敗：{type(exc).__name__}: {exc}")
        for k in UPLOADS:
            result.setdefault(k, "未上傳")
    finally:
        if ssh:
            try:
                ssh.close()
            except Exception:
                pass
        if sftp:
            try:
                sftp.close()
            except Exception:
                pass
    return result


def print_summary(updates, upload_result):
    """最後輸出一份以 PN 為主的總表，方便比對"""
    print(f"\n{'=' * 60}\n結果摘要（以 PN 為單位）\n{'=' * 60}")
    for rec in updates.values():
        pn = rec["MFG PN"]
        print(f"{pn} | OPN={rec['OPN'] or '-'} | RMFW={rec['RMFW'] or '-'} | SKU_FRU={rec['SKU_FRU'] or '-'}")
        for (kind, zip_file), pns in UPLOAD_PNS.items():
            if pn in pns:
                print(f"    {kind} {zip_file} → 上傳：{upload_result.get((kind, zip_file), '未執行')}")



# ===================== Excel =====================
def find_columns(ws):
    cols = {}
    for c in ws[HEADER_ROW]:
        h = norm(c.value)
        u = h.upper()
        if h == "緯創料號":
            cols["pn"] = c.column
        elif h == "工具":
            cols["tool"] = c.column
        elif u == "OPN":
            cols["opn"] = c.column
        elif u == "RMFW":
            cols["rm"] = c.column
        elif u == "SKU_FRU":
            cols["fru"] = c.column
        elif "COMBINE" in u:
            cols["combine"] = c.column
        elif "MP" in u and "NPI" in u:
            cols["type"] = c.column
    missing = [k for k in ("pn", "tool", "opn", "rm", "fru", "combine", "type") if k not in cols]
    if missing:
        raise RuntimeError(f"找不到欄位：{missing}，請確認標題列")
    return cols


def retarget(formula, row):
    """把公式中 D / E 欄的列號改成指定列"""
    return re.sub(r"(?<![A-Za-z_])([DE])\d+(?!\w)", rf"\g<1>{row}", formula)


DEFAULT_FORMULA = ('=SUBSTITUTE(D{r},"_signed.fnl","")&"_"&'
                   'SUBSTITUTE(E{r},"_signed.fnl","")&"_"')


def update_excel(updates):
    if not updates:
        print("沒有可更新的資料")
        return
    try:                                   # Excel 開啟中時會丟 PermissionError
        with open(OUTPUT_FILE, "r+b"):
            pass
    except PermissionError:
        print("Excel 檔案使用中，請關閉後再執行（未做任何修改）")
        return

    shutil.copy2(OUTPUT_FILE, os.path.splitext(OUTPUT_FILE)[0] + ".bak.xlsx")
    wb = load_workbook(OUTPUT_FILE)
    ws = wb[SHEET_NAME] if SHEET_NAME else wb.active
    c = find_columns(ws)

    def pn(r):
        return norm(ws.cell(r, c["pn"]).value).upper()

    last = next((r for r in range(ws.max_row, HEADER_ROW, -1) if pn(r)), HEADER_ROW)
    index = {}
    for r in range(HEADER_ROW + 1, last + 1):
        index.setdefault(pn(r), r)

    # 1. 更新既有列：只改 RMFW / SKU_FRU，新值為空不覆蓋
    updated, new_keys = 0, []
    for key, rec in updates.items():
        r = index.get(key)
        if r is None:
            new_keys.append(key)
            continue
        for field, col in (("RMFW", "rm"), ("SKU_FRU", "fru")):
            cell = ws.cell(r, c[col])
            if rec[field] and norm(cell.value) != rec[field]:
                print(f"更新 {rec['MFG PN']} {field}：{norm(cell.value)} -> {rec[field]}")
                cell.value = rec[field]
                updated += 1

    # 2. 新料號依排序插入，並複製上一列格式
    for key in sorted(new_keys):
        rec = updates[key]
        pos = next((r for r in range(HEADER_ROW + 1, last + 1) if pn(r) > key), last + 1)
        if pos <= last:
            ws.insert_rows(pos)
        last += 1
        src = pos - 1 if pos - 1 > HEADER_ROW else pos + 1
        for col in range(1, ws.max_column + 1):
            ws.cell(pos, col)._style = copy(ws.cell(src, col)._style)
        src_f = ws.cell(src, c["combine"]).value
        formula = (retarget(src_f, pos) if isinstance(src_f, str) and src_f.startswith("=")
                   else DEFAULT_FORMULA.format(r=pos))
        for col, val in (("pn", rec["MFG PN"]), ("tool", PENDING),
                         ("opn", rec["OPN"] or PENDING), ("rm", rec["RMFW"] or PENDING),
                         ("fru", rec["SKU_FRU"] or PENDING), ("combine", formula),
                         ("type", PENDING)):
            ws.cell(pos, c[col]).value = val
        print(f"新增 {rec['MFG PN']}（第 {pos} 列）")

    # 3. 插入列後，重新校正所有 combine 公式的列號與篩選範圍
    if new_keys:
        for r in range(HEADER_ROW + 1, last + 1):
            cell = ws.cell(r, c["combine"])
            if isinstance(cell.value, str) and cell.value.startswith("="):
                cell.value = retarget(cell.value, r)
        if ws.auto_filter and ws.auto_filter.ref:
            ws.auto_filter.ref = f"A{HEADER_ROW}:{get_column_letter(ws.max_column)}{last}"

    wb.calculation.fullCalcOnLoad = True
    wb.save(OUTPUT_FILE)
    print(f"完成：更新 {updated} 格，新增 {len(new_keys)} 列")


# ===================== Outlook =====================
def get_messages():
    ns = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    root = next((s for s in ns.Folders if s.Name == MAILBOX_NAME), None)
    if root is None:
        raise RuntimeError(f"找不到信箱：{MAILBOX_NAME}")
    items = root.Folders[SBGR_FOLDER_NAME].Items
    cutoff = datetime.now() - timedelta(days=MAIL_LOOKBACK_DAYS)
    try:
        items = items.Restrict(f"[ReceivedTime] >= '{cutoff.strftime('%m/%d/%Y %I:%M %p')}'")
    except Exception as exc:
        print(f"Restrict 失敗，改用程式過濾：{exc}")
    items.Sort("[ReceivedTime]", True)          # 新 → 舊，新信優先
    return items, cutoff


def main():
    setup_log()
    if UPLOAD_TO_TE and (not TE_USER or not TE_PASS):
        print("警告：未設定環境變數 TE_USER / TE_PASS，最後上傳 TE Server 會失敗")


    pythoncom.CoInitialize()
    driver = None
    try:
        messages, cutoff = get_messages()
        print(f"符合日期條件信件數：{messages.Count}")
        driver = get_driver()
        if driver is None:
            print("未取得 Selenium driver，略過 ECRI 擷取")

        updates = {}      # key = 料號大寫；新信先寫入，舊信只補空欄位
        cache = {}        # ecri_url -> FW 清單
        processed = matched = 0

        for mail in messages:
            processed += 1
            subject = ""
            try:
                if mail.Class != 43:                                   # 非一般郵件
                    continue
                if mail.ReceivedTime.replace(tzinfo=None) < cutoff:    # 已由新到舊排序
                    break
                subject = norm(mail.Subject)
                if "[ECRI ANNOUNCEMENT]: KILO" not in subject.upper() or "OAM" not in subject.upper():
                    continue
                html = str(mail.HTMLBody or "")
                if not srbg_rework_is_yes(html):
                    print(f"Skip (SRBG Rework != YES)：{subject}")
                    continue
                matched += 1
                print(f"\n{'=' * 60}\n{subject}\n{'=' * 60}")

                tables = pd.read_html(StringIO(html))
                if len(tables) < 3:
                    print(f"HTML 表格不足 3 個：{subject}")
                    continue
                table3 = tables[2]
                table3.columns = [norm(col) for col in table3.columns]

                # 取得 FW 清單（同一網址只抓一次）
                url = find_ecri_url(html)
                if url and url not in cache:
                    if driver is not None and not alive(driver):
                        driver = get_driver()
                    if driver is not None:
                        items = fetch_fw_items(driver, url)
                        if items is None:
                            print("ECRI 無法使用，停止處理後續郵件")
                            break
                        cache[url] = items
                fw_items = cache.get(url, [])
                rm_zip = pick_zip(fw_items, "RM")
                fru_zip = pick_zip(fw_items, "FRU")
                print(f"[EC FW] RM={rm_zip or '無'} | FRU={fru_zip or '無'}")

                for _, row in table3.iterrows():
                    pn = norm(row.get("MFG PN"))
                    if not pn:
                        continue
                    rec = updates.setdefault(
                        pn.upper(), {"MFG PN": pn, "OPN": "", "RMFW": "", "SKU_FRU": ""})
                    rec["OPN"] = rec["OPN"] or norm(row.get("OPN"))
                    model = norm(row.get("Model"))
                    for field, kind, zip_file in (("RMFW", "RM", rm_zip), ("SKU_FRU", "FRU", fru_zip)):
                        if not rec[field] and zip_file:
                            rec[field] = prepare_fw(pn, model, kind, zip_file)
            except Exception as exc:
                print(f"處理信件失敗：{subject}\n{type(exc).__name__}: {exc}")

        print(f"\n掃描 {processed} 封，符合 {matched} 封，料號 {len(updates)} 筆")
        update_excel(updates)
        upload_result = upload_to_te()
        print_summary(updates, upload_result)

    except Exception as exc:
        print(f"程式執行失敗：{type(exc).__name__}: {exc}")
    finally:
        for ftp in _ftp_pool.values():
            try:
                ftp.quit()
            except Exception:
                pass
        print("程式執行完成（Edge 與 ECRI 分頁保持開啟）")
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    main()
