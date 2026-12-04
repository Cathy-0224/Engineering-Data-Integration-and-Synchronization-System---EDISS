import os
import re
import time
import pythoncom
import win32com.client
import pandas as pd

from datetime import datetime, timedelta
from io import StringIO
from bs4 import BeautifulSoup


# ==================================================
# 載入 Selenium
# ==================================================

try:
    from selenium import webdriver
    from selenium.webdriver.chrome.options import Options
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC
    from selenium.common.exceptions import (
        TimeoutException,
        WebDriverException,
        InvalidSessionIdException,
    )

    SELENIUM_AVAILABLE = True

except Exception as e:
    SELENIUM_AVAILABLE = False

    print(f"Selenium 無法載入：{e}")
    print("將略過 ECRI 頁面擷取。")


# ==================================================
# 基本設定
# ==================================================

OUTPUT_FILE = (
    r"C:\Users\11508291\Desktop\mailUpdata\ECRI_Kilo.xlsx"
)

MAILBOX_NAME = "Cathy_KS__Liang@wistron.com"
SBGR_FOLDER_NAME = "SBGR"

CHROME_DEBUGGER_ADDRESS = "127.0.0.1:9222"

# ECRI 頁面一般載入等待時間
ECRI_WAIT_SECONDS = 20

# Angular / JavaScript 額外載入時間
ECRI_PAGE_EXTRA_WAIT = 3

# 等待使用者完成登入的最長時間
# 600 秒 = 10 分鐘
ECRI_LOGIN_WAIT_SECONDS = 600

# 每隔幾秒檢查一次登入狀態
ECRI_LOGIN_CHECK_INTERVAL = 2

# ECRI 專用分頁 handle
ECRI_TAB_HANDLE = None

# Excel 固定輸出欄位
OUTPUT_COLUMNS = [
    "Received Time",
    "EC No",
    "Action Description",
    "Model",
    "MFG PN",
    "OAM PN",
    "OPN",
    "ECRI URL",
    "FW Type",
    "Latest Ver.",
]


# ==================================================
# 通用文字處理
# ==================================================

def normalize_text(value):
    """
    將換行、多個空白及 Tab 統一成單一空白。
    """

    if value is None:
        return ""

    return " ".join(str(value).split()).strip()


def safe_value(value):
    """
    避免 pandas 的 NaN 寫入 Excel。
    """

    if value is None:
        return ""

    try:
        if pd.isna(value):
            return ""
    except Exception:
        pass

    return normalize_text(value)


# ==================================================
# 檢查 SRBG Rework 是否為 YES
# ==================================================

def check_srbg_rework_is_yes(html):

    soup = BeautifulSoup(html, "html.parser")

    for table in soup.find_all("table"):

        rows = table.find_all("tr")

        if len(rows) < 2:
            continue

        header_cells = rows[0].find_all(["th", "td"])

        headers = [
            normalize_text(
                cell.get_text(" ", strip=True)
            ).upper()
            for cell in header_cells
        ]

        if "SRBG REWORK" not in headers:
            continue

        col_idx = headers.index("SRBG REWORK")

        for row in rows[1:]:

            cells = row.find_all(["td", "th"])

            if len(cells) <= col_idx:
                continue

            value = normalize_text(
                cells[col_idx].get_text(
                    " ",
                    strip=True,
                )
            ).upper()

            print(f"SRBG Rework = {value}")

            if value == "YES":
                return True

        return False

    return False


# ==================================================
# 檢查 Selenium session 是否仍有效
# ==================================================

def is_driver_alive(driver):

    if driver is None:
        return False

    try:
        _ = driver.window_handles
        _ = driver.current_url

        return True

    except Exception:
        return False


# ==================================================
# 連接既有 Chrome Debugger
# ==================================================

def init_driver(
    debugger_address=CHROME_DEBUGGER_ADDRESS,
    timeout=20,
):

    if not SELENIUM_AVAILABLE:
        return None

    try:
        options = Options()

        options.add_experimental_option(
            "debuggerAddress",
            debugger_address,
        )

        driver = webdriver.Chrome(
            options=options,
        )

        driver.set_page_load_timeout(timeout)

        handles = driver.window_handles

        if not handles:
            print("Chrome 沒有可使用的分頁")
            return None

        print("Selenium driver 已連線成功")
        print(f"目前 Chrome 分頁數：{len(handles)}")

        return driver

    except Exception as e:
        print(
            "無法連接 Chrome debugger "
            f"({debugger_address})：{e}"
        )

        return None


# ==================================================
# 取得目前頁面文字
# ==================================================

def get_page_text(driver):

    if driver is None:
        return ""

    try:
        body = driver.find_element(
            By.TAG_NAME,
            "body",
        )

        return normalize_text(body.text)

    except Exception:
        return ""


# ==================================================
# 判斷 ECRI 是否為登入或 Session 失效頁面
# ==================================================

def is_ecri_login_page(driver):

    if driver is None:
        return True

    if not is_driver_alive(driver):
        return True

    try:
        current_url = normalize_text(
            driver.current_url
        ).lower()

    except Exception:
        current_url = ""

    page_text = get_page_text(driver)
    page_text_upper = page_text.upper()

    # ------------------------------------------
    # URL 判斷
    # ------------------------------------------

    login_url_keywords = [
        "/login",
        "signin",
        "sign-in",
        "logout",
        "sessionexpired",
        "session-expired",
    ]

    for keyword in login_url_keywords:

        if keyword in current_url:

            print(
                "偵測到可能的登入或登出 URL："
                f"{current_url}"
            )

            return True

    # ------------------------------------------
    # Session 失效文字判斷
    # ------------------------------------------

    expired_keywords = [
        "SESSION EXPIRED",
        "SESSION TIMEOUT",
        "LOGIN EXPIRED",
        "PLEASE LOGIN",
        "PLEASE SIGN IN",
        "UNAUTHORIZED",
        "ACCESS DENIED",
        "重新登入",
        "請重新登入",
        "登入逾時",
        "登入已逾時",
        "連線逾時",
        "工作階段已過期",
        "尚未登入",
    ]

    for keyword in expired_keywords:

        if keyword in page_text_upper:

            print(
                "偵測到登入逾時或 "
                f"Session 失效文字：{keyword}"
            )

            return True

    # ------------------------------------------
    # 密碼輸入欄位判斷
    # ------------------------------------------

    try:
        password_elements = driver.find_elements(
            By.CSS_SELECTOR,
            "input[type='password']",
        )

        for element in password_elements:

            try:
                if element.is_displayed():
                    print("偵測到密碼輸入欄位")
                    return True

            except Exception:
                continue

    except Exception:
        pass

    # ------------------------------------------
    # 登入按鈕判斷
    # ------------------------------------------

    login_button_xpath = """
        //button[
            contains(
                translate(
                    normalize-space(.),
                    'abcdefghijklmnopqrstuvwxyz',
                    'ABCDEFGHIJKLMNOPQRSTUVWXYZ'
                ),
                'LOGIN'
            )
            or contains(
                translate(
                    normalize-space(.),
                    'abcdefghijklmnopqrstuvwxyz',
                    'ABCDEFGHIJKLMNOPQRSTUVWXYZ'
                ),
                'SIGN IN'
            )
            or contains(
                normalize-space(.),
                '登入'
            )
        ]
        |
        //input[
            (
                @type='submit'
                or @type='button'
            )
            and
            (
                contains(
                    translate(
                        @value,
                        'abcdefghijklmnopqrstuvwxyz',
                        'ABCDEFGHIJKLMNOPQRSTUVWXYZ'
                    ),
                    'LOGIN'
                )
                or contains(
                    translate(
                        @value,
                        'abcdefghijklmnopqrstuvwxyz',
                        'ABCDEFGHIJKLMNOPQRSTUVWXYZ'
                    ),
                    'SIGN IN'
                )
                or contains(
                    @value,
                    '登入'
                )
            )
        ]
    """

    try:
        login_buttons = driver.find_elements(
            By.XPATH,
            login_button_xpath,
        )

        for element in login_buttons:

            try:
                if element.is_displayed():
                    print("偵測到登入按鈕")
                    return True

            except Exception:
                continue

    except Exception:
        pass

    return False


# ==================================================
# 判斷目前 ECRI 是否已登入且可以使用
# ==================================================

def is_ecri_page_ready(driver):

    if driver is None:
        return False

    if not is_driver_alive(driver):
        return False

    if is_ecri_login_page(driver):
        return False

    page_text = get_page_text(driver)
    page_text_upper = page_text.upper()

    ready_keywords = [
        "DATA MANAGEMENT",
        "EC MAINTAIN",
        "EC VIEW",
        "REPAIR MANAGEMENT",
        "MAC MANAGEMENT",
        "FW / BIOS",
        "FW TYPE",
        "LATEST VER.",
        "LATEST VER",
    ]

    matched_count = sum(
        1
        for keyword in ready_keywords
        if keyword in page_text_upper
    )

    # 至少符合一個 ECRI 特徵文字
    if matched_count >= 1:
        return True

    # 再直接找 FW Type 元素
    try:
        fw_type_elements = driver.find_elements(
            By.XPATH,
            "//*[normalize-space(text())='FW Type']",
        )

        if fw_type_elements:
            return True

    except Exception:
        pass

    return False


# ==================================================
# 等待使用者重新登入 ECRI
# ==================================================

def wait_for_ecri_login(
    driver,
    original_url,
    timeout=ECRI_LOGIN_WAIT_SECONDS,
    check_interval=ECRI_LOGIN_CHECK_INTERVAL,
):

    if driver is None:
        return False

    print()
    print("=" * 100)
    print("ECRI 目前需要重新登入")
    print()
    print("請在目前開啟的 Chrome 視窗中操作：")
    print("1. 如果 ECRI 仍停留在失效畫面，請先登出")
    print("2. 重新登入 ECRI")
    print("3. 不需要回到 PowerShell 按 Enter")
    print("4. 程式偵測到登入成功後會自動繼續")
    print()
    print(
        "最長等待時間："
        f"{timeout // 60} 分鐘"
    )
    print("=" * 100)
    print()

    start_time = time.time()
    last_printed_remaining = None

    while True:

        if not is_driver_alive(driver):

            print()
            print("=" * 100)
            print("等待登入期間 Selenium Session 已失效")
            print("請確認 Chrome Debugger 仍在執行")
            print("=" * 100)

            return False

        elapsed_seconds = int(
            time.time() - start_time
        )

        remaining_seconds = (
            timeout - elapsed_seconds
        )

        if remaining_seconds <= 0:

            print()
            print("=" * 100)
            print("等待 ECRI 登入超時")
            print(f"已等待 {timeout} 秒")
            print("本次 ECRI 資料將略過")
            print("=" * 100)

            return False

        # 每 10 秒顯示一次
        if (
            last_printed_remaining is None
            or remaining_seconds // 10
            != last_printed_remaining // 10
        ):
            print(
                "等待 ECRI 登入中……"
                f"剩餘 {remaining_seconds} 秒"
            )

            last_printed_remaining = (
                remaining_seconds
            )

        try:
            # 登入後通常會進入 ECRI 首頁，
            # 此時會出現 Data Management 等文字。
            if is_ecri_page_ready(driver):

                print()
                print("=" * 100)
                print("已偵測到 ECRI 登入成功")
                print("正在重新開啟原本的 ECRI URL")
                print("=" * 100)

                try:
                    driver.get(original_url)

                except TimeoutException:
                    print(
                        "重新開啟 ECRI URL 載入超時，"
                        "仍繼續檢查頁面"
                    )

                except Exception as e:
                    print(
                        "重新開啟 ECRI URL 失敗："
                        f"{e}"
                    )

                try:
                    WebDriverWait(
                        driver,
                        ECRI_WAIT_SECONDS,
                    ).until(
                        EC.presence_of_element_located(
                            (By.TAG_NAME, "body")
                        )
                    )

                except TimeoutException:
                    print(
                        "等待 ECRI Body 載入超時，"
                        "仍繼續檢查"
                    )

                time.sleep(ECRI_PAGE_EXTRA_WAIT)

                # 如果重新開 URL 後又回到登入頁，
                # 代表登入尚未真正完成。
                if is_ecri_login_page(driver):

                    print(
                        "重新開啟原 URL 後仍需要登入，"
                        "繼續等待"
                    )

                else:
                    try:
                        WebDriverWait(
                            driver,
                            ECRI_WAIT_SECONDS,
                        ).until(
                            lambda current_driver:
                            is_ecri_page_ready(
                                current_driver
                            )
                        )

                        print()
                        print("=" * 100)
                        print("ECRI 原始頁面已恢復")
                        print("繼續擷取 FW / BIOS 表格")
                        print("=" * 100)

                        return True

                    except TimeoutException:
                        print(
                            "登入後 ECRI 原始頁面 "
                            "尚未完全載入，繼續等待"
                        )

        except Exception as e:
            print(
                "檢查 ECRI 登入狀態時發生錯誤："
                f"{e}"
            )

        time.sleep(check_interval)


# ==================================================
# 確保 ECRI 已登入
# ==================================================

def ensure_ecri_login(
    driver,
    original_url,
):

    if driver is None:
        return False

    if not is_driver_alive(driver):
        print("Selenium Session 已失效")
        return False

    # 明確出現登入頁
    if is_ecri_login_page(driver):

        return wait_for_ecri_login(
            driver,
            original_url,
        )

    # ECRI 已可正常使用
    if is_ecri_page_ready(driver):
        return True

    # 可能只是 Angular 還沒載入完
    print(
        "ECRI 頁面尚未就緒，"
        "先等待頁面載入"
    )

    try:
        WebDriverWait(
            driver,
            ECRI_WAIT_SECONDS,
        ).until(
            lambda current_driver:
            (
                is_ecri_page_ready(current_driver)
                or
                is_ecri_login_page(current_driver)
            )
        )

    except TimeoutException:
        print(
            "等待 ECRI 頁面載入超時，"
            "將進入人工登入等待模式"
        )

    if is_ecri_page_ready(driver):
        return True

    return wait_for_ecri_login(
        driver,
        original_url,
    )


# ==================================================
# 判斷 Latest Ver. 是否為數字開頭檔名
# ==================================================

def get_numeric_latest_filename(value):
    """
    只接受 Latest Ver. 整個內容以數字開頭。

    保留：
        113-AMDG362060C97-100-300000229H.zip

    排除：
        MICRON - 113-AMDG362060C97-100-300000229H-20.zip
    """

    text = normalize_text(value)

    if not text:
        return ""

    # 第一個字元必須是數字
    if not re.match(r"^\d", text):
        return ""

    # 擷取數字開頭且以 .zip 結尾的檔名
    match = re.match(
        r"^(\d.*?\.zip)(?:\s|$)",
        text,
        flags=re.IGNORECASE,
    )

    if match:
        return match.group(1).strip()

    return ""


# ==================================================
# 從 ECRI 頁面取得 FW / BIOS 表格
# ==================================================

def fetch_ecri_fw_table(
    driver,
    url,
    wait_seconds=ECRI_WAIT_SECONDS,
):

    global ECRI_TAB_HANDLE

    result = {
        "FW Items": [],
        "Login OK": False,
    }

    if driver is None:
        return result

    if not is_driver_alive(driver):
        print("Selenium Session 已失效")
        return result

    try:
        current_handles = driver.window_handles

        # ------------------------------------------
        # 建立或切換到 ECRI 專用分頁
        # ------------------------------------------

        if (
            ECRI_TAB_HANDLE is None
            or ECRI_TAB_HANDLE not in current_handles
        ):
            driver.switch_to.new_window("tab")

            ECRI_TAB_HANDLE = (
                driver.current_window_handle
            )

            print("已建立 ECRI 專用分頁")

        else:
            driver.switch_to.window(
                ECRI_TAB_HANDLE
            )

        # ------------------------------------------
        # 開啟 ECRI URL
        # ------------------------------------------

        print(f"開啟 ECRI：{url}")

        try:
            driver.get(url)

        except TimeoutException:
            print(
                "ECRI driver.get 載入超時，"
                "仍繼續檢查頁面"
            )

        try:
            WebDriverWait(
                driver,
                wait_seconds,
            ).until(
                EC.presence_of_element_located(
                    (By.TAG_NAME, "body")
                )
            )

        except TimeoutException:
            print(
                "等待 ECRI 頁面 Body 載入超時，"
                "仍繼續嘗試"
            )

        time.sleep(ECRI_PAGE_EXTRA_WAIT)

        # ------------------------------------------
        # 確認登入狀態
        # ------------------------------------------

        login_ok = ensure_ecri_login(
            driver,
            url,
        )

        if not login_ok:

            print(
                "ECRI 尚未完成登入，"
                "本次無法擷取 FW 表格"
            )

            return result

        result["Login OK"] = True

        # ------------------------------------------
        # 往下捲動尋找 FW Type / Latest Ver.
        # ------------------------------------------

        target_found = False
        fw_type_elements = []

        for scroll_index in range(20):

            fw_type_elements = driver.find_elements(
                By.XPATH,
                "//*[normalize-space(text())='FW Type']",
            )

            latest_ver_elements = driver.find_elements(
                By.XPATH,
                (
                    "//*["
                    "normalize-space(text())='Latest Ver.' "
                    "or normalize-space(text())='Latest Ver' "
                    "or normalize-space(text())='Lastest Ver.' "
                    "or normalize-space(text())='Lastest Ver'"
                    "]"
                ),
            )

            if (
                fw_type_elements
                and latest_ver_elements
            ):
                target_found = True
                break

            driver.execute_script(
                "window.scrollBy(0, 700);"
            )

            time.sleep(0.8)

        if target_found:

            print("已找到 FW / BIOS 表格區域")

            try:
                driver.execute_script(
                    """
                    arguments[0].scrollIntoView({
                        behavior: 'instant',
                        block: 'center'
                    });
                    """,
                    fw_type_elements[0],
                )

                time.sleep(1)

            except Exception:
                pass

        else:
            print(
                "沒有直接找到 FW Type / Latest Ver.，"
                "改為掃描頁面所有表格"
            )

        # ------------------------------------------
        # 掃描所有 HTML Table
        # ------------------------------------------

        tables = driver.find_elements(
            By.TAG_NAME,
            "table",
        )

        print(
            f"ECRI 頁面 Table 數量：{len(tables)}"
        )

        fw_items = []

        for table_index, table in enumerate(
            tables,
            start=1,
        ):

            try:
                rows = table.find_elements(
                    By.XPATH,
                    ".//tr",
                )

                if len(rows) < 2:
                    continue

                header_row_index = None
                header_names = []

                # 不假設表頭一定是第一列
                for row_index, row_element in enumerate(
                    rows
                ):

                    cells = row_element.find_elements(
                        By.XPATH,
                        "./th | ./td",
                    )

                    current_headers = [
                        normalize_text(cell.text)
                        for cell in cells
                    ]

                    current_headers_upper = [
                        header.upper()
                        for header in current_headers
                    ]

                    has_fw_type = any(
                        header == "FW TYPE"
                        for header in current_headers_upper
                    )

                    has_latest_ver = any(
                        header in {
                            "LATEST VER.",
                            "LATEST VER",
                            "LASTEST VER.",
                            "LASTEST VER",
                        }
                        for header in current_headers_upper
                    )

                    if (
                        has_fw_type
                        and has_latest_ver
                    ):
                        header_row_index = row_index
                        header_names = current_headers
                        break

                if header_row_index is None:
                    continue

                print()
                print(
                    "找到 FW / BIOS 表格，"
                    f"Table Index = {table_index}"
                )
                print(f"表頭：{header_names}")

                header_names_upper = [
                    header.upper()
                    for header in header_names
                ]

                fw_type_index = next(
                    (
                        index
                        for index, header
                        in enumerate(
                            header_names_upper
                        )
                        if header == "FW TYPE"
                    ),
                    None,
                )

                latest_ver_index = next(
                    (
                        index
                        for index, header
                        in enumerate(
                            header_names_upper
                        )
                        if header in {
                            "LATEST VER.",
                            "LATEST VER",
                            "LASTEST VER.",
                            "LASTEST VER",
                        }
                    ),
                    None,
                )

                if (
                    fw_type_index is None
                    or latest_ver_index is None
                ):
                    continue

                for row_element in rows[
                    header_row_index + 1:
                ]:

                    cells = row_element.find_elements(
                        By.XPATH,
                        "./th | ./td",
                    )

                    required_index = max(
                        fw_type_index,
                        latest_ver_index,
                    )

                    if len(cells) <= required_index:
                        continue

                    fw_type = normalize_text(
                        cells[fw_type_index].text
                    )

                    latest_ver_raw = normalize_text(
                        cells[latest_ver_index].text
                    )

                    print(
                        "FW 表格原始資料："
                        f"FW Type={fw_type!r}, "
                        f"Latest Ver.={latest_ver_raw!r}"
                    )

                    latest_ver = (
                        get_numeric_latest_filename(
                            latest_ver_raw
                        )
                    )

                    if not latest_ver:

                        print(
                            "排除非數字開頭的 "
                            f"Latest Ver.：{latest_ver_raw}"
                        )

                        continue

                    fw_item = {
                        "FW Type": fw_type,
                        "Latest Ver.": latest_ver,
                    }

                    if fw_item not in fw_items:

                        fw_items.append(fw_item)

                        print(
                            "保留 FW 資料："
                            f"FW Type={fw_type}, "
                            f"Latest Ver.={latest_ver}"
                        )

            except Exception as table_error:

                print(
                    f"解析第 {table_index} 個表格失敗："
                    f"{table_error}"
                )

        result["FW Items"] = fw_items

        if fw_items:

            print()
            print(
                f"共取得 {len(fw_items)} 筆"
                "數字開頭的 FW 資料"
            )

        else:

            print()
            print(
                "沒有找到數字開頭的 "
                "Latest Ver. 資料"
            )

    except InvalidSessionIdException:

        print(
            "Selenium Session 已失效，"
            "請重新使用 9222 模式啟動 Chrome"
        )

    except WebDriverException as e:

        print(f"ECRI WebDriver 錯誤：{e}")

    except Exception as e:

        print(
            "fetch_ecri_fw_table 發生錯誤："
            f"{e}"
        )

    # 不關閉分頁、也不關閉 Chrome
    return result


# ==================================================
# 找 Outlook 信箱
# ==================================================

def find_mailbox(
    namespace,
    mailbox_name,
):

    root = None

    for store in namespace.Folders:

        print("Store:", store.Name)

        if store.Name == mailbox_name:
            root = store
            break

    return root


# ==================================================
# 檔案被鎖定時自動改名
# ==================================================

def get_available_filename(filepath):

    if not os.path.exists(filepath):
        return filepath

    try:
        with open(filepath, "a"):
            pass

        return filepath

    except PermissionError:

        timestamp = datetime.now().strftime(
            "%Y%m%d_%H%M%S"
        )

        base, ext = os.path.splitext(filepath)

        return f"{base}_{timestamp}{ext}"


# ==================================================
# 整理 Excel 欄位
# ==================================================

def normalize_output_dataframe(df):

    if df is None:
        df = pd.DataFrame()

    # 不存在的欄位自動建立
    for column in OUTPUT_COLUMNS:

        if column not in df.columns:
            df[column] = ""

    # 只保留目前需要的欄位
    df = df[OUTPUT_COLUMNS].copy()

    for column in OUTPUT_COLUMNS:

        df[column] = df[column].apply(
            safe_value
        )

    return df


# ==================================================
# 儲存或更新 Excel
# ==================================================

def save_excel(records):

    df = pd.DataFrame(records)

    if df.empty:

        print()
        print("=" * 100)
        print("沒有找到符合條件資料")
        print("=" * 100)

        return

    df = normalize_output_dataframe(df)

    # 同一批新資料先去重
    dedupe_cols = [
        "EC No",
        "Model",
        "MFG PN",
        "OAM PN",
        "FW Type",
        "Latest Ver.",
    ]

    df = df.drop_duplicates(
        subset=dedupe_cols,
        keep="first",
    )

    if "Received Time" in df.columns:

        df["Received Time"] = pd.to_datetime(
            df["Received Time"],
            errors="coerce",
        )

        df = df.sort_values(
            by="Received Time",
            ascending=False,
        )

        df["Received Time"] = (
            df["Received Time"]
            .dt.strftime("%Y-%m-%d %H:%M:%S")
            .fillna("")
        )

    target_file = get_available_filename(
        OUTPUT_FILE
    )

    # ------------------------------------------
    # 更新既有檔案
    # ------------------------------------------

    if (
        target_file == OUTPUT_FILE
        and os.path.exists(OUTPUT_FILE)
    ):

        try:
            old_df = pd.read_excel(
                OUTPUT_FILE,
                engine="openpyxl",
            )

            old_df = normalize_output_dataframe(
                old_df
            )

            print()
            print(
                f"讀取既有資料：{len(old_df)} 筆"
            )

            # 新資料放前面
            merged_df = pd.concat(
                [df, old_df],
                ignore_index=True,
            )

            merged_df = normalize_output_dataframe(
                merged_df
            )

            valid_cols = [
                column
                for column in dedupe_cols
                if column in merged_df.columns
            ]

            if valid_cols:

                merged_df = (
                    merged_df
                    .drop_duplicates(
                        subset=valid_cols,
                        keep="first",
                    )
                )

            if "Received Time" in merged_df.columns:

                merged_df["Received Time"] = (
                    pd.to_datetime(
                        merged_df["Received Time"],
                        errors="coerce",
                    )
                )

                merged_df = merged_df.sort_values(
                    by="Received Time",
                    ascending=False,
                )

                merged_df["Received Time"] = (
                    merged_df["Received Time"]
                    .dt.strftime(
                        "%Y-%m-%d %H:%M:%S"
                    )
                    .fillna("")
                )

            merged_df = normalize_output_dataframe(
                merged_df
            )

            merged_df.to_excel(
                OUTPUT_FILE,
                index=False,
                engine="openpyxl",
            )

            print()
            print("=" * 100)
            print("完成（更新模式）")
            print(
                f"本次符合資料：{len(df)} 筆"
            )
            print(
                f"更新後總筆數：{len(merged_df)} 筆"
            )
            print(
                f"輸出檔案：{OUTPUT_FILE}"
            )
            print("=" * 100)

        except PermissionError:

            timestamp = datetime.now().strftime(
                "%Y%m%d_%H%M%S"
            )

            base, ext = os.path.splitext(
                OUTPUT_FILE
            )

            fallback_file = (
                f"{base}_{timestamp}{ext}"
            )

            df.to_excel(
                fallback_file,
                index=False,
                engine="openpyxl",
            )

            print()
            print("=" * 100)
            print("原 Excel 檔案被鎖定")
            print("已自動建立新檔")
            print(
                f"輸出檔案：{fallback_file}"
            )
            print("=" * 100)

        except Exception as e:

            print()
            print("=" * 100)
            print(f"更新 Excel 失敗：{e}")
            print("=" * 100)

    # ------------------------------------------
    # 建立新檔
    # ------------------------------------------

    else:

        try:
            df.to_excel(
                target_file,
                index=False,
                engine="openpyxl",
            )

            print()
            print("=" * 100)

            if target_file == OUTPUT_FILE:
                print("完成（新建檔案）")
            else:
                print("原 Excel 檔案被鎖定")
                print("已自動建立新檔")

            print(f"共 {len(df)} 筆資料")
            print(
                f"輸出檔案：{target_file}"
            )
            print("=" * 100)

        except Exception as e:

            print()
            print("=" * 100)
            print(f"建立 Excel 失敗：{e}")
            print("=" * 100)


# ==================================================
# 主程式
# ==================================================

def main():

    pythoncom.CoInitialize()

    driver = None

    try:
        print("取得既有 Outlook Session")

        outlook_application = (
            win32com.client.Dispatch(
                "Outlook.Application"
            )
        )

        namespace = (
            outlook_application
            .GetNamespace("MAPI")
        )

        # ------------------------------------------
        # 找信箱
        # ------------------------------------------

        root = find_mailbox(
            namespace,
            MAILBOX_NAME,
        )

        if root is None:

            raise RuntimeError(
                f"找不到信箱：{MAILBOX_NAME}"
            )

        print()
        print("Mailbox:", root.Name)

        # ------------------------------------------
        # 找 SBGR 資料夾
        # ------------------------------------------

        try:
            sbgr_folder = (
                root.Folders[
                    SBGR_FOLDER_NAME
                ]
            )

        except Exception as e:

            raise RuntimeError(
                "找不到 "
                f"{SBGR_FOLDER_NAME} "
                f"資料夾：{e}"
            )

        print(
            "Folder:",
            sbgr_folder.FolderPath,
        )

        # ------------------------------------------
        # 最近 40 天
        # ------------------------------------------

        messages = sbgr_folder.Items

        cutoff_date = (
            datetime.now()
            - timedelta(days=100)
        )

        filter_date = cutoff_date.strftime(
            "%m/%d/%Y %I:%M %p"
        )

        print()
        print("=" * 100)
        print("只抓最近 40 天信件")
        print(f"起始時間：{filter_date}")
        print("=" * 100)

        try:
            messages = messages.Restrict(
                "[ReceivedTime] >= "
                f"'{filter_date}'"
            )

        except Exception as e:
            print(
                "Restrict 失敗，"
                f"改用程式過濾：{e}"
            )

        messages.Sort(
            "[ReceivedTime]",
            True,
        )

        print(
            "符合日期條件信件數："
            f"{messages.Count}"
        )

        # ------------------------------------------
        # Selenium
        # ------------------------------------------

        if SELENIUM_AVAILABLE:
            driver = init_driver()

        if driver is None:
            print(
                "未取得 Selenium Driver，"
                "將略過 ECRI 頁面擷取"
            )

        records = []
        ecri_cache = {}

        processed_count = 0
        matched_count = 0

        # ------------------------------------------
        # 開始讀取信件
        # ------------------------------------------

        for mail in messages:

            processed_count += 1
            subject = ""

            try:
                # Outlook MailItem = 43
                try:
                    if mail.Class != 43:
                        continue
                except Exception:
                    pass

                # 日期備用過濾
                try:
                    mail_time = mail.ReceivedTime

                    if (
                        hasattr(mail_time, "replace")
                        and mail_time.replace(
                            tzinfo=None
                        ) < cutoff_date
                    ):
                        continue

                except Exception:
                    continue

                subject = normalize_text(
                    mail.Subject or ""
                )

                subject_upper = subject.upper()

                # 條件 1：ECRI Kilo
                if (
                    "[ECRI ANNOUNCEMENT]: KILO"
                    not in subject_upper
                ):
                    continue

                # 條件 2：同時包含 OAM
                if "OAM" not in subject_upper:
                    continue

                html = str(
                    mail.HTMLBody or ""
                )

                # 條件 3：SRBG Rework = YES
                if not check_srbg_rework_is_yes(
                    html
                ):

                    print(
                        "Skip (SRBG Rework != YES)："
                        f"{subject}"
                    )

                    continue

                matched_count += 1

                print()
                print("=" * 100)
                print(subject)
                print("SRBG Rework = YES")
                print("=" * 100)

                soup = BeautifulSoup(
                    html,
                    "html.parser",
                )

                # ----------------------------------
                # 找 ECRI URL
                # ----------------------------------

                ecri_url = ""

                for link in soup.find_all("a"):

                    href = link.get("href")

                    if (
                        href
                        and "ecri" in href.lower()
                    ):
                        ecri_url = href.strip()
                        break

                if ecri_url:
                    print(f"ECRI URL：{ecri_url}")
                else:
                    print("信件中找不到 ECRI URL")

                # ----------------------------------
                # 讀取信件 HTML Table
                # ----------------------------------

                try:
                    tables = pd.read_html(
                        StringIO(html)
                    )

                except Exception as e:
                    print(
                        f"read_html 失敗：{e}"
                    )
                    continue

                if len(tables) < 3:

                    print(
                        "信件 HTML 表格不足 3 個："
                        f"{subject}"
                    )

                    continue

                # ----------------------------------
                # Table 1
                # ----------------------------------

                table1 = tables[0]

                table1.columns = [
                    normalize_text(col)
                    for col in table1.columns
                ]

                action_desc = ""

                if len(table1) > 0:

                    action_desc = safe_value(
                        table1.iloc[0].get(
                            "EC Action Description",
                            "",
                        )
                    )

                # ----------------------------------
                # Table 2
                # ----------------------------------

                table2 = tables[1]

                table2.columns = [
                    normalize_text(col)
                    for col in table2.columns
                ]

                ec_no = ""

                if len(table2) > 0:

                    ec_no = safe_value(
                        table2.iloc[0].get(
                            "EC No",
                            "",
                        )
                    )

                # ----------------------------------
                # Table 3
                # ----------------------------------

                table3 = tables[2]

                table3.columns = [
                    normalize_text(col)
                    for col in table3.columns
                ]

                received_time = (
                    mail.ReceivedTime.strftime(
                        "%Y-%m-%d %H:%M:%S"
                    )
                )

                # ----------------------------------
                # 從 ECRI 抓 FW / BIOS
                # ----------------------------------

                ecri_result = {
                    "FW Items": [],
                    "Login OK": False,
                }

                if ecri_url:

                    if ecri_url in ecri_cache:

                        ecri_result = (
                            ecri_cache[ecri_url]
                        )

                        print(
                            "使用 ECRI Cache："
                            f"{ecri_result}"
                        )

                    elif driver is not None:

                        if not is_driver_alive(driver):

                            print(
                                "Selenium Session 已失效，"
                                "嘗試重新連線"
                            )

                            driver = init_driver()

                        if driver is not None:

                            print(
                                "嘗試從 ECRI 取得資料："
                                f"{ecri_url}"
                            )

                            ecri_result = (
                                fetch_ecri_fw_table(
                                    driver,
                                    ecri_url,
                                )
                            )

                            # 只有成功登入且確實取得資料才快取。
                            # 避免登入逾時後把空結果永久快取。
                            if (
                                ecri_result.get(
                                    "Login OK",
                                    False,
                                )
                                and ecri_result.get(
                                    "FW Items",
                                    [],
                                )
                            ):
                                ecri_cache[ecri_url] = (
                                    ecri_result
                                )

                            print(
                                "ECRI 取得結果："
                                f"{ecri_result}"
                            )

                        else:
                            print(
                                "Selenium 重新連線失敗，"
                                "略過 ECRI 擷取"
                            )

                    else:
                        print(
                            "沒有可用的 Selenium Driver，"
                            "略過 ECRI 擷取"
                        )

                # ----------------------------------
                # Table 3 + ECRI FW 加入 records
                # ----------------------------------

                fw_items = ecri_result.get(
                    "FW Items",
                    [],
                )

                for _, row in table3.iterrows():

                    base_record = {
                        "Received Time":
                            received_time,

                        "EC No":
                            ec_no,

                        "Action Description":
                            action_desc,

                        "Model":
                            safe_value(
                                row.get(
                                    "Model",
                                    "",
                                )
                            ),

                        "MFG PN":
                            safe_value(
                                row.get(
                                    "MFG PN",
                                    "",
                                )
                            ),

                        "OAM PN":
                            safe_value(
                                row.get(
                                    "OAM PN",
                                    "",
                                )
                            ),

                        "OPN":
                            safe_value(
                                row.get(
                                    "OPN",
                                    "",
                                )
                            ),

                        "ECRI URL":
                            ecri_url,
                    }

                    if fw_items:

                        # 同一 ECRI 頁面有多個
                        # 數字開頭 FW 檔名時，
                        # 每個檔名輸出一列。
                        for fw_item in fw_items:

                            new_record = (
                                base_record.copy()
                            )

                            new_record["FW Type"] = (
                                safe_value(
                                    fw_item.get(
                                        "FW Type",
                                        "",
                                    )
                                )
                            )

                            new_record["Latest Ver."] = (
                                safe_value(
                                    fw_item.get(
                                        "Latest Ver.",
                                        "",
                                    )
                                )
                            )

                            records.append(
                                new_record
                            )

                    else:
                        # ECRI 沒抓到資料時，
                        # 仍保留基本信件資料。
                        base_record["FW Type"] = ""
                        base_record["Latest Ver."] = ""

                        records.append(
                            base_record
                        )

            except Exception as e:

                print()
                print("=" * 100)
                print("處理信件時發生錯誤")
                print(f"Subject：{subject}")
                print(f"錯誤：{e}")
                print("=" * 100)

        # ------------------------------------------
        # 輸出 Excel
        # ------------------------------------------

        print()
        print("=" * 100)
        print(f"掃描信件數：{processed_count}")
        print(f"符合條件信件數：{matched_count}")
        print(f"輸出資料列數：{len(records)}")
        print("=" * 100)
        print()

        save_excel(records)

    except Exception as e:

        print()
        print("=" * 100)
        print(f"程式執行失敗：{e}")
        print("=" * 100)

    finally:
        # 不執行：
        # driver.close()
        # driver.quit()
        #
        # Chrome 與最後的 ECRI 分頁會保留。

        print()
        print("=" * 100)
        print("程式執行完成")
        print("Chrome 與 ECRI 分頁將保持開啟")
        print("=" * 100)

        pythoncom.CoUninitialize()


# ==================================================
# 執行
# ==================================================

if __name__ == "__main__":
    main()
