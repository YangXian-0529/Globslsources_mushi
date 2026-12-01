# 用ucChrome
# 將資料寫入excel
import undetected_chromedriver as uc  # 替代 selenium 的 webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.common.action_chains import ActionChains
from bs4 import BeautifulSoup
import time
import random #滾動頁面
import pandas as pd
import datetime
import tkinter as tk
from tkinter import filedialog

# 檢查輸入
def get_input(prompt, allow_blank=False, must_digit=False):
        """
        統一輸入驗證函式
        prompt      : 提示文字
        allow_blank : 是否允許空白 (預設 False)
        must_digit  : 是否必須為數字 (預設 False)
        """
        while True:
            user_input = input(prompt).strip()

            # 檢查空白
            if not allow_blank and not user_input:
                print("❌ 不能空白，請重新輸入！")
                continue

            # 檢查是否為數字
            if must_digit and not user_input.isdigit():
                print("❌ 必須輸入數字，請重新輸入！")
                continue
            return user_input
        
# 平滑滾動，模擬人類行為
def smooth_scroll_to_bottom(driver, duration=5):
    """
    平滑滾動到頁面底部
    driver   : selenium/uc 的 driver
    duration : 總滾動時間（秒），建議 3~8 秒
    """
    print("❌請勿操作電腦 頁面將滾動到底部")
    
    # 抓取總高度
    total_height = driver.execute_script("return document.body.scrollHeight")
    # 視窗高度（用來判斷滾到哪）
    viewport_height = driver.execute_script("return window.innerHeight")

    # 每次滾動的步數（越多越平滑）
    steps = 100
    step_time = duration / steps
    current_pos = 0

    for i in range(steps):
        # 計算要滾到的位置
        current_pos = int((i + 1) / steps * (total_height*0.95))
        driver.execute_script(f"window.scrollTo(0, {current_pos});")
            
        # 模擬真實使用者停頓（帶一點隨機性）
        time.sleep(step_time + random.uniform(-0.02, 0.05))

    # 確保真的到底部（有時候會差一點）
    #driver.execute_script("window.scrollTo(0, document.body.scrollHeight)")
    time.sleep(1)
    print("✅ 已滾動到頁面底部")


# 日期
today = datetime.date.today()

# 啟動 uc.Chrome (自動隱藏 webdriver 特徵)
options = uc.ChromeOptions()
options.add_argument("--start-maximized")   # 最大化視窗
options.add_argument("--disable-blink-features=AutomationControlled")

driver = uc.Chrome(options=options)

# 進入 GlobalSources 首頁
driver.get("https://www.globalsources.com/")

# 等頁面載入
time.sleep(5)

while True:
    a = "✅ 請在剛剛打開的 Chrome 中手動輸入想搜尋的商品，並完全載入頁面後再按 Enter 鍵繼續...\n"
    input(a)

     # 呼叫滾動函式
    #smooth_scroll_to_bottom(driver, duration=6)

    # 抓 HTML
    html = driver.page_source
    soup = BeautifulSoup(html, "html.parser")

    # 開始抓資料
    product_list = soup.select("div.search-list ul li")
        
    # 使用者輸入
    filename_keyword = get_input("請輸入商品類別:").strip().lower()
    tanto = get_input("產品擔當是:").capitalize()
    pages = get_input("請輸入當前所爬的頁數:", must_digit=True).strip()

    # 爬到資料的槽
    data = []

    print(f"共找到 {len(product_list)} 個商品")
    for item in product_list:
        
        date = item.select_one("span.time:has(i.ic_float_schedule)")
        booth = item.select_one("span.time:has(i.ic_address1)")
        company_name = item.select_one("div.name.o2o-name > div")

        # 找 li 直接子 a 標籤
        link_tag = item.select_one("a")
        company_url = link_tag['href'].strip() if link_tag and link_tag.has_attr('href') else "無資料"
        
        date_text = date.get_text(" ", strip=True) if date else "無資料"

        booth_text = (
        booth.get_text(" ", strip=True).replace("Booth:", "").strip()
        if booth else "無資料"
        )
        
        print("公司名稱:", company_name.text.strip() if company_name else "無資料")
        print(f"公司網址: {company_url}")
        print(f"參展日期: {date_text}")
        print(f"攤位號碼: {booth_text}")
        print()

        data.append({
            "產品類別": filename_keyword,
            "公司名稱": company_name.text.strip() if company_name else "無資料",
            "公司網址": company_url,
            "參展日期": date_text,
            "攤位號碼": booth_text,
            "產品擔當": tanto,
        })

    # 轉換成 DataFrame
    df = pd.DataFrame(data)

    # 將「公司網址」欄改為 Excel 超連結公式
    def to_hyperlink(url):
        if url != "無資料":
            return f'=HYPERLINK("{url}", "點我")'
        else:
            return url
    df["公司網址"] = df["公司網址"].apply(to_hyperlink)

    # 讓使用者選擇存檔位置
    root = tk.Tk()
    root.withdraw()
    save_path = filedialog.asksaveasfilename(
        defaultextension=".xlsx",
        filetypes=[("Excel files", "*.xlsx")],
        initialfile=f"{tanto}_{filename_keyword}_第{pages}頁攤位表_{today}.xlsx",
        title="選擇儲存位置"
    )

    if save_path:
        df.to_excel(save_path, index=False)
        print(f"✅ Excel 已儲存到 {save_path}")
    else:
        print("❌ 使用者取消存檔")

    # 是否繼續
    choice = input("\n按 Enter 重新執行，結束程式請直接關閉視窗：").strip().lower()
    if choice == "esc":
        break

driver.quit()