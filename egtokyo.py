from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import NoSuchElementException, TimeoutException # 追加
import time
import os
import re
import openpyxl
from openpyxl.styles import Font
import random # 追加

filename = "./eguide.xlsx"
url_base = "https://www.engineersguide.jp/joblist/?job=10-11-12-13-15-16&area_no=13"
loc = ["東京都"]

if not os.path.exists(filename):
    openpyxl.Workbook().save(filename)

wb = openpyxl.load_workbook(filename)
sheet_list = wb.sheetnames

options = Options()
options.add_experimental_option("excludeSwitches", ["enable-logging"])
options.add_argument("user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36") 
options.add_argument("window-size=1920,1080") # 画面サイズ指定で安定性向上
driver = webdriver.Chrome(options=options)

for l in loc:
    if l not in sheet_list:
        wb.create_sheet(title=l)
        sheet = wb[l]
        headers = ["求人タイトル", "給与", "勤務地", "仕事内容", "必要なスキル", "勤務時間", "契約期間", "派遣先", "URL"]
        sheet.append(headers)
        for cell in sheet[1]:
            cell.font = Font(bold=True)
    sheet = wb[l]

    # ★ページ数ループを削除し、一括処理に変更★
    try:
        driver.get(url_base)
        print(f"✅ 一覧ページアクセス成功: {url_base}")
        
        # 💡 ランダム待機でボット判定を回避
        time.sleep(random.uniform(3.0, 5.0)) 

        # -----------------------------------------------------------------
        # 1. 「もっと見る」ボタンの処理
        # -----------------------------------------------------------------
        wait_long = WebDriverWait(driver, 15)
        
        while True:
            try:
                # ページ最下部までスクロールして新しい要素を読み込む
                driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
                time.sleep(random.uniform(1.0, 2.0)) # スクロール後の読み込み待機

                # もっと見るボタンが表示されるまで待機し、要素を取得
                plus_button = wait_long.until(
                    EC.element_to_be_clickable((By.ID, "plusList"))
                )
                
                # クリックしてリストを拡張
                plus_button.click()
                print("▶️ 「もっと見る」ボタンをクリックしました。")
                time.sleep(random.uniform(3.0, 5.0)) # コンテンツの読み込み待機

            except TimeoutException:
                # ボタンが表示されなくなったら（全て表示したら）、ループを抜ける
                print("🏁 全ての求人情報を読み込みました。")
                break
            except NoSuchElementException:
                # ボタン自体が見つからなかったら、ループを抜ける
                print("🏁 「もっと見る」ボタンが見つかりません。")
                break
            except Exception as e:
                # その他のエラー（クリック失敗など）
                print(f"⚠️ 「もっと見る」クリック中にエラー: {e}")
                break

        # -----------------------------------------------------------------
        # 2. 全求人URLの取得
        # -----------------------------------------------------------------
        articles = driver.find_elements(By.CLASS_NAME, "rec_item")
        urls = [a.find_element(By.CSS_SELECTOR, "a.touch_start.joblist").get_attribute("href") for a in articles]
        print(f"取得したURL数: {len(urls)}")
        
        # -----------------------------------------------------------------
        # 3. 詳細ページのデータ取得
        # -----------------------------------------------------------------
        for url in urls:
            try:
                driver.get(url)
                print(f"求人URL: {url}")
                
                # 💡 詳細ページへのアクセス後、ランダム待機を挟む
                time.sleep(random.uniform(2.5, 4.0)) 

                wait = WebDriverWait(driver, 10)
                
                # ページタイトル (h2) が表示されるまで待機
                page_title_element = wait.until(
                    EC.presence_of_element_located((By.CSS_SELECTOR, "h2.job_info_ttl"))
                )
                page_title = page_title_element.text.strip()

                # テーブル要素を取得（データはテーブル内の th/td にあると想定）
                # 💡 テーブル全体を待機対象にする
                detail_table = wait.until(
                    EC.presence_of_element_located((By.CSS_SELECTOR, "table.desp_table"))
                )
                
                # 初期化
                salary = area = job_desc = qualification = working_hours = contract_period = dispatch_location = ""

                # <tr>要素ではなく、テーブル全体から th/td のペアを探す
                # 💡 テーブル内の全ての<tr>要素を取得
                tr_elems = detail_table.find_elements(By.TAG_NAME, "tr")

                for tr in tr_elems:
                    try:
                        # <th>（見出し）と <td>（内容）をセットで取得する
                        heading = tr.find_element(By.TAG_NAME, "th").text.strip()
                        content_text = tr.find_element(By.TAG_NAME, "td").text.strip()
                        # 連続するスペース、改行を一つのスペースに置換
                        content_text = re.sub(r'\s+', ' ', content_text)

                        if "給与" in heading:
                            salary = content_text
                        elif "勤務地" in heading:
                            area = content_text
                        elif "仕事内容" in heading:
                            job_desc = content_text
                        elif "必要なスキル" in heading:
                            qualification = content_text
                        elif "勤務時間" in heading:
                            working_hours = content_text
                        elif "契約期間" in heading:
                            contract_period = content_text
                        elif "派遣先" in heading:
                            dispatch_location = content_text

                    except NoSuchElementException:
                        # th/td が揃っていない行はスキップ
                        continue
                    except Exception as e:
                        # その他の要素取得エラー
                        print(f"⚠️ テーブル行取得エラー: {e}")
                        continue

                row_data = [page_title, salary, area, job_desc, qualification, working_hours, contract_period, dispatch_location, url]
                sheet.append(row_data)

            except Exception as e:
                print(f"❌ 詳細取得エラー: {url} - {e}")
                continue

        wb.save(filename)
        print(f"✅ {l}: 全求人情報完了")

    except Exception as e:
        print(f"⚠️ 一覧ページまたは処理全体でエラー: {e}")

driver.quit()