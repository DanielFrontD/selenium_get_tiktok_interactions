from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.common.exceptions import NoSuchElementException, WebDriverException
import time
import random
import openpyxl

def parse_count(text):
    text = text.strip().replace(',', '')
    if 'K' in text:
        return int(float(text.replace('K', '')) * 1000)
    elif 'M' in text:
        return int(float(text.replace('M', '')) * 1_000_000)
    else:
        return int(text) if text.isdigit() else 0

chrome_options = Options()
chrome_options.debugger_address = ""

try:
    driver = webdriver.Chrome(options=chrome_options)
except WebDriverException as e:
    print(f"Error connecting to Chrome: {e}")
    exit(1)

time.sleep(2)

pages = [
    {"url": "", "start": 1, "end": 2},
]

results = []

for page in pages:
    url = page["url"]
    start = page["start"]
    end = page["end"]

    print(f"\n=== Processing page: {url} (Range {start}-{end}) ===")
    driver.get(url)
    time.sleep(3)

    total_likes = 0
    total_comments = 0
    total_saves = 0

    try:
        for i in range(start, end + 1):
            selector = f'column-item-video-container-{i}'
            try:
                element = driver.find_element(By.ID, selector)
                element.click()
                time.sleep(1)

                like_count = driver.find_element(By.CSS_SELECTOR, '[data-e2e="browse-like-count"]').text
                comment_count = driver.find_element(By.CSS_SELECTOR, '[data-e2e="browse-comment-count"]').text
                save_count = driver.find_element(By.CSS_SELECTOR, '[data-e2e="undefined-count"]').text

                likes = parse_count(like_count)
                comments = parse_count(comment_count)
                saves = parse_count(save_count)

                total_likes += likes
                total_comments += comments
                total_saves += saves

                print(f"Video {i}: Likes={likes}, Comments={comments}, Saves={saves}")

                driver.back()
                time.sleep(2)

            except NoSuchElementException:
                print(f"NoSuchElementException: Could not find element with ID {selector}")
            except Exception as e:
                print(f"Error on iteration {i}: {e}")

            time.sleep(random.randint(1, 4))

        total = total_likes + total_comments + total_saves
        results.append([url, f"{start}-{end}", total_likes, total_comments, total_saves, total])

        print(f"\n--- Totals for {url} ---")
        print(f"Likes: {total_likes}, Comments: {total_comments}, Saves: {total_saves}, Total: {total}")


    except Exception as e:
        print(f"Error processing page {url}: {e}")

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "TikTok Results"

ws.append(["Page", "Video Range", "Total Likes", "Total Comments", "Total Saves", "Total"])

for row in results:
    ws.append(row)

file_name = f"tiktok_results_{random.randint(1, 20)}.xlsx"
wb.save(file_name)
print(f"\n✅ Results saved to {file_name}")