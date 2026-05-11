#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import os
import time
import random
import platform
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.edge.options import Options
from selenium.common.exceptions import NoSuchElementException
from openpyxl import load_workbook, Workbook

SYSTEM = platform.system()
BASE_DIR = os.getcwd()
input_file = os.path.join(BASE_DIR, "小红书链接合集.xlsx")
output_file = os.path.join(BASE_DIR, "小红书评论爬取结果.xlsx")

def open_browser():
    edge_options = Options()
    edge_options.add_argument("--start-maximized")
    edge_options.add_argument("--disable-blink-features=AutomationControlled")
    edge_options.add_argument("--disable-gpu")
    edge_options.add_argument("--no-sandbox")
    edge_options.add_argument("--disable-dev-shm-usage")
    edge_options.add_experimental_option("excludeSwitches", ["enable-automation"])
    edge_options.add_experimental_option('useAutomationExtension', False)
    
    driver = webdriver.Edge(options=edge_options)
    driver.execute_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")
    return driver

def scroll_without_pyautogui(driver):
    last_height = driver.execute_script("return document.body.scrollHeight")
    
    while True:
        driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
        time.sleep(random.uniform(1, 2))
        
        try:
            end_el = driver.find_element(By.CSS_SELECTOR, "div.end-container")
            if "THE END" in end_el.text:
                break
        except NoSuchElementException:
            pass
        
        new_height = driver.execute_script("return document.body.scrollHeight")
        if new_height == last_height:
            driver.execute_script("window.scrollTo(0, document.body.scrollHeight - 200);")
            time.sleep(1)
            new_height = driver.execute_script("return document.body.scrollHeight")
            if new_height == last_height:
                break
        last_height = new_height

def get_links():
    wb = load_workbook(input_file)
    ws = wb.active
    urls = []
    for row in range(2, ws.max_row + 1):
        val = ws[f"A{row}"].value
        if val:
            val = str(val).strip()
            if val.startswith("http"):
                urls.append(val)
    return urls

def get_content(driver):
    try:
        text_elements = driver.find_elements(By.CSS_SELECTOR, "div#detail-desc.desc span.note-text")
        texts = [el.text.strip() for el in text_elements if el.text.strip()]
        return "\n".join(texts)
    except:
        return ""

def get_tags(driver):
    tags = []
    try:
        elements = driver.find_elements(By.CSS_SELECTOR, "a#hash-tag.tag")
        for e in elements:
            t = e.text.strip()
            if t:
                tags.append(t)
    except:
        pass
    return tags

def expand_all_replies(driver):
    for _ in range(10):
        btns = driver.find_elements(By.CSS_SELECTOR, "div.show-more")
        if not btns:
            break
        for b in btns:
            try:
                driver.execute_script("arguments[0].scrollIntoView({block:'center'});", b)
                time.sleep(0.2)
                driver.execute_script("arguments[0].click();", b)
                time.sleep(random.uniform(0.7, 1.2))
            except:
                continue

def get_all_comment_text(driver):
    all_text = []
    items = driver.find_elements(By.CSS_SELECTOR, "div.comment-item")
    for item in items:
        try:
            txt = item.find_element(By.CSS_SELECTOR, "div.content span.note-text").text.strip()
            if txt:
                all_text.append(txt)
        except:
            continue
    return all_text

def save_excel(data):
    wb = Workbook()
    ws = wb.active
    ws.title = "结果"
    ws["A1"] = "笔记链接"
    ws["B1"] = "文案"
    ws["C1"] = "话题词"
    ws["D1"] = "全部评论(+-+分隔)"

    row = 2
    for d in data:
        ws.cell(row, 1, d["url"])
        ws.cell(row, 2, d["content"])
        ws.cell(row, 3, "，".join(d["tags"]))
        ws.cell(row, 4, "+-+".join(d["all_comments"]))
        row += 1
    wb.save(output_file)

print(f"===== 小红书评论采集器 =====")
print(f"当前系统: {SYSTEM}")

driver = open_browser()
driver.get("https://www.xiaoshongshu.com")
print("\n请手动登录小红书账号，登录完成后按回车继续...")
input()

urls = get_links()
total = len(urls)
print(f"\n读取到 {total} 条链接")
result = []

for idx, url in enumerate(urls, 1):
    print(f"\n[{idx}/{total}] 处理: {url[:50]}...")
    try:
        driver.get(url)
        time.sleep(random.uniform(3, 5))
        
        content = get_content(driver)
        tags = get_tags(driver)
        
        print("  → 滚动加载评论...")
        scroll_without_pyautogui(driver)
        
        print("  → 展开回复...")
        expand_all_replies(driver)
        time.sleep(1)
        
        all_comments = get_all_comment_text(driver)
        result.append({
            "url": url,
            "content": content,
            "tags": tags,
            "all_comments": all_comments
        })
        print(f"  ✅ 成功 | 评论数: {len(all_comments)}")
        
    except Exception as e:
        result.append({"url": url, "content": "", "tags": [], "all_comments": []})
        print(f"  ❌ 失败: {str(e)[:100]}")

    if idx % 10 == 0:
        print("  ⏸️ 休息5秒...")
        time.sleep(5)

driver.quit()
save_excel(result)
print(f"\n🎉 完成！结果: {output_file}")
input("按回车键退出...")