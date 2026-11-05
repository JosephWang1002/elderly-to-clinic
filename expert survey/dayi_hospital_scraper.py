# -*- coding: utf-8 -*-
"""
爬取 dayi.org.cn 上苏州地区医院的全部信息，输出为 Excel 文档。
搜索页使用 Selenium（JS 渲染），详情页使用 requests（更快）。
"""

import requests
from bs4 import BeautifulSoup
import pandas as pd
import time
import re
import os
from urllib.parse import urljoin
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.edge.options import Options
from selenium.webdriver.edge.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

BASE_URL = "https://www.dayi.org.cn"
SEARCH_URL = f"https://www.dayi.org.cn/search?keyword=苏州&type=institution"
KEYWORD = "苏州"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8",
}

# 需要提取的字段
FIELDS = [
    "医院名称",
    "成立时间",
    "医院类别",
    "医院等级",
    "医保定点",
    "主管部门",
    "医院地址",
    "联系电话",
    "医院网址",
    "医疗设施",
    "科室设置",
    "特色专科",
    "医疗优势",
    "专家团队",
    "就医指南",
]


def create_driver():
    """创建 headless Edge 浏览器"""
    options = Options()
    options.add_argument("--headless=new")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--disable-gpu")
    options.add_argument("--window-size=1920,1080")
    options.add_argument(f"user-agent={HEADERS['User-Agent']}")
    options.add_argument("--lang=zh-CN")
    prefs = {"profile.managed_default_content_settings.images": 2}
    options.add_experimental_option("prefs", prefs)

    # 查找本地 msedgedriver
    driver_dir = os.path.dirname(os.path.abspath(__file__))
    driver_path = os.path.join(driver_dir, "msedgedriver.exe")
    
    if not os.path.exists(driver_path):
        # 从国内镜像自动下载
        download_edgedriver(driver_dir, driver_path)
    
    service = Service(executable_path=driver_path)
    driver = webdriver.Edge(options=options, service=service)
    return driver


def download_edgedriver(save_dir, save_path):
    """从 npmmirror 国内镜像下载匹配当前 Edge 版本的 WebDriver"""
    import subprocess, zipfile, io
    
    print("正在自动下载 Edge WebDriver（国内镜像）...")
    
    # 获取 Edge 版本
    try:
        result = subprocess.run(
            ['powershell', '-Command',
             '(Get-ItemProperty "HKLM:\\SOFTWARE\\WOW6432Node\\Microsoft\\Edge").Version'],
            capture_output=True, text=True, timeout=10
        )
        edge_version = result.stdout.strip()
        if not edge_version:
            result = subprocess.run(
                ['powershell', '-Command',
                 '(Get-ItemProperty "HKLM:\\SOFTWARE\\Microsoft\\Edge").Version'],
                capture_output=True, text=True, timeout=10
            )
            edge_version = result.stdout.strip()
    except Exception:
        edge_version = ""
    
    if not edge_version:
        raise RuntimeError("无法获取 Edge 版本，请手动下载 msedgedriver.exe 放到脚本同目录")
    
    print(f"  检测到 Edge 版本: {edge_version}")
    
    # 从 npmmirror 下载
    mirror_url = f"https://registry.npmmirror.com/-/binary/edgedriver/{edge_version}/edgedriver_win64.zip"
    print(f"  下载地址: {mirror_url}")
    
    resp = requests.get(mirror_url, headers=HEADERS, timeout=60)
    if resp.status_code != 200:
        # 尝试只匹配大版本号
        major_ver = edge_version.split('.')[0]
        list_url = f"https://registry.npmmirror.com/-/binary/edgedriver/"
        print(f"  精确版本未找到，尝试搜索大版本 {major_ver}...")
        resp2 = requests.get(list_url, headers=HEADERS, timeout=30)
        # 简单回退：提示用户手动下载
        raise RuntimeError(
            f"自动下载失败，请手动操作:\n"
            f"  1. 打开 Edge → 地址栏输入 edge://settings/help 查看完整版本号\n"
            f"  2. 访问 https://registry.npmmirror.com/binary.html?path=edgedriver/\n"
            f"  3. 找到匹配版本 → 下载 edgedriver_win64.zip\n"
            f"  4. 解压后把 msedgedriver.exe 放到: {save_dir}"
        )
    
    with zipfile.ZipFile(io.BytesIO(resp.content)) as zf:
        zf.extractall(save_dir)
    
    print(f"  已下载到: {save_path}")


def get_all_hospital_links(driver):
    """使用 Selenium 从搜索结果获取所有医院链接（处理分页）"""
    all_links = []
    
    driver.get(SEARCH_URL)
    time.sleep(3)  # 等待 JS 渲染
    
    page = 1
    while True:
        print(f"正在解析搜索结果第 {page} 页...")
        
        # 等待页面加载
        try:
            WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, "a[href*='/hospital/']"))
            )
        except:
            print("  等待超时，尝试继续...")
        
        # 获取当前页所有医院链接
        soup = BeautifulSoup(driver.page_source, "html.parser")
        page_links = []
        for a in soup.find_all("a", href=True):
            href = a["href"]
            if re.search(r"/hospital/\d+\.html", href):
                full_url = urljoin(BASE_URL, href)
                if full_url not in page_links:
                    page_links.append(full_url)
        
        print(f"  找到 {len(page_links)} 个医院链接")
        all_links.extend(page_links)
        
        # 查找下一页按钮
        try:
            # 尝试点击"下一页"或页码链接
            next_links = driver.find_elements(By.XPATH, "//a[contains(text(), '下一页') or contains(text(), '下一頁')]")
            if next_links:
                # 检查下一页是否可点击（非 disabled）
                next_link = next_links[0]
                if next_link.is_enabled() and next_link.is_displayed():
                    print(f"  点击下一页...")
                    driver.execute_script("arguments[0].click();", next_link)
                    time.sleep(3)
                    page += 1
                    continue
            
            # 如果没有"下一页"文字，尝试找分页中的下一页链接
            page_links_elems = driver.find_elements(By.CSS_SELECTOR, ".pagination a, .page-link, .page-item a")
            found_next = False
            for elem in page_links_elems:
                text = elem.text.strip()
                href = elem.get_attribute("href") or ""
                if text in ("下一页", "›", "»", ">", "next") or "search/" in href:
                    current_page_links = set(link for link in all_links)
                    driver.execute_script("arguments[0].click();", elem)
                    time.sleep(3)
                    page += 1
                    # 检查是否获取到新链接
                    new_soup = BeautifulSoup(driver.page_source, "html.parser")
                    new_page_links = []
                    for a in new_soup.find_all("a", href=True):
                        href = a["href"]
                        if re.search(r"/hospital/\d+\.html", href):
                            new_page_links.append(urljoin(BASE_URL, href))
                    if len(new_page_links) > 0 and set(new_page_links) != current_page_links:
                        found_next = True
                        break
                    else:
                        # 可能翻到同一页了，回溯
                        driver.back()
                        time.sleep(2)
            
            if found_next:
                continue
            
            # 尝试页码数字链接
            page_num_elems = driver.find_elements(By.XPATH, f"//a[text()='{page + 1}']")
            if page_num_elems:
                driver.execute_script("arguments[0].click();", page_num_elems[0])
                time.sleep(3)
                page += 1
                continue
                
        except Exception as e:
            print(f"  翻页异常: {e}")
        
        # 没有下一页了
        break
    
    # 去重
    all_links = list(dict.fromkeys(all_links))
    print(f"\n共获取到 {len(all_links)} 个医院链接")
    return all_links


def extract_hospital_info(html, url):
    """从医院详情页 HTML 提取所有字段信息"""
    soup = BeautifulSoup(html, "html.parser")
    info = {field: "" for field in FIELDS}
    
    full_text = soup.get_text(separator="\n")
    lines = [line.strip() for line in full_text.split("\n") if line.strip()]
    
    # 获取医院名称（从 h1 标签）
    h1 = soup.find("h1")
    if h1:
        info["医院名称"] = h1.get_text(strip=True)
    
    # ===== 提取基本信息（从页面文本中按标签-值对匹配）=====
    label_map = {
        "医院名称": "医院名称",
        "成立时间": "成立时间",
        "医院类别": "医院类别",
        "医院等级": "医院等级",
        "医保": "医保定点",
        "主管部门": "主管部门",
        "医院地址": "医院地址",
        "联系电话": "联系电话",
        "医院网址": "医院网址",
    }
    
    for i, line in enumerate(lines):
        for label, field in label_map.items():
            cleaned_label = re.sub(r'\s+', '', label)
            cleaned_line = re.sub(r'\s+', '', line)
            
            if cleaned_label in cleaned_line:
                if "：" in line:
                    value = line.split("：", 1)[-1].strip()
                elif ":" in line:
                    value = line.split(":", 1)[-1].strip()
                else:
                    # 标签和值可能分两行
                    if i + 1 < len(lines):
                        value = lines[i + 1].strip()
                    else:
                        continue
                
                # 过滤掉无意义的值
                if value and value != label and value != cleaned_label:
                    info[field] = value
    
    # 手机官网作为医院网址的补充
    if not info["医院网址"]:
        for i, line in enumerate(lines):
            if re.sub(r'\s+', '', '手机官网') in re.sub(r'\s+', '', line):
                if "：" in line:
                    info["医院网址"] = line.split("：", 1)[-1].strip()
                elif i + 1 < len(lines):
                    info["医院网址"] = lines[i + 1].strip()
    
    # ===== 提取医疗设施 =====
    facility_section = None
    for heading in soup.find_all(["h3", "h4", "strong", "b"]):
        if "医疗设施" in heading.get_text():
            facility_section = heading.find_parent(["div", "section", "p"])
            break
    
    if facility_section:
        text = facility_section.get_text(separator=" ", strip=True)
        text = re.sub(r'\s*医疗设施\s*', '', text)
        if text and len(text) > 5:
            info["医疗设施"] = text
    
    if not info["医疗设施"]:
        # 在全文搜索
        m = re.search(r'医疗设施[：:]\s*(.+?)(?=\n\s*(?:[一二三四五六七八九十]+[、.]|\n\n|临床|科室|特色|医疗优势|专家|就医|$))', full_text, re.DOTALL)
        if m:
            text = m.group(1).strip()
            if len(text) > 5:
                info["医疗设施"] = text.replace('\n', ' ')
    
    # ===== 提取科室设置 =====
    for heading in soup.find_all(["h3", "h4", "strong", "b"]):
        if "科室设置" in heading.get_text():
            parent = heading.find_parent(["div", "section", "p"])
            if parent:
                text = parent.get_text(separator=" ", strip=True)
                text = re.sub(r'\s*科室设置\s*', '', text)
                if text and len(text) > 10:
                    info["科室设置"] = text
                    break
    
    if not info["科室设置"]:
        m = re.search(r'科室设置[：:]\s*(.+?)(?=\n\s*(?:[一二三四五六七八九十]+[、.]|\n\n|特色|医疗优势|专家|就医|$))', full_text, re.DOTALL)
        if m:
            text = m.group(1).strip()
            if len(text) > 10:
                info["科室设置"] = text.replace('\n', ' ')
    
    # ===== 提取特色专科 =====
    for heading in soup.find_all(["h3", "h4", "strong", "b"]):
        if "特色专科" in heading.get_text():
            parent = heading.find_parent(["div", "section", "p"])
            if parent:
                text = parent.get_text(separator=" ", strip=True)
                text = re.sub(r'\s*特色专科\s*', '', text)
                if text and len(text) > 5:
                    info["特色专科"] = text
                    break
    
    if not info["特色专科"]:
        m = re.search(r'特色专科[：:]\s*(.+?)(?=\n\s*(?:[一二三四五六七八九十]+[、.]|\n\n|医疗优势|专家|就医|$))', full_text, re.DOTALL)
        if m:
            text = m.group(1).strip()
            if len(text) > 5:
                info["特色专科"] = text.replace('\n', ' ')
    
    # ===== 提取医疗优势 =====
    for heading in soup.find_all(["h3", "h4", "strong", "b"]):
        if "医疗优势" in heading.get_text():
            parent = heading.find_parent(["div", "section", "p"])
            if parent:
                text = parent.get_text(separator=" ", strip=True)
                text = re.sub(r'\s*医疗优势\s*', '', text)
                if text and len(text) > 5:
                    info["医疗优势"] = text
                    break
    
    if not info["医疗优势"]:
        m = re.search(r'医疗优势[：:]\s*(.+?)(?=\n\s*(?:[一二三四五六七八九十]+[、.]|\n\n|专家|就医|$))', full_text, re.DOTALL)
        if m:
            text = m.group(1).strip()
            if len(text) > 5:
                info["医疗优势"] = text.replace('\n', ' ')
    
    # ===== 提取专家团队 =====
    # 先尝试结构化提取（姓名/职务/诊治范围）
    name_matches = re.findall(r'姓名[：:]\s*(.+?)(?=\n)', full_text)
    title_matches = re.findall(r'职务与职称[：:]\s*(.+?)(?=\n)', full_text)
    scope_matches = re.findall(r'诊治范围[：:]\s*(.+?)(?=\n)', full_text)
    
    if name_matches:
        experts = []
        for j in range(len(name_matches)):
            parts = [f"姓名: {name_matches[j].strip()}"]
            if j < len(title_matches):
                parts.append(f"职务: {title_matches[j].strip()}")
            if j < len(scope_matches):
                parts.append(f"诊治: {scope_matches[j].strip()}")
            experts.append(" | ".join(parts))
        info["专家团队"] = "\n".join(experts)
    
    # ===== 提取就医指南 =====
    for heading in soup.find_all(["h3", "h4", "strong", "b"]):
        if "就医指南" in heading.get_text():
            parent = heading.find_parent(["div", "section", "p"])
            if parent:
                text = parent.get_text(separator=" ", strip=True)
                text = re.sub(r'\s*就医指南\s*', '', text)
                if text and len(text) > 5:
                    info["就医指南"] = text
                    break
    
    if not info["就医指南"]:
        m = re.search(r'就医指南[：:]\s*(.+?)(?=\n\s*(?:[一二三四五六七八九十]+[、.]|\n\n|$))', full_text, re.DOTALL)
        if m:
            text = m.group(1).strip()
            if len(text) > 5:
                info["就医指南"] = text.replace('\n', ' ')
    
    return info


def scrape_all_hospitals():
    """主爬取逻辑"""
    # 1. 用 Selenium 获取所有医院链接
    print("=" * 60)
    print("第一步: 使用浏览器获取搜索结果的医院链接...")
    print("=" * 60)
    
    driver = create_driver()
    try:
        all_links = get_all_hospital_links(driver)
    finally:
        driver.quit()
    
    if not all_links:
        print("\n未获取到任何医院链接，退出。")
        return []
    
    # 2. 用 requests 爬取每个医院详情
    print(f"\n{'=' * 60}")
    print(f"第二步: 爬取 {len(all_links)} 家医院详情...")
    print("=" * 60)
    
    session = requests.Session()
    session.headers.update(HEADERS)
    
    results = []
    for idx, link in enumerate(all_links, 1):
        print(f"\n[{idx}/{len(all_links)}] {link}")
        
        try:
            resp = session.get(link, timeout=15)
            resp.encoding = "utf-8"
            info = extract_hospital_info(resp.text, link)
            info["来源链接"] = link
            results.append(info)
            
            name = info.get("医院名称", "未知") or "未知"
            level = info.get("医院等级", "未知") or "未知"
            print(f"  ✓ {name} ({level})")
        except Exception as e:
            print(f"  ✗ 失败: {e}")
        
        time.sleep(2)
    
    return results


def save_to_excel(results, filename="苏州医院信息.xlsx"):
    """保存结果到 Excel"""
    if not results:
        print("没有数据可保存！")
        return None
    
    df = pd.DataFrame(results)
    cols = [c for c in FIELDS if c in df.columns] + ["来源链接"]
    df = df[cols]
    
    output_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), filename)
    df.to_excel(output_path, index=False, engine="openpyxl")
    
    print(f"\n{'=' * 60}")
    print(f"爬取完成！共获取 {len(results)} 家医院信息")
    print(f"文件已保存至: {output_path}")
    print(f"{'=' * 60}")
    
    # 打印摘要
    print("\n摘要:")
    for _, row in df.iterrows():
        name = row.get("医院名称", "") or "未知"
        level = row.get("医院等级", "") or "-"
        addr = row.get("医院地址", "") or "-"
        print(f"  - {name} | {level} | {addr}")
    
    return output_path


if __name__ == "__main__":
    hospitals = scrape_all_hospitals()
    save_to_excel(hospitals)
