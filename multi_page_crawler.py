#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
多页面IROS 2025会议爬虫
爬取三个组织格式相同的网站，分别保存为不同的文件
"""

import requests
from bs4 import BeautifulSoup
import pandas as pd
import re
import time
import os

class MultiPageIROSCrawler:
    def __init__(self):
        self.session = requests.Session()
        self.session.headers.update({
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36'
        })
        
    def fetch_page(self, url):
        """获取网页内容"""
        try:
            response = self.session.get(url, timeout=15)
            response.raise_for_status()
            return response.text
        except requests.RequestException as e:
            print(f"获取页面失败: {e}")
            return None
    
    def parse_conference_schedule(self, html_content, page_num):
        """解析会议日程"""
        soup = BeautifulSoup(html_content, 'html.parser')
        conference_data = []
        
        print(f"开始解析第{page_num}页会议日程...")
        
        # 获取所有文本
        all_text = soup.get_text()
        
        # 查找所有论文条目
        paper_pattern = r'(\d{1,2}:\d{2}-\d{1,2}:\d{2}),\s*Paper\s+([A-Za-z]+\d+\.\d+)\s+(.+?)(?=\d{1,2}:\d{2}-\d{1,2}:\d{2}, Paper|Keywords:|$)'
        papers = re.findall(paper_pattern, all_text, re.DOTALL)
        
        print(f"第{page_num}页找到 {len(papers)} 个论文条目")
        
        # 处理每个论文条目
        for time_range, paper_id, paper_content in papers:
            paper_info = self.parse_paper_content_accurately(paper_content, paper_id, time_range, page_num)
            if paper_info:
                conference_data.append(paper_info)
        
        return conference_data
    
    def parse_paper_content_accurately(self, content, paper_id, time_range, page_num):
        """精确解析论文内容"""
        # 清理内容
        content = content.strip()
        
        # 提取标题 (第一个大写字母开头的长文本，直到双换行符)
        title_match = re.search(r'^([A-Z][^\n]{10,300}?)(?=\n\n|\n[A-Z][a-z]+,\s+[A-Z])', content)
        if not title_match:
            return None
            
        title = title_match.group(1).strip()
        
        # 提取作者和研究单位部分 (在标题之后，关键词之前)
        authors_content = content[len(title):].strip()
        if 'Keywords:' in authors_content:
            authors_content = authors_content.split('Keywords:')[0].strip()
        
        # 精确解析作者和研究单位
        authors_info = self.extract_authors_and_affiliations_accurately(authors_content)
        
        # 提取关键词
        keywords_match = re.search(r'Keywords:(.+)', content)
        keywords = keywords_match.group(1).strip() if keywords_match else ""
        
        # 构建记录
        record = {
            'page': page_num,
            'paper_id': paper_id,
            'time_range': time_range,
            'paper_title': title,
            'first_author': authors_info.get('first_author', ''),
            'last_author': authors_info.get('last_author', ''),
            'all_authors': authors_info.get('all_authors', ''),
            'author_affiliation_pairs': authors_info.get('author_affiliation_pairs', ''),
            'affiliations': authors_info.get('affiliations', ''),
            'keywords': keywords
        }
        
        return record
    
    def extract_authors_and_affiliations_accurately(self, content):
        """精确提取作者和研究单位信息"""
        result = {
            'first_author': '',
            'last_author': '',
            'all_authors': '',
            'author_affiliation_pairs': '',
            'affiliations': ''
        }
        
        # 按行分割内容
        lines = [line.strip() for line in content.split('\n') if line.strip()]
        
        authors = []
        affiliations = []
        author_affiliation_pairs = []
        
        for line in lines:
            # 跳过空行和可能的关键词行
            if not line or line.startswith('Keywords:'):
                continue
                
            # 匹配 "姓氏, 名字单位" 的模式
            # 例如: "Dalal, MurtazaCarnegie Mellon University"
            author_match = re.match(r'^([A-Z][a-z]+),\s+([A-Z][a-z]+)([A-Z].+)$', line)
            if author_match:
                last_name = author_match.group(1)
                first_name = author_match.group(2)
                affiliation = author_match.group(3).strip()
                
                author_name = f"{last_name}, {first_name}"
                authors.append(author_name)
                affiliations.append(affiliation)
                author_affiliation_pairs.append(f"{author_name} - {affiliation}")
        
        # 处理结果
        if authors:
            result['all_authors'] = '; '.join(authors)
            result['first_author'] = authors[0]
            result['last_author'] = authors[-1] if len(authors) > 1 else authors[0]
            result['author_affiliation_pairs'] = ' | '.join(author_affiliation_pairs)
            result['affiliations'] = '; '.join(list(set(affiliations)))  # 去重
        
        return result
    
    def save_page_results(self, data, page_num):
        """保存单页结果到文件"""
        if not data:
            print(f"第{page_num}页没有数据可保存")
            return False
        
        df = pd.DataFrame(data)
        
        # 重新排列列的顺序
        columns_order = [
            'page', 'paper_id', 'time_range', 'paper_title', 'first_author', 'last_author',
            'all_authors', 'author_affiliation_pairs', 'affiliations', 'keywords'
        ]
        
        # 只保留存在的列
        existing_columns = [col for col in columns_order if col in df.columns]
        df = df[existing_columns]
        
        # 清理数据中的非法字符
        for col in df.columns:
            if df[col].dtype == 'object':
                df[col] = df[col].astype(str).str.replace(r'[\x00-\x1f\x7f-\x9f]', '', regex=True)
        
        # 保存为Excel
        excel_filename = f"iros2025_page{page_num}_schedule.xlsx"
        df.to_excel(excel_filename, index=False, engine='openpyxl')
        print(f"第{page_num}页数据已保存到 {excel_filename}")
        
        # 保存为CSV
        csv_filename = f"iros2025_page{page_num}_schedule.csv"
        df.to_csv(csv_filename, index=False, encoding='utf-8-sig')
        print(f"第{page_num}页数据已保存到 {csv_filename}")
        
        return True
    
    def create_combined_schedule(self, all_data):
        """创建合并的日程表"""
        if not all_data:
            print("没有数据可合并")
            return False
        
        # 合并所有数据
        combined_data = []
        for page_data in all_data.values():
            combined_data.extend(page_data)
        
        df = pd.DataFrame(combined_data)
        
        # 重新排列列的顺序
        columns_order = [
            'page', 'paper_id', 'time_range', 'paper_title', 'first_author', 'last_author',
            'all_authors', 'author_affiliation_pairs', 'affiliations', 'keywords'
        ]
        
        # 只保留存在的列
        existing_columns = [col for col in columns_order if col in df.columns]
        df = df[existing_columns]
        
        # 清理数据中的非法字符
        for col in df.columns:
            if df[col].dtype == 'object':
                df[col] = df[col].astype(str).str.replace(r'[\x00-\x1f\x7f-\x9f]', '', regex=True)
        
        # 保存为Excel
        excel_filename = "iros2025_combined_schedule.xlsx"
        df.to_excel(excel_filename, index=False, engine='openpyxl')
        print(f"合并数据已保存到 {excel_filename}")
        
        # 保存为CSV
        csv_filename = "iros2025_combined_schedule.csv"
        df.to_csv(csv_filename, index=False, encoding='utf-8-sig')
        print(f"合并数据已保存到 {csv_filename}")
        
        return True
    
    def crawl_all_pages(self):
        """爬取所有页面"""
        urls = {
            1: "https://ras.papercept.net/conferences/conferences/IROS25/program/IROS25_ContentListWeb_1.html",
            2: "https://ras.papercept.net/conferences/conferences/IROS25/program/IROS25_ContentListWeb_2.html", 
            3: "https://ras.papercept.net/conferences/conferences/IROS25/program/IROS25_ContentListWeb_3.html"
        }
        
        all_data = {}
        total_papers = 0
        
        print("开始爬取IROS 2025会议日程...")
        
        for page_num, url in urls.items():
            print(f"\n正在爬取第{page_num}页: {url}")
            
            html_content = self.fetch_page(url)
            if not html_content:
                print(f"第{page_num}页获取失败，跳过")
                continue
            
            page_data = self.parse_conference_schedule(html_content, page_num)
            if page_data:
                all_data[page_num] = page_data
                total_papers += len(page_data)
                print(f"第{page_num}页解析完成，共{len(page_data)}条记录")
                
                # 保存单页结果
                self.save_page_results(page_data, page_num)
                
                # 添加延迟避免请求过快
                time.sleep(2)
            else:
                print(f"第{page_num}页解析失败")
        
        # 创建合并的日程表
        if all_data:
            self.create_combined_schedule(all_data)
            print(f"\n所有页面爬取完成！")
            print(f"总共爬取 {len(all_data)} 个页面，{total_papers} 条记录")
            
            # 显示各页面统计
            for page_num, data in all_data.items():
                print(f"  第{page_num}页: {len(data)} 条记录")
            
            return True
        else:
            print("所有页面爬取失败")
            return False

def main():
    """主函数"""
    crawler = MultiPageIROSCrawler()
    success = crawler.crawl_all_pages()
    
    if success:
        print("\n多页面爬虫执行完成！")
        print("生成的文件:")
        print("- iros2025_page1_schedule.xlsx/csv (第1页数据)")
        print("- iros2025_page2_schedule.xlsx/csv (第2页数据)") 
        print("- iros2025_page3_schedule.xlsx/csv (第3页数据)")
        print("- iros2025_combined_schedule.xlsx/csv (合并数据)")
        print("\n文件命名清晰，便于区分不同页面的数据")
    else:
        print("\n多页面爬虫执行失败")

if __name__ == "__main__":
    main()
