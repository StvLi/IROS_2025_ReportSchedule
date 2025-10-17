#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
精确版IROS 2025会议爬虫
正确解析作者和研究单位信息
"""

import requests
from bs4 import BeautifulSoup
import pandas as pd
import re
import time

class AccurateIROSCrawler:
    def __init__(self, base_url):
        self.base_url = base_url
        self.session = requests.Session()
        self.session.headers.update({
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36'
        })
        self.conference_data = []
        
    def fetch_page(self, url):
        """获取网页内容"""
        try:
            response = self.session.get(url, timeout=15)
            response.raise_for_status()
            return response.text
        except requests.RequestException as e:
            print(f"获取页面失败: {e}")
            return None
    
    def parse_conference_schedule(self, html_content):
        """解析会议日程 - 精确方法"""
        soup = BeautifulSoup(html_content, 'html.parser')
        
        print("开始精确解析IROS 2025会议日程...")
        
        # 获取所有文本
        all_text = soup.get_text()
        
        # 查找所有论文条目
        paper_pattern = r'(\d{1,2}:\d{2}-\d{1,2}:\d{2}),\s*Paper\s+([A-Za-z]+\d+\.\d+)\s+(.+?)(?=\d{1,2}:\d{2}-\d{1,2}:\d{2}, Paper|Keywords:|$)'
        papers = re.findall(paper_pattern, all_text, re.DOTALL)
        
        print(f"找到 {len(papers)} 个论文条目")
        
        # 处理每个论文条目
        for time_range, paper_id, paper_content in papers:
            paper_info = self.parse_paper_content_accurately(paper_content, paper_id, time_range)
            if paper_info:
                self.conference_data.append(paper_info)
                print(f"解析论文: {paper_id} - {paper_info['paper_title'][:50]}...")
        
        return len(self.conference_data) > 0
    
    def parse_paper_content_accurately(self, content, paper_id, time_range):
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
    
    def save_results(self):
        """保存结果到文件"""
        if not self.conference_data:
            print("没有数据可保存")
            return False
        
        df = pd.DataFrame(self.conference_data)
        
        # 重新排列列的顺序
        columns_order = [
            'paper_id', 'time_range', 'paper_title', 'first_author', 'last_author',
            'all_authors', 'author_affiliation_pairs', 'affiliations', 'keywords'
        ]
        
        # 只保留存在的列
        existing_columns = [col for col in columns_order if col in df.columns]
        df = df[existing_columns]
        
        # 保存为Excel
        excel_filename = "accurate_iros2025_schedule.xlsx"
        df.to_excel(excel_filename, index=False, engine='openpyxl')
        print(f"数据已保存到 {excel_filename}")
        
        # 保存为CSV
        csv_filename = "accurate_iros2025_schedule.csv"
        df.to_csv(csv_filename, index=False, encoding='utf-8-sig')
        print(f"数据已保存到 {csv_filename}")
        
        return True
    
    def crawl(self):
        """执行爬虫"""
        print(f"开始爬取IROS 2025会议日程: {self.base_url}")
        
        html_content = self.fetch_page(self.base_url)
        if not html_content:
            print("无法获取网页内容")
            return False
        
        print("网页内容获取成功，开始解析...")
        
        success = self.parse_conference_schedule(html_content)
        
        if success:
            print(f"\n成功解析 {len(self.conference_data)} 条会议记录")
            
            # 保存结果
            self.save_results()
            
            # 显示部分结果
            if self.conference_data:
                print("\n前5条记录预览:")
                for i, record in enumerate(self.conference_data[:5]):
                    print(f"{i+1}. [{record.get('paper_id', 'N/A')}] {record.get('paper_title', 'N/A')}")
                    print(f"   时间: {record.get('time_range', 'N/A')}")
                    print(f"   第一作者: {record.get('first_author', 'N/A')}")
                    print(f"   作者-单位对应关系: {record.get('author_affiliation_pairs', 'N/A')}")
                    print()
            
            return True
        else:
            print("解析会议日程失败")
            return False

def main():
    """主函数"""
    url = "https://ras.papercept.net/conferences/conferences/IROS25/program/IROS25_ContentListWeb_1.html"
    
    crawler = AccurateIROSCrawler(url)
    success = crawler.crawl()
    
    if success:
        print("\n精确版爬虫执行完成！")
        print("生成的文件:")
        print("- accurate_iros2025_schedule.xlsx (Excel格式)")
        print("- accurate_iros2025_schedule.csv (CSV格式)")
        print("\n数据包含以下信息:")
        print("- 论文ID和时间安排")
        print("- 论文标题")
        print("- 第一作者和最后作者")
        print("- 所有作者列表")
        print("- 作者-单位对应关系")
        print("- 研究单位信息")
        print("- 关键词")
    else:
        print("\n精确版爬虫执行失败")

if __name__ == "__main__":
    main()
