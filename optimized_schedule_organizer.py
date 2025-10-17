#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
优化版会议日程组织器
去除Session ID字段，显示完整论文标题
"""

import pandas as pd
import re

class OptimizedScheduleOrganizer:
    def __init__(self, csv_file):
        self.csv_file = csv_file
        self.df = None
        self.room_mapping = {}  # 会场映射关系
        
    def load_data(self):
        """加载数据"""
        try:
            self.df = pd.read_csv(self.csv_file)
            print(f"成功加载数据，共 {len(self.df)} 条记录")
            return True
        except Exception as e:
            print(f"加载数据失败: {e}")
            return False
    
    def create_room_mapping(self):
        """创建会场映射关系"""
        print("创建会场映射关系...")
        
        # 分析session ID模式，提取会场号
        # TuAT1: Tu=Tuesday, AT=上午, 1=会场1
        # TuBT1: Tu=Tuesday, BT=下午, 1=会场1 (与TuAT1同一会场)
        
        room_mapping = {}
        
        for paper_id in self.df['paper_id'].unique():
            # 提取session ID (如 TuAT1.1 -> TuAT1)
            session_match = re.match(r'([A-Za-z]+\d+)\.\d+', paper_id)
            if session_match:
                session_id = session_match.group(1)
                
                # 提取会场号 (最后一个数字)
                room_match = re.search(r'(\d+)$', session_id)
                if room_match:
                    room_number = int(room_match.group(1))
                    
                    # 提取时间段标识 (AT=上午, BT=下午, CT=晚上, DT=深夜)
                    time_period = session_id[2:4]  # 如 AT, BT, CT, DT
                    
                    # 创建会场映射
                    if room_number not in room_mapping:
                        room_mapping[room_number] = {}
                    
                    room_mapping[room_number][time_period] = session_id
        
        # 如果没有找到会场映射，使用默认的30个会场
        if not room_mapping:
            print("未找到会场映射，使用默认的30个会场")
            for room_num in range(1, 31):
                room_mapping[room_num] = {
                    'AT': f'TuAT{room_num}',
                    'BT': f'TuBT{room_num}', 
                    'CT': f'TuCT{room_num}',
                    'DT': f'TuDT{room_num}'
                }
        
        self.room_mapping = room_mapping
        print(f"识别到 {len(room_mapping)} 个会场")
        
        # 显示会场映射关系
        for room_num in sorted(room_mapping.keys()):
            periods = room_mapping[room_num]
            print(f"  会场 {room_num}: {periods}")
    
    def create_clean_room_schedule(self):
        """创建干净的会场日程表（无Session ID，完整标题）"""
        print("创建干净的会场日程表...")
        
        # 获取所有唯一的时间段
        unique_times = sorted(self.df['time_range'].unique())
        
        # 创建时间表
        schedule_data = []
        
        for time_range in unique_times:
            time_record = {'时间段': time_range}
            
            # 获取该时间段的所有论文
            time_papers = self.df[self.df['time_range'] == time_range]
            
            # 为每个会场填充信息
            for room_num in sorted(self.room_mapping.keys()):
                room_info = self.room_mapping[room_num]
                
                # 查找该时间段该会场的论文
                found_paper = None
                for period, session_id in room_info.items():
                    session_papers = time_papers[time_papers['paper_id'].str.startswith(session_id)]
                    if not session_papers.empty:
                        found_paper = session_papers.iloc[0]
                        break
                
                if found_paper is not None:
                    # 只显示完整论文标题和第一作者，去除Session ID
                    time_record[f'会场{room_num}'] = f"{found_paper['paper_title']} | {found_paper['first_author']}"
                else:
                    time_record[f'会场{room_num}'] = "空闲"
            
            schedule_data.append(time_record)
        
        return pd.DataFrame(schedule_data)
    
    def create_compact_room_schedule(self):
        """创建紧凑的会场日程表（适合Excel查看）"""
        print("创建紧凑的会场日程表...")
        
        # 获取所有唯一的时间段
        unique_times = sorted(self.df['time_range'].unique())
        
        # 创建时间表
        schedule_data = []
        
        for time_range in unique_times:
            time_record = {'时间段': time_range}
            
            # 获取该时间段的所有论文
            time_papers = self.df[self.df['time_range'] == time_range]
            
            # 为每个会场填充信息
            for room_num in sorted(self.room_mapping.keys()):
                room_info = self.room_mapping[room_num]
                
                # 查找该时间段该会场的论文
                found_paper = None
                for period, session_id in room_info.items():
                    session_papers = time_papers[time_papers['paper_id'].str.startswith(session_id)]
                    if not session_papers.empty:
                        found_paper = session_papers.iloc[0]
                        break
                
                if found_paper is not None:
                    # 只显示论文标题和第一作者，便于复制
                    time_record[f'会场{room_num}'] = f"{found_paper['paper_title']}"
                else:
                    time_record[f'会场{room_num}'] = "空闲"
            
            schedule_data.append(time_record)
        
        return pd.DataFrame(schedule_data)
    
    def create_detailed_clean_schedule(self):
        """创建详细的干净日程表"""
        print("创建详细的干净日程表...")
        
        # 获取所有唯一的时间段
        unique_times = sorted(self.df['time_range'].unique())
        
        # 创建详细的时间表
        detailed_data = []
        
        for time_range in unique_times:
            time_record = {'时间段': time_range}
            
            # 获取该时间段的所有论文
            time_papers = self.df[self.df['time_range'] == time_range]
            
            # 为每个会场填充详细信息
            for room_num in sorted(self.room_mapping.keys()):
                room_info = self.room_mapping[room_num]
                
                # 查找该时间段该会场的所有session
                room_papers = []
                for period, session_id in room_info.items():
                    session_papers = time_papers[time_papers['paper_id'].str.startswith(session_id)]
                    if not session_papers.empty:
                        paper = session_papers.iloc[0]
                        room_papers.append(paper)
                
                if room_papers:
                    # 如果有多个session，显示第一个（通常只有一个）
                    paper = room_papers[0]
                    time_record[f'会场{room_num}'] = f"{paper['paper_title']} | {paper['first_author']}"
                else:
                    time_record[f'会场{room_num}'] = "空闲"
            
            detailed_data.append(time_record)
        
        return pd.DataFrame(detailed_data)
    
    def create_title_only_schedule(self):
        """创建仅包含论文标题的日程表（便于复制）"""
        print("创建仅包含论文标题的日程表...")
        
        # 获取所有唯一的时间段
        unique_times = sorted(self.df['time_range'].unique())
        
        # 创建时间表
        schedule_data = []
        
        for time_range in unique_times:
            time_record = {'时间段': time_range}
            
            # 获取该时间段的所有论文
            time_papers = self.df[self.df['time_range'] == time_range]
            
            # 为每个会场填充信息
            for room_num in sorted(self.room_mapping.keys()):
                room_info = self.room_mapping[room_num]
                
                # 查找该时间段该会场的论文
                found_paper = None
                for period, session_id in room_info.items():
                    session_papers = time_papers[time_papers['paper_id'].str.startswith(session_id)]
                    if not session_papers.empty:
                        found_paper = session_papers.iloc[0]
                        break
                
                if found_paper is not None:
                    # 只显示完整论文标题，便于复制和搜索
                    time_record[f'会场{room_num}'] = found_paper['paper_title']
                else:
                    time_record[f'会场{room_num}'] = "空闲"
            
            schedule_data.append(time_record)
        
        return pd.DataFrame(schedule_data)
    
    def save_schedules(self):
        """保存所有格式的日程表"""
        if self.df is None:
            print("请先加载数据")
            return False
        
        # 创建会场映射
        self.create_room_mapping()
        
        # 创建各种格式的日程表
        print("生成优化版日程表...")
        
        # 1. 干净的会场日程表（完整标题+作者）
        clean_schedule = self.create_clean_room_schedule()
        clean_schedule.to_excel('clean_room_schedule.xlsx', index=False)
        clean_schedule.to_csv('clean_room_schedule.csv', index=False, encoding='utf-8-sig')
        print("生成: clean_room_schedule.xlsx/csv")
        
        # 2. 紧凑的会场日程表（仅标题）
        compact_schedule = self.create_compact_room_schedule()
        compact_schedule.to_excel('compact_room_schedule.xlsx', index=False)
        compact_schedule.to_csv('compact_room_schedule.csv', index=False, encoding='utf-8-sig')
        print("生成: compact_room_schedule.xlsx/csv")
        
        # 3. 仅包含论文标题的日程表（便于复制）
        title_only_schedule = self.create_title_only_schedule()
        title_only_schedule.to_excel('title_only_schedule.xlsx', index=False)
        title_only_schedule.to_csv('title_only_schedule.csv', index=False, encoding='utf-8-sig')
        print("生成: title_only_schedule.xlsx/csv")
        
        # 4. 详细的干净日程表
        detailed_clean_schedule = self.create_detailed_clean_schedule()
        detailed_clean_schedule.to_excel('detailed_clean_schedule.xlsx', index=False)
        detailed_clean_schedule.to_csv('detailed_clean_schedule.csv', index=False, encoding='utf-8-sig')
        print("生成: detailed_clean_schedule.xlsx/csv")
        
        return True
    
    def show_preview(self):
        """显示预览"""
        if self.df is None:
            print("请先加载数据")
            return
        
        print("\n=== 优化版日程表预览 ===")
        
        # 显示前3个时间段的对齐情况
        unique_times = sorted(self.df['time_range'].unique())[:3]
        
        for time_range in unique_times:
            print(f"\n时间段: {time_range}")
            time_papers = self.df[self.df['time_range'] == time_range]
            
            # 按会场分组显示
            for room_num in sorted(self.room_mapping.keys())[:3]:  # 只显示前3个会场
                room_info = self.room_mapping[room_num]
                
                # 查找该时间段该会场的论文
                found_paper = None
                for period, session_id in room_info.items():
                    session_papers = time_papers[time_papers['paper_id'].str.startswith(session_id)]
                    if not session_papers.empty:
                        found_paper = session_papers.iloc[0]
                        break
                
                if found_paper is not None:
                    print(f"  会场{room_num}: {found_paper['paper_title']} | {found_paper['first_author']}")
                else:
                    print(f"  会场{room_num}: 空闲")

def main():
    """主函数"""
    # 使用精确版爬虫生成的数据
    csv_file = "accurate_iros2025_schedule.csv"
    
    organizer = OptimizedScheduleOrganizer(csv_file)
    
    if organizer.load_data():
        print("开始组织优化版会议日程...")
        organizer.save_schedules()
        organizer.show_preview()
        
        print("\n优化版组织完成！生成的文件:")
        print("1. clean_room_schedule.xlsx/csv - 干净的会场日程表（完整标题+作者） ✅ **推荐使用**")
        print("2. compact_room_schedule.xlsx/csv - 紧凑的会场日程表（仅标题）")
        print("3. title_only_schedule.xlsx/csv - 仅包含论文标题的日程表（便于复制）")
        print("4. detailed_clean_schedule.xlsx/csv - 详细的干净日程表")
        print("\n推荐使用 clean_room_schedule.xlsx 查看干净的会议安排")
    else:
        print("数据加载失败，请先运行爬虫生成数据")

if __name__ == "__main__":
    main()
