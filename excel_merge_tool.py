# -*- coding: utf-8 -*-
"""
批量Excel文件自动合并工具
功能：自动读取指定文件夹下所有Excel/CSV文件，统一合并并生成统计图表
"""

import os
import glob
import logging
import argparse
from datetime import datetime

import pandas as pd
import matplotlib.pyplot as plt
import matplotlib

matplotlib.rcParams['font.sans-serif'] = ['SimHei', 'Microsoft YaHei', 'Arial Unicode MS']
matplotlib.rcParams['axes.unicode_minus'] = False


class ExcelMerger:
    """Excel批量合并工具类"""

    def __init__(self, folder_path):
        self.folder_path = folder_path
        self.output_path = os.path.join(folder_path, '合并结果')
        self.log_path = os.path.join(self.output_path, '合并日志.txt')
        self.success_files = []
        self.failed_files = []
        self.total_rows = 0
        self.file_data_info = {}
        
        os.makedirs(self.output_path, exist_ok=True)
        self._setup_logging()

    def _setup_logging(self):
        """配置日志系统"""
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s',
            handlers=[
                logging.FileHandler(self.log_path, encoding='utf-8'),
                logging.StreamHandler()
            ]
        )
        self.logger = logging.getLogger(__name__)

    def scan_files(self):
        """扫描指定文件夹下的所有Excel和CSV文件"""
        self.logger.info(f"开始扫描文件夹: {self.folder_path}")
        
        excel_files = glob.glob(os.path.join(self.folder_path, '*.xlsx'))
        excel_files.extend(glob.glob(os.path.join(self.folder_path, '*.xls')))
        csv_files = glob.glob(os.path.join(self.folder_path, '*.csv'))
        
        all_files = excel_files + csv_files
        self.logger.info(f"找到 {len(all_files)} 个文件 (Excel: {len(excel_files)}, CSV: {len(csv_files)})")
        
        return all_files

    def read_file(self, file_path):
        """读取单个文件，自动识别格式"""
        filename = os.path.basename(file_path)
        try:
            if file_path.endswith('.csv'):
                df = pd.read_csv(file_path, encoding='utf-8')
                if df.empty:
                    self.logger.warning(f"文件为空: {filename}")
                    return None, "文件为空"
            else:
                df = pd.read_excel(file_path)
                if df.empty:
                    self.logger.warning(f"文件为空: {filename}")
                    return None, "文件为空"
            
            if df.shape[1] == 0:
                return None, "无有效列"
            
            self.logger.info(f"成功读取: {filename} - {df.shape[0]}行 x {df.shape[1]}列")
            return df, None
            
        except Exception as e:
            self.logger.error(f"读取失败: {filename} - {str(e)}")
            return None, str(e)

    def normalize_columns(self, df):
        """统一列名：去除空格、统一格式"""
        df.columns = df.columns.str.strip()
        return df

    def merge_files(self, file_list):
        """批量合并所有文件"""
        all_dataframes = []
        
        for file_path in file_list:
            filename = os.path.basename(file_path)
            df, error = self.read_file(file_path)
            
            if df is not None:
                df = self.normalize_columns(df)
                all_dataframes.append(df)
                self.success_files.append(filename)
                self.file_data_info[filename] = len(df)
                self.total_rows += len(df)
            else:
                self.failed_files.append((filename, error))
        
        if not all_dataframes:
            self.logger.warning("没有可合并的有效数据")
            return None
        
        merged_df = pd.concat(all_dataframes, ignore_index=True)
        
        original_count = len(merged_df)
        merged_df = merged_df.drop_duplicates()
        deduplicated_count = len(merged_df)
        
        self.logger.info(f"合并完成: {len(self.success_files)} 个文件, 原始 {original_count} 行, 去重后 {deduplicated_count} 行")
        
        return merged_df

    def generate_charts(self):
        """生成统计图表"""
        if not self.file_data_info:
            self.logger.warning("无数据可用于生成图表")
            return
        
        fig, axes = plt.subplots(1, 2, figsize=(14, 6))
        
        filenames = list(self.file_data_info.keys())
        row_counts = list(self.file_data_info.values())
        
        colors = plt.cm.Set3(range(len(filenames)))
        
        ax1 = axes[0]
        bars1 = ax1.bar(range(len(filenames)), [1] * len(filenames), color=colors)
        ax1.set_xlabel('文件')
        ax1.set_ylabel('数量')
        ax1.set_title('成功合并文件数量')
        ax1.set_xticks(range(len(filenames)))
        ax1.set_xticklabels([f'文件{i+1}' for i in range(len(filenames))], rotation=45, ha='right')
        
        for i, (bar, count) in enumerate(zip(bars1, row_counts)):
            ax1.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 0.05, 
                    str(len(filenames)), ha='center', va='bottom')
        
        ax2 = axes[1]
        bars2 = ax2.bar(range(len(filenames)), row_counts, color=colors)
        ax2.set_xlabel('文件')
        ax2.set_ylabel('数据行数')
        ax2.set_title('各文件数据量对比')
        ax2.set_xticks(range(len(filenames)))
        ax2.set_xticklabels([f'文件{i+1}' for i in range(len(filenames))], rotation=45, ha='right')
        
        for bar, count in zip(bars2, row_counts):
            ax2.text(bar.get_x() + bar.get_width()/2, bar.get_height() + max(row_counts)*0.02,
                    str(count), ha='center', va='bottom', fontsize=9)
        
        plt.tight_layout()
        
        chart_path = os.path.join(self.output_path, '合并统计图表.png')
        plt.savefig(chart_path, dpi=150, bbox_inches='tight')
        plt.close()
        
        self.logger.info(f"图表已保存: {chart_path}")

    def save_result(self, merged_df):
        """保存合并结果到Excel"""
        if merged_df is None:
            return
        
        output_file = os.path.join(self.output_path, f'合并结果_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
        merged_df.to_excel(output_file, index=False, engine='openpyxl')
        
        self.logger.info(f"合并结果已保存: {output_file}")
        return output_file

    def print_summary(self):
        """打印合并统计摘要"""
        summary = f"""
{'='*50}
              合并统计摘要
{'='*50}
  成功合并文件数: {len(self.success_files)}
  失败文件数: {len(self.failed_files)}
  合并后总行数: {self.total_rows}
  输出目录: {self.output_path}
{'='*50}
"""
        self.logger.info(summary)
        
        if self.failed_files:
            self.logger.info("失败文件列表:")
            for filename, error in self.failed_files:
                self.logger.info(f"  - {filename}: {error}")

    def run(self):
        """执行完整合并流程"""
        self.logger.info("=" * 50)
        self.logger.info("开始执行批量合并任务")
        self.logger.info("=" * 50)
        
        file_list = self.scan_files()
        
        if not file_list:
            self.logger.warning("未找到任何Excel或CSV文件")
            return None
        
        merged_df = self.merge_files(file_list)
        
        if merged_df is not None:
            result_file = self.save_result(merged_df)
            self.generate_charts()
        
        self.print_summary()
        
        return self.output_path


def main():
    """主函数"""
    parser = argparse.ArgumentParser(description='批量Excel文件自动合并工具')
    parser.add_argument('folder', nargs='?', help='要合并的文件夹路径')
    parser.add_argument('-g', '--gui', action='store_true', help='使用GUI选择文件夹')
    args = parser.parse_args()
    
    print("=" * 60)
    print("        批量Excel文件自动合并工具 v1.0")
    print("=" * 60)
    
    folder_path = args.folder
    
    if not folder_path:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        folder_path = filedialog.askdirectory(title="请选择包含Excel/CSV文件的文件夹")
        root.destroy()
    
    if folder_path:
        merger = ExcelMerger(folder_path)
        merger.run()
    else:
        print("\n未指定文件夹，请使用: python excel_merge_tool.py <文件夹路径>")
        print("或添加 -g 参数使用GUI选择文件夹")


if __name__ == "__main__":
    main()
