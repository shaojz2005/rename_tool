#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
批量文件重命名工具
功能：
1. 批量获取指定路径的文件或文件夹名，保存到Excel
2. 通过Excel批量修改文件名
"""

import os
import sys
import tkinter as tk
from tkinter import filedialog, messagebox
import openpyxl
from openpyxl import Workbook
from pathlib import Path
import traceback


class RenameTool:
    def __init__(self):
        self.root = tk.Tk()
        self.root.withdraw()  # 隐藏主窗口
        
    def select_directory(self, title="选择目录"):
        """选择目录对话框"""
        directory = filedialog.askdirectory(title=title)
        return directory if directory else None
    
    def select_file(self, title="选择文件", filetypes=None):
        """选择文件对话框"""
        if filetypes is None:
            filetypes = [("Excel文件", "*.xlsx"), ("所有文件", "*.*")]
        
        file_path = filedialog.askopenfilename(
            title=title,
            filetypes=filetypes
        )
        return file_path if file_path else None
    
    def export_names_to_excel(self):
        """功能1：导出文件名到Excel"""
        try:
            # 选择目录
            directory = self.select_directory("请选择要导出文件名的目录")
            if not directory:
                print("操作已取消")
                return
            
            # 获取目录中的文件和文件夹，并按名称排序
            items = []
            # 获取所有项目并排序
            sorted_items = sorted(os.listdir(directory))
            
            for item in sorted_items:
                item_path = os.path.join(directory, item)
                
                # 如果是文件，去除扩展名
                if os.path.isfile(item_path):
                    name_without_ext = os.path.splitext(item)[0]
                    item_type = "文件"
                else:
                    name_without_ext = item
                    item_type = "文件夹"
                
                items.append({
                    'name': name_without_ext,
                    'original_name': item,
                    'type': item_type
                })
            
            if not items:
                messagebox.showinfo("提示", "选择的目录为空")
                return
            
            # 选择保存Excel文件的位置
            save_path = filedialog.asksaveasfilename(
                title="请选择保存导出文件名的Excel文件位置",
                defaultextension=".xlsx",
                filetypes=[("Excel文件", "*.xlsx"), ("所有文件", "*.*")]
            )
            
            if not save_path:
                print("操作已取消")
                return
            
            # 创建Excel工作簿
            wb = Workbook()
            ws = wb.active
            ws.title = "文件名列表"
            
            # 设置表头
            headers = ["原文件名", "新文件名", "类型", "备注"]
            for col, header in enumerate(headers, 1):
                ws.cell(row=1, column=col, value=header)
            
            # 填充数据
            for row, item in enumerate(items, 2):
                ws.cell(row=row, column=1, value=item['name'])
                ws.cell(row=row, column=2, value="")  # 新文件名留空
                ws.cell(row=row, column=3, value=item['type'])
                ws.cell(row=row, column=4, value="")  # 备注留空
            
            # 调整列宽
            for column in ws.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                ws.column_dimensions[column_letter].width = adjusted_width
            
            # 保存文件
            wb.save(save_path)
            
            print(f"成功导出 {len(items)} 个项目到: {save_path}")
            print("请在Excel中填写'新文件名'列，然后使用功能2进行批量重命名")
            messagebox.showinfo("成功", f"成功导出 {len(items)} 个项目到:\n{save_path}")
            
        except Exception as e:
            error_msg = f"导出过程中出现错误:\n{str(e)}"
            print(error_msg)
            messagebox.showerror("错误", error_msg)
    
    def rename_from_excel(self):
        """功能2：从Excel批量重命名"""
        try:
            # 选择Excel文件
            excel_file = self.select_file(
                "请选择包含重命名信息的Excel文件（需包含'原文件名'和'新文件名'列）",
                [("Excel文件", "*.xlsx"), ("所有文件", "*.*")]
            )
            
            if not excel_file:
                print("操作已取消")
                return
            
            # 选择目标目录
            target_dir = self.select_directory("请选择要执行重命名操作的目录")
            if not target_dir:
                print("操作已取消")
                return
            
            # 读取Excel文件
            wb = openpyxl.load_workbook(excel_file, data_only=True)
            ws = wb.active
            
            # 查找列索引
            header_row = None
            old_name_col = None
            new_name_col = None
            
            for row in ws.iter_rows(min_row=1, max_row=1):
                for cell in row:
                    if cell.value and "原文件名" in str(cell.value):
                        old_name_col = cell.column
                    elif cell.value and "新文件名" in str(cell.value):
                        new_name_col = cell.column
            
            if not old_name_col or not new_name_col:
                messagebox.showerror("错误", "Excel文件中必须包含'原文件名'和'新文件名'列")
                return
            
            # 收集重命名信息
            rename_list = []
            for row in ws.iter_rows(min_row=2):
                old_name_cell = row[old_name_col - 1]
                new_name_cell = row[new_name_col - 1]
                
                if old_name_cell.value and new_name_cell.value:
                    old_name = str(old_name_cell.value).strip()
                    new_name = str(new_name_cell.value).strip()
                    
                    if old_name and new_name and old_name != new_name:
                        rename_list.append((old_name, new_name))
            
            if not rename_list:
                messagebox.showinfo("提示", "Excel中没有找到需要重命名的项目")
                return
            
            # 显示重命名计划
            print(f"找到 {len(rename_list)} 个需要重命名的项目:")
            for old_name, new_name in rename_list:
                print(f"  {old_name} -> {new_name}")
            
            # 确认重命名
            confirm = messagebox.askyesno(
                "确认",
                f"将重命名 {len(rename_list)} 个项目，是否继续？"
            )
            
            if not confirm:
                print("操作已取消")
                return
            
            # 执行重命名
            success_count = 0
            failed_items = []
            
            for old_name, new_name in rename_list:
                try:
                    # 查找原文件/文件夹
                    old_path = None
                    for item in os.listdir(target_dir):
                        item_name = os.path.splitext(item)[0] if os.path.isfile(os.path.join(target_dir, item)) else item
                        if item_name == old_name:
                            old_path = os.path.join(target_dir, item)
                            break
                    
                    if not old_path:
                        failed_items.append((old_name, new_name, "未找到原文件/文件夹"))
                        continue
                    
                    # 构建新路径
                    if os.path.isfile(old_path):
                        # 如果是文件，保留原扩展名
                        ext = os.path.splitext(old_path)[1]
                        new_path = os.path.join(target_dir, new_name + ext)
                    else:
                        # 如果是文件夹，直接使用新名称
                        new_path = os.path.join(target_dir, new_name)
                    
                    # 检查新路径是否已存在
                    if os.path.exists(new_path):
                        failed_items.append((old_name, new_name, "新名称已存在"))
                        continue
                    
                    # 执行重命名
                    os.rename(old_path, new_path)
                    success_count += 1
                    print(f"✓ 重命名成功: {old_name} -> {new_name}")
                    
                except Exception as e:
                    failed_items.append((old_name, new_name, str(e)))
                    print(f"✗ 重命名失败: {old_name} -> {new_name} ({str(e)})")
            
            # 显示结果
            result_msg = f"重命名完成！\n\n成功: {success_count} 个\n失败: {len(failed_items)} 个"
            
            if failed_items:
                result_msg += "\n\n失败的项目:"
                for old_name, new_name, reason in failed_items:
                    result_msg += f"\n  {old_name} -> {new_name} ({reason})"
            
            print(f"\n{result_msg}")
            messagebox.showinfo("完成", result_msg)
            
        except Exception as e:
            error_msg = f"重命名过程中出现错误:\n{str(e)}"
            print(error_msg)
            messagebox.showerror("错误", error_msg)
    
    def show_menu(self):
        """显示主菜单"""
        while True:
            print("\n" + "="*50)
            print("批量文件重命名工具")
            print("="*50)
            print("1. 导出文件名到Excel")
            print("2. 从Excel批量重命名")
            print("3. 退出")
            print("="*50)
            
            choice = input("请选择功能 (1-3): ").strip()
            
            if choice == "1":
                self.export_names_to_excel()
            elif choice == "2":
                self.rename_from_excel()
            elif choice == "3":
                print("感谢使用，再见！")
                break
            else:
                print("无效选择，请重新输入")
    
    def run(self):
        """运行工具"""
        try:
            self.show_menu()
        except KeyboardInterrupt:
            print("\n\n程序被用户中断")
        except Exception as e:
            print(f"程序运行出错: {str(e)}")
            traceback.print_exc()
            input("按回车键退出...")


def check_dependencies():
    """检查依赖库"""
    try:
        import openpyxl
        return True
    except ImportError:
        print("缺少依赖库: openpyxl")
        print("请使用以下命令安装:")
        print("pip install openpyxl")
        return False


def main():
    """主函数"""
    print("批量文件重命名工具 v1.0")
    print("="*50)
    
    # 检查依赖
    if not check_dependencies():
        input("按回车键退出...")
        return
    
    # 运行工具
    tool = RenameTool()
    tool.run()


if __name__ == "__main__":
    main()
