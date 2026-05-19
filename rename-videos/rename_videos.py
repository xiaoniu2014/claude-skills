#!/usr/bin/env python3
"""视频文件批量重命名工具
用途：将指定文件夹中的 .mp4 和 .MOV 视频文件重命名为 "文件夹名称_随机8位字母数字组合.原后缀" 格式
用法：python rename_videos.py <文件夹路径>
"""

import os
import sys
import random
import string

def rename_videos(base_path):
    """重命名指定路径下所有子文件夹中的 .mp4 和 .MOV 文件"""
    if not os.path.exists(base_path):
        print(f"错误：路径不存在 - {base_path}")
        return

    renamed_count = 0
    skipped_count = 0

    for root, dirs, files in os.walk(base_path):
        for filename in files:
            ext = filename.lower()
            if not (ext.endswith('.mp4') or ext.endswith('.mov')):
                continue

            filepath = os.path.join(root, filename)
            folder_name = os.path.basename(root)
            name, file_ext = os.path.splitext(filename)

            # 生成随机8位字母数字组合
            random_str = ''.join(random.choices(string.ascii_letters + string.digits, k=8))
            new_filename = f"{folder_name}_{random_str}{file_ext}"
            new_filepath = os.path.join(root, new_filename)

            # 检查是否已经是新格式
            if filename.startswith(f"{folder_name}_") and len(filename.split('_')[-1].split('.')[0]) == 8:
                print(f"跳过（已格式化）: {filename}")
                skipped_count += 1
                continue

            print(f"重命名: {filename} -> {new_filename}")
            os.rename(filepath, new_filepath)
            renamed_count += 1

    print(f"\n完成！共重命名 {renamed_count} 个文件，跳过 {skipped_count} 个已格式化的文件。")

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("用法: python rename_videos.py <文件夹路径>")
        print("示例: python rename_videos.py /Users/hongw/Downloads/哼哼猫/磁吸纱窗/素材拆分")
        sys.exit(1)

    base_path = sys.argv[1]
    rename_videos(base_path)