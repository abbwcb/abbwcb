"""
文档格式转换工具 - 程序入口

功能：
- Word ↔ PDF 互转
- 支持单文件和批量转换
- 现代化中文图形界面

运行方式：
    python main.py

环境要求：
- Python 3.8+
- Windows 10/11
- MS Word（仅 Word→PDF 功能需要）
"""

import sys
import os

# 将项目根目录加入 Python 路径，确保模块导入正常
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from ui.app import App


def main():
    """程序主入口"""
    try:
        app = App()
        app.mainloop()
    except ImportError as e:
        print(f"缺少依赖库: {e}")
        print("请执行: pip install -r requirements.txt")
        sys.exit(1)
    except Exception as e:
        print(f"程序启动失败: {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
