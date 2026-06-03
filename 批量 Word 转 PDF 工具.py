import os
import sys
import subprocess
import win32com.client
import gc
from pathlib import Path

def check_word_available():
    """检查系统是否安装了Microsoft Word"""
    try:
        word = win32com.client.Dispatch("Word.Application")
        word.Quit()
        gc.collect()
        return True
    except:
        return False

def check_libreoffice_available():
    """检查系统是否安装了LibreOffice"""
    possible_paths = [
        "soffice",
        "libreoffice",
        "C:\\Program Files\\LibreOffice\\program\\soffice.exe",
        "C:\\Program Files (x86)\\LibreOffice\\program\\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/usr/bin/libreoffice",
        "/usr/bin/soffice"
    ]
    
    for path in possible_paths:
        try:
            result = subprocess.run([path, "--version"], capture_output=True, text=True)
            if result.returncode == 0:
                return path
        except:
            continue
    return None

def convert_with_word(input_path, output_path):
    """使用Microsoft Word转换单个文件"""
    word = None
    doc = None
    try:
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0  # 不显示任何警告
        
        # 打开文档
        doc = word.Documents.Open(str(input_path), ReadOnly=True)
        
        # 导出为PDF（使用ExportAsFixedFormat比SaveAs更稳定）
        doc.ExportAsFixedFormat(
            OutputFileName=str(output_path),
            ExportFormat=17,  # wdExportFormatPDF
            OpenAfterExport=False,
            OptimizeFor=0,  # wdExportOptimizeForPrint
            Range=0,  # wdExportAllDocument
            Item=0,  # wdExportDocumentContent
            IncludeDocProps=True,
            KeepIRM=True,
            CreateBookmarks=1,  # wdExportCreateHeadingBookmarks
            DocStructureTags=True,
            BitmapMissingFonts=True,  # 缺失字体转位图，防止排版错乱
            UseISO19005_1=False
        )
        return True, ""
    except Exception as e:
        return False, str(e)
    finally:
        # 确保资源被正确释放
        if doc:
            try:
                doc.Close(SaveChanges=False)
            except:
                pass
        if word:
            try:
                word.Quit()
            except:
                pass
        gc.collect()

def convert_with_libreoffice(input_path, output_dir, libreoffice_path):
    """使用LibreOffice转换单个文件"""
    try:
        cmd = [
            libreoffice_path,
            "--headless",
            "--convert-to", "pdf",
            "--outdir", str(output_dir),
            str(input_path)
        ]
        result = subprocess.run(cmd, capture_output=True, text=True)
        if result.returncode == 0:
            return True, ""
        else:
            return False, result.stderr
    except Exception as e:
        return False, str(e)

def generate_convert_plan(directory, include_subdirs=False, overwrite=False):
    """生成转换计划"""
    convert_plan = []
    
    if include_subdirs:
        for root, dirs, files in os.walk(directory):
            for filename in files:
                if filename.lower().endswith(('.doc', '.docx')):
                    input_path = os.path.join(root, filename)
                    pdf_name = os.path.splitext(filename)[0] + ".pdf"
                    output_path = os.path.join(root, pdf_name)
                    
                    # 如果不覆盖且PDF已存在，则跳过
                    if not overwrite and os.path.exists(output_path):
                        continue
                    
                    convert_plan.append((input_path, output_path))
    else:
        for filename in os.listdir(directory):
            if filename.lower().endswith(('.doc', '.docx')):
                input_path = os.path.join(directory, filename)
                pdf_name = os.path.splitext(filename)[0] + ".pdf"
                output_path = os.path.join(directory, pdf_name)
                
                if not overwrite and os.path.exists(output_path):
                    continue
                
                convert_plan.append((input_path, output_path))
    
    return convert_plan

def show_convert_preview(convert_plan):
    """显示转换预览"""
    if not convert_plan:
        print("\n没有找到需要转换的Word文件（或所有PDF已存在）")
        return False
    
    print(f"\n找到 {len(convert_plan)} 个Word文件需要转换：")
    print("-" * 80)
    for i, (input_path, output_path) in enumerate(convert_plan[:10]):
        input_name = os.path.basename(input_path)
        print(f"{input_name:40} -> {os.path.basename(output_path)}")
    if len(convert_plan) > 10:
        print(f"... 还有 {len(convert_plan)-10} 个文件")
    print("-" * 80)
    print("\n以上是预览效果，尚未执行转换操作")
    return True

def execute_convert(convert_plan, engine, libreoffice_path=None):
    """执行批量转换"""
    success_count = 0
    total_count = len(convert_plan)
    
    print(f"\n开始转换，共 {total_count} 个文件...")
    print("-" * 80)
    
    for i, (input_path, output_path) in enumerate(convert_plan, 1):
        input_name = os.path.basename(input_path)
        print(f"[{i}/{total_count}] 正在转换: {input_name}")
        
        if engine == 'word':
            success, error = convert_with_word(input_path, output_path)
        else:  # libreoffice
            output_dir = os.path.dirname(output_path)
            success, error = convert_with_libreoffice(input_path, output_dir, libreoffice_path)
        
        if success:
            success_count += 1
            print(f"✅ 成功: {os.path.basename(output_path)}")
        else:
            print(f"❌ 失败: {error[:100]}")
    
    print("-" * 80)
    print(f"\n转换完成！成功: {success_count}/{total_count}")
    if success_count < total_count:
        print(f"失败: {total_count - success_count} 个文件")

def get_user_input():
    """获取用户输入的配置信息"""
    print("=" * 60)
    print("批量Word转PDF工具 v1.0")
    print("不依赖WPS | 支持Microsoft Word和LibreOffice双引擎")
    print("=" * 60)
    
    # 检测可用的转换引擎
    word_available = check_word_available()
    libreoffice_path = check_libreoffice_available()
    
    print("\n系统检测结果：")
    if word_available:
        print("✅ 已检测到 Microsoft Word（推荐，转换质量最高）")
    if libreoffice_path:
        print(f"✅ 已检测到 LibreOffice: {libreoffice_path}")
    
    if not word_available and not libreoffice_path:
        print("\n❌ 错误：未检测到任何可用的转换引擎")
        print("请安装 Microsoft Word 或 LibreOffice 后再运行本工具")
        print("LibreOffice下载地址：https://www.libreoffice.org/download/")
        sys.exit(1)
    
    # 选择转换引擎
    engine = None
    if word_available and libreoffice_path:
        while True:
            engine_input = input("\n请选择转换引擎：\n1. Microsoft Word（推荐）\n2. LibreOffice\n请输入数字(1/2): ").strip()
            if engine_input == '1':
                engine = 'word'
                break
            elif engine_input == '2':
                engine = 'libreoffice'
                break
            print("输入无效，请输入1或2")
    elif word_available:
        engine = 'word'
        print("\n自动使用 Microsoft Word 引擎")
    else:
        engine = 'libreoffice'
        print("\n自动使用 LibreOffice 引擎")
    
    # 获取目标目录
    default_dir = os.getcwd()
    directory = input(f"\n请输入目标文件夹路径（回车使用当前目录: {default_dir}）: ").strip()
    if not directory:
        directory = default_dir
    
    # 检查目录是否存在
    if not os.path.isdir(directory):
        print(f"错误：目录 {directory} 不存在")
        sys.exit(1)
    
    # 是否处理子目录
    include_subdirs_input = input("\n是否处理子目录中的Word文件？(y/n，默认n): ").strip().lower()
    include_subdirs = include_subdirs_input == 'y'
    
    # 是否覆盖已存在的PDF
    overwrite_input = input("\n是否覆盖已存在的PDF文件？(y/n，默认n): ").strip().lower()
    overwrite = overwrite_input == 'y'
    
    # 显示配置信息
    print("\n" + "=" * 60)
    print("当前配置：")
    print(f"转换引擎: {'Microsoft Word' if engine == 'word' else 'LibreOffice'}")
    print(f"目标目录: {os.path.abspath(directory)}")
    print(f"包含子目录: {'是' if include_subdirs else '否'}")
    print(f"覆盖已存在PDF: {'是' if overwrite else '否'}")
    print("=" * 60)
    
    return directory, engine, libreoffice_path, include_subdirs, overwrite

if __name__ == "__main__":
    # 获取用户输入
    directory, engine, libreoffice_path, include_subdirs, overwrite = get_user_input()
    
    # 生成并显示预览
    convert_plan = generate_convert_plan(
        directory=directory,
        include_subdirs=include_subdirs,
        overwrite=overwrite
    )
    
    # 如果有文件需要转换，询问是否执行
    if show_convert_preview(convert_plan):
        confirm = input("\n确认执行转换？(y/n): ").strip().lower()
        if confirm == 'y':
            execute_convert(convert_plan, engine, libreoffice_path)
        else:
            print("操作已取消")
