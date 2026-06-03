#!/usr/bin/env python3
"""
批量 Word 转 PDF 工具 v2.0
============================
支持 Microsoft Word 和 LibreOffice 双引擎，支持交互式和命令行两种使用方式。

特性：
  - 双引擎：Microsoft Word（COM，转换质量最高）/ LibreOffice（跨平台免费）
  - 并行转换：多线程并发，大幅提升批量转换速度
  - 进度条：实时显示转换进度（依赖 tqdm，可选）
  - 自定义输出目录：PDF 可输出到不同于源文件的目录
  - 日志记录：自动保存转换日志到文件
  - CLI 模式：支持命令行参数，可脚本化/自动化
  - 交互模式：友好的问答式引导，无需记参数
  - 单文件转换：除了目录批量转换，也可以转换单个文件
  - 子目录递归：可选递归处理所有子文件夹
  - 错误重试：失败文件自动重试
  - 覆盖策略：可选择跳过或覆盖已存在的 PDF
"""

import os
import sys
import subprocess
import argparse
import logging
import gc
import time
import textwrap
from pathlib import Path
from typing import Optional, List, Tuple, Dict, Any
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field
from datetime import datetime

# ── 可选依赖 ──────────────────────────────────────────────────────────
try:
    from tqdm import tqdm
    HAS_TQDM = True
except ImportError:
    HAS_TQDM = False

try:
    import win32com.client
    HAS_WIN32COM = True
except ImportError:
    HAS_WIN32COM = False

# ── 常量 ──────────────────────────────────────────────────────────────
VERSION = "2.0.0"
WORD_SUPPORTED_EXT = ('.doc', '.docx', '.rtf', '.odt')
LIBREOFFICE_SUPPORTED_EXT = ('.doc', '.docx', '.rtf', '.odt', '.wps')

# ── 日志配置 ──────────────────────────────────────────────────────────
def setup_logging(log_file: Optional[Path] = None, verbose: bool = False) -> logging.Logger:
    """配置日志，同时输出到控制台和文件"""
    logger = logging.getLogger("Word2PDF")
    logger.setLevel(logging.DEBUG if verbose else logging.INFO)
    logger.handlers.clear()

    # 控制台 handler
    ch = logging.StreamHandler(sys.stdout)
    ch.setLevel(logging.INFO)
    ch.setFormatter(logging.Formatter("%(message)s"))
    logger.addHandler(ch)

    # 文件 handler
    if log_file:
        fh = logging.FileHandler(log_file, encoding='utf-8')
        fh.setLevel(logging.DEBUG)
        fh.setFormatter(logging.Formatter(
            "%(asctime)s [%(levelname)s] %(message)s",
            datefmt="%Y-%m-%d %H:%M:%S"
        ))
        logger.addHandler(fh)

    return logger

log = setup_logging()

# ── 数据结构 ──────────────────────────────────────────────────────────

@dataclass
class ConvertTask:
    """单个转换任务"""
    input_path: Path
    output_path: Path

@dataclass
class ConvertResult:
    """转换结果"""
    task: ConvertTask
    success: bool
    error: str = ""
    duration: float = 0.0
    retries: int = 0

@dataclass
class BatchStats:
    """批量转换统计"""
    total: int = 0
    success: int = 0
    failed: int = 0
    skipped: int = 0
    failed_tasks: List[ConvertTask] = field(default_factory=list)
    start_time: float = 0.0
    end_time: float = 0.0

    @property
    def elapsed(self) -> float:
        return self.end_time - self.start_time

    @property
    def success_rate(self) -> str:
        if self.total == 0:
            return "0%"
        return f"{self.success / self.total * 100:.1f}%"

# ── 引擎检测 ──────────────────────────────────────────────────────────

def detect_word() -> bool:
    """检测 Microsoft Word 是否可用"""
    if not HAS_WIN32COM:
        return False
    try:
        word = win32com.client.Dispatch("Word.Application")
        word.Quit()
        gc.collect()
        return True
    except Exception:
        return False

def detect_libreoffice() -> Optional[str]:
    """检测 LibreOffice 是否可用，返回可执行文件路径"""
    possible_paths = [
        "soffice",
        "libreoffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/usr/bin/libreoffice",
        "/usr/bin/soffice",
    ]
    for path in possible_paths:
        try:
            result = subprocess.run(
                [path, "--version"],
                capture_output=True, text=True,
                timeout=10
            )
            if result.returncode == 0:
                return path
        except Exception:
            continue
    return None

# ── 转换引擎 ──────────────────────────────────────────────────────────

class WordEngine:
    """Microsoft Word COM 引擎"""

    def __init__(self):
        self._word = None

    def __enter__(self):
        self._word = win32com.client.Dispatch("Word.Application")
        self._word.Visible = False
        self._word.DisplayAlerts = 0
        return self

    def __exit__(self, *args):
        if self._word:
            try:
                self._word.Quit()
            except Exception:
                pass
        gc.collect()

    def convert(self, input_path: Path, output_path: Path, retry: int = 1) -> Tuple[bool, str]:
        """转换单个文件，失败时自动重试"""
        last_error = ""
        for attempt in range(retry):
            doc = None
            try:
                # 确保输出目录存在
                output_path.parent.mkdir(parents=True, exist_ok=True)

                doc = self._word.Documents.Open(str(input_path), ReadOnly=True)
                doc.ExportAsFixedFormat(
                    OutputFileName=str(output_path),
                    ExportFormat=17,           # wdExportFormatPDF
                    OpenAfterExport=False,
                    OptimizeFor=0,             # wdExportOptimizeForPrint
                    Range=0,                   # wdExportAllDocument
                    Item=0,                    # wdExportDocumentContent
                    IncludeDocProps=True,
                    KeepIRM=True,
                    CreateBookmarks=1,         # wdExportCreateHeadingBookmarks
                    DocStructureTags=True,
                    BitmapMissingFonts=True,
                    UseISO19005_1=False,
                )
                return True, ""
            except Exception as e:
                last_error = str(e)
                if attempt < retry - 1:
                    time.sleep(1)  # 重试前等待1秒
            finally:
                if doc:
                    try:
                        doc.Close(SaveChanges=False)
                    except Exception:
                        pass
        return False, last_error

class LibreOfficeEngine:
    """LibreOffice CLI 引擎"""

    def __init__(self, executable_path: str):
        self.executable = executable_path

    def convert(self, input_path: Path, output_dir: Path, retry: int = 1) -> Tuple[bool, str]:
        """转换单个文件，失败时自动重试"""
        last_error = ""
        output_dir.mkdir(parents=True, exist_ok=True)

        for attempt in range(retry):
            try:
                cmd = [
                    self.executable,
                    "--headless",
                    "--convert-to", "pdf",
                    "--outdir", str(output_dir),
                    str(input_path),
                ]
                result = subprocess.run(
                    cmd,
                    capture_output=True, text=True,
                    timeout=120  # 2分钟超时
                )
                if result.returncode == 0:
                    # LibreOffice 生成的文件名可能与预期不同（扩展名替换）
                    expected = output_dir / (input_path.stem + ".pdf")
                    if expected.exists():
                        return True, ""
                    else:
                        return False, f"PDF 文件未生成: {expected}"
                else:
                    last_error = result.stderr.strip() or "未知错误"
            except subprocess.TimeoutExpired:
                last_error = "转换超时（超过120秒）"
            except Exception as e:
                last_error = str(e)

            if attempt < retry - 1:
                time.sleep(1)
        return False, last_error

# ── 任务发现 ──────────────────────────────────────────────────────────

def discover_tasks(
    directory: Path,
    include_subdirs: bool = False,
    overwrite: bool = False,
    output_dir: Optional[Path] = None,
    extensions: Tuple[str, ...] = WORD_SUPPORTED_EXT,
    pattern: Optional[str] = None,
) -> List[ConvertTask]:
    """
    扫描目录，发现所有需要转换的 Word 文件。

    Args:
        directory: 源目录
        include_subdirs: 是否递归子目录
        overwrite: 是否覆盖已存在的 PDF
        output_dir: 自定义输出目录（None 表示与源文件同目录）
        extensions: 要处理的文件扩展名
        pattern: 文件名过滤模式（如 "*报告*"）
    """
    tasks = []

    if include_subdirs:
        files = directory.rglob("*")
    else:
        files = directory.glob("*")

    for f in sorted(files):
        if not f.is_file():
            continue
        if f.suffix.lower() not in extensions:
            continue
        if pattern and pattern.lower() not in f.name.lower():
            continue

        # 确定输出路径
        if output_dir:
            # 保持相对目录结构
            rel_path = f.relative_to(directory) if include_subdirs else f.name
            pdf_path = output_dir / rel_path.parent / (rel_path.stem + ".pdf")
        else:
            pdf_path = f.with_suffix(".pdf")

        # 检查是否已存在
        if not overwrite and pdf_path.exists():
            # 比较修改时间：如果 PDF 比源文件新，跳过
            if pdf_path.stat().st_mtime >= f.stat().st_mtime:
                continue

        tasks.append(ConvertTask(input_path=f, output_path=pdf_path))

    return tasks

# ── 批量转换器 ────────────────────────────────────────────────────────

class BatchConverter:
    """批量转换器"""

    def __init__(
        self,
        engine: str = "word",
        libreoffice_path: Optional[str] = None,
        workers: int = 4,
        retry: int = 1,
        show_progress: bool = True,
    ):
        self.engine_type = engine
        self.libreoffice_path = libreoffice_path
        self.workers = workers
        self.retry = retry
        self.show_progress = show_progress and HAS_TQDM
        self.log = logging.getLogger("Word2PDF")

    def convert_batch(self, tasks: List[ConvertTask]) -> BatchStats:
        """批量转换"""
        stats = BatchStats(total=len(tasks), start_time=time.time())

        if not tasks:
            self.log.info("没有需要转换的文件。")
            stats.end_time = time.time()
            return stats

        self._print_header(tasks)

        if self.engine_type == "word" and HAS_WIN32COM:
            results = self._convert_with_word_parallel(tasks)
        elif self.engine_type == "libreoffice":
            results = self._convert_with_libreoffice_parallel(tasks)
        else:
            self.log.error("无可用的转换引擎！")
            stats.end_time = time.time()
            return stats

        # 统计结果
        for r in results:
            if r.success:
                stats.success += 1
            else:
                stats.failed += 1
                stats.failed_tasks.append(r.task)

        stats.end_time = time.time()
        self._print_summary(stats)
        return stats

    def _convert_with_word_parallel(self, tasks: List[ConvertTask]) -> List[ConvertResult]:
        """使用 Word 引擎并行转换（每个线程一个 Word 实例）"""
        results: List[ConvertResult] = []

        # Word COM 不能在多线程中共享同一个实例
        # 每个线程需要创建自己的 Word 实例
        max_workers = min(self.workers, len(tasks)) if self.workers > 0 else 1

        # 使用迭代器（带或不带进度条）
        task_iter = tqdm(
            tasks,
            desc="转换进度",
            unit="个",
            ncols=80,
        ) if self.show_progress else tasks

        # Word COM 并行使用 ThreadPoolExecutor
        if max_workers > 1 and len(tasks) > 1:
            with ThreadPoolExecutor(max_workers=max_workers) as executor:
                future_to_task = {
                    executor.submit(self._word_convert_one, task): task
                    for task in tasks
                }
                task_map = {id(t): t for t in tasks}

                if self.show_progress:
                    with tqdm(total=len(tasks), desc="转换进度", unit="个", ncols=80) as pbar:
                        for future in as_completed(future_to_task):
                            task = future_to_task[future]
                            try:
                                result = future.result()
                            except Exception as e:
                                result = ConvertResult(task=task, success=False, error=str(e))
                            results.append(result)
                            if result.success:
                                pbar.set_postfix_str(f"✅ {task.input_path.name}")
                            else:
                                pbar.set_postfix_str(f"❌ {task.input_path.name}")
                            pbar.update(1)
                else:
                    for future in as_completed(future_to_task):
                        task = future_to_task[future]
                        try:
                            result = future.result()
                        except Exception as e:
                            result = ConvertResult(task=task, success=False, error=str(e))
                        results.append(result)
        else:
            for task in task_iter:
                result = self._word_convert_one(task)
                results.append(result)
                if not self.show_progress:
                    status = "✅" if result.success else "❌"
                    self.log.info(f"  {status} {task.input_path.name}")

        return results

    def _word_convert_one(self, task: ConvertTask) -> ConvertResult:
        """单文件 Word 转换（供线程池调用）"""
        start = time.time()
        try:
            with WordEngine() as engine:
                success, error = engine.convert(task.input_path, task.output_path, self.retry)
                return ConvertResult(
                    task=task, success=success, error=error,
                    duration=time.time() - start
                )
        except Exception as e:
            return ConvertResult(
                task=task, success=False, error=str(e),
                duration=time.time() - start
            )

    def _convert_with_libreoffice_parallel(self, tasks: List[ConvertTask]) -> List[ConvertResult]:
        """使用 LibreOffice 引擎并行转换"""
        results: List[ConvertResult] = []
        engine = LibreOfficeEngine(self.libreoffice_path or "soffice")

        # 按输出目录分组（LibreOffice 用目录指定输出）
        for i, task in enumerate(
            tqdm(tasks, desc="转换进度", unit="个", ncols=80)
            if self.show_progress else tasks,
            1
        ):
            start = time.time()
            output_dir = task.output_path.parent
            success, error = engine.convert(task.input_path, output_dir, self.retry)

            # LibreOffice 生成的文件名可能与预期不同，尝试重命名
            if success:
                generated = output_dir / (task.input_path.stem + ".pdf")
                if generated.exists() and generated != task.output_path:
                    try:
                        task.output_path.parent.mkdir(parents=True, exist_ok=True)
                        generated.replace(task.output_path)
                    except Exception:
                        pass

            result = ConvertResult(
                task=task, success=success, error=error,
                duration=time.time() - start
            )
            results.append(result)

            if not self.show_progress:
                status = "✅" if success else "❌"
                self.log.info(f"  [{i}/{len(tasks)}] {status} {task.input_path.name}")

        return results

    def _print_header(self, tasks: List[ConvertTask]):
        """打印转换前信息"""
        total_size = sum(t.input_path.stat().st_size for t in tasks if t.input_path.exists())
        size_mb = total_size / (1024 * 1024)

        self.log.info("=" * 60)
        self.log.info(f"  文件总数: {len(tasks)}")
        self.log.info(f"  总大小:   {size_mb:.1f} MB")
        self.log.info(f"  引擎:     {'Microsoft Word' if self.engine_type == 'word' else 'LibreOffice'}")
        self.log.info(f"  并行数:   {self.workers}" if self.engine_type == "word" else f"  引擎:     LibreOffice")
        self.log.info("=" * 60)
        self.log.info("")

    def _print_summary(self, stats: BatchStats):
        """打印转换结果摘要"""
        self.log.info("")
        self.log.info("=" * 60)
        self.log.info("  转换完成！")
        self.log.info(f"  总计:   {stats.total} 个文件")
        self.log.info(f"  成功:   {stats.success} 个 ✅")
        if stats.failed > 0:
            self.log.info(f"  失败:   {stats.failed} 个 ❌")
        self.log.info(f"  耗时:   {stats.elapsed:.1f} 秒")
        self.log.info(f"  成功率: {stats.success_rate}")
        self.log.info("=" * 60)

        if stats.failed_tasks:
            self.log.info("")
            self.log.info("失败文件列表：")
            for task in stats.failed_tasks:
                self.log.info(f"  ❌ {task.input_path}")

# ── 交互式模式 ────────────────────────────────────────────────────────

def interactive_mode():
    """交互式问答模式"""
    print("=" * 60)
    print(f"  批量 Word 转 PDF 工具 v{VERSION}")
    print("  支持 Microsoft Word / LibreOffice 双引擎")
    print("=" * 60)

    # ── 检测引擎 ──
    word_ok = detect_word()
    lo_path = detect_libreoffice()

    print("\n🔍 系统检测结果：")
    if word_ok:
        print("  ✅ Microsoft Word 已安装（推荐，转换质量最高）")
    else:
        print("  ⚠️  未检测到 Microsoft Word")
    if lo_path:
        print(f"  ✅ LibreOffice 已安装: {lo_path}")
    else:
        print("  ⚠️  未检测到 LibreOffice")

    if not word_ok and not lo_path:
        print("\n❌ 错误：未检测到任何可用的转换引擎！")
        print("  请安装 Microsoft Word 或 LibreOffice 后重试。")
        print("  LibreOffice 免费下载: https://www.libreoffice.org/download/")
        sys.exit(1)

    # ── 选择引擎 ──
    if word_ok and lo_path:
        while True:
            choice = input("\n请选择转换引擎:\n  [1] Microsoft Word（推荐）\n  [2] LibreOffice\n请输入 (1/2): ").strip()
            if choice == "1":
                engine, lo_path = "word", None
                break
            elif choice == "2":
                engine = "libreoffice"
                break
            print("  输入无效，请输入 1 或 2")
    elif word_ok:
        engine = "word"
        print("\n👉 自动选择 Microsoft Word 引擎")
    else:
        engine = "libreoffice"
        print(f"\n👉 自动选择 LibreOffice 引擎 ({lo_path})")

    # ── 选择模式 ──
    while True:
        mode = input("\n请选择转换模式:\n  [1] 转换整个文件夹\n  [2] 转换单个文件\n请输入 (1/2): ").strip()
        if mode in ("1", "2"):
            break
        print("  输入无效，请输入 1 或 2")

    # ── 路径 ──
    if mode == "1":
        default_dir = os.getcwd()
        dir_input = input(f"\n目标文件夹路径（回车 = 当前目录 {default_dir}）: ").strip()
        src_dir = Path(dir_input) if dir_input else Path(default_dir)
        if not src_dir.is_dir():
            print(f"❌ 目录不存在: {src_dir}")
            sys.exit(1)
        input_path = src_dir
    else:
        file_input = input("\nWord 文件路径: ").strip()
        input_path = Path(file_input)
        if not input_path.is_file():
            print(f"❌ 文件不存在: {input_path}")
            sys.exit(1)
        if input_path.suffix.lower() not in WORD_SUPPORTED_EXT:
            print(f"❌ 不支持的文件格式: {input_path.suffix}")
            sys.exit(1)

    # ── 子目录 ──
    include_subdirs = False
    if mode == "1":
        sub_choice = input("\n是否包含子目录？(y/n，默认 n): ").strip().lower()
        include_subdirs = sub_choice == "y"

    # ── 输出目录 ──
    out_choice = input("\n自定义输出目录？（回车 = 与源文件同目录）: ").strip()
    output_dir = Path(out_choice) if out_choice else None
    if output_dir is not None:
        output_dir.mkdir(parents=True, exist_ok=True)

    # ── 覆盖策略 ──
    overw_choice = input("\n覆盖已存在的 PDF？(y/n，默认 n): ").strip().lower()
    overwrite = overw_choice == "y"

    # ── 并行数 ──
    workers = 1
    if engine == "word":
        w_choice = input("\n并行转换线程数（1-8，默认 4，越大越快但占用更多内存）: ").strip()
        if w_choice.isdigit():
            workers = max(1, min(8, int(w_choice)))
        else:
            workers = 4

    # ── 生成任务 ──
    if mode == "1":
        tasks = discover_tasks(
            directory=input_path,
            include_subdirs=include_subdirs,
            overwrite=overwrite,
            output_dir=output_dir,
        )
    else:
        out_path = output_dir / (input_path.stem + ".pdf") if output_dir else input_path.with_suffix(".pdf")
        if not overwrite and out_path.exists():
            print(f"⚠️  PDF 已存在且未开启覆盖: {out_path}")
            sys.exit(0)
        tasks = [ConvertTask(input_path=input_path, output_path=out_path)]

    if not tasks:
        print("\n✅ 没有需要转换的文件（所有 PDF 已是最新）")
        sys.exit(0)

    # ── 预览与确认 ──
    print(f"\n📋 转换预览（共 {len(tasks)} 个文件）：")
    print("-" * 60)
    for i, t in enumerate(tasks[:10]):
        print(f"  {t.input_path.name:40} → {t.output_path.name}")
    if len(tasks) > 10:
        print(f"  ... 还有 {len(tasks) - 10} 个文件")
    print("-" * 60)
    print(f"\n引擎: {'Microsoft Word' if engine == 'word' else 'LibreOffice'}")
    if output_dir:
        print(f"输出目录: {output_dir}")
    if engine == "word":
        print(f"并行数: {workers}")

    confirm = input("\n确认开始转换？(y/n): ").strip().lower()
    if confirm != "y":
        print("已取消。")
        sys.exit(0)

    # ── 执行转换 ──
    log_file = Path.cwd() / f"word2pdf_log_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
    global log
    log = setup_logging(log_file=log_file)

    converter = BatchConverter(
        engine=engine,
        libreoffice_path=lo_path,
        workers=workers,
        retry=2,
        show_progress=True,
    )
    stats = converter.convert_batch(tasks)

    if stats.failed == 0:
        print(f"\n🎉 全部转换成功！日志已保存至: {log_file}")
    else:
        print(f"\n⚠️  部分文件转换失败，详情见日志: {log_file}")

# ── CLI 模式 ──────────────────────────────────────────────────────────

def cli_mode():
    """命令行参数模式"""
    parser = argparse.ArgumentParser(
        description=f"批量 Word 转 PDF 工具 v{VERSION}",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=textwrap.dedent("""\
        示例:
          %(prog)s                                    # 交互式模式
          %(prog)s -i ./docs                          # 转换 docs 目录下所有 Word 文件
          %(prog)s -i ./docs -r                       # 递归子目录
          %(prog)s -i ./docs -o ./pdfs                # 输出到指定目录
          %(prog)s -i report.docx                     # 转换单个文件
          %(prog)s -i ./docs --engine libreoffice     # 使用 LibreOffice
          %(prog)s -i ./docs -w 8 --overwrite         # 8线程并行，覆盖已有PDF
          %(prog)s -i ./docs --retry 3                # 失败重试3次
        """),
    )
    parser.add_argument("-i", "--input", type=str, help="输入路径（文件或目录）")
    parser.add_argument("-o", "--output", type=str, help="输出目录（默认与源文件同目录）")
    parser.add_argument("-r", "--recursive", action="store_true", help="递归处理子目录")
    parser.add_argument("--overwrite", action="store_true", help="覆盖已存在的 PDF")
    parser.add_argument("--engine", choices=["word", "libreoffice"], default=None,
                        help="转换引擎（默认自动检测，Word 优先）")
    parser.add_argument("-w", "--workers", type=int, default=4, help="并行线程数（仅 Word 引擎，默认 4）")
    parser.add_argument("--retry", type=int, default=1, help="失败重试次数（默认 1）")
    parser.add_argument("--no-progress", action="store_true", help="不显示进度条")
    parser.add_argument("--dry-run", action="store_true", help="仅列出待转换文件，不实际执行")
    parser.add_argument("--log", type=str, help="日志文件路径")
    parser.add_argument("-v", "--version", action="version", version=f"%(prog)s v{VERSION}")
    parser.add_argument("-q", "--quiet", action="store_true", help="静默模式（仅输出错误）")

    args = parser.parse_args()

    # 无参数 → 交互模式
    if args.input is None:
        interactive_mode()
        return

    # ── 配置日志 ──
    global log
    log_file = Path(args.log) if args.log else Path.cwd() / f"word2pdf_log_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
    log = setup_logging(log_file=log_file, verbose=not args.quiet)

    # ── 检测引擎 ──
    word_ok = detect_word()
    lo_path = detect_libreoffice()

    if args.engine == "word":
        if not word_ok:
            log.error("❌ 未检测到 Microsoft Word，无法使用 Word 引擎")
            sys.exit(1)
        engine, lo_path = "word", None
    elif args.engine == "libreoffice":
        if not lo_path:
            log.error("❌ 未检测到 LibreOffice，无法使用 LibreOffice 引擎")
            sys.exit(1)
        engine = "libreoffice"
    else:
        # 自动选择
        if word_ok:
            engine = "word"
        elif lo_path:
            engine = "libreoffice"
        else:
            log.error("❌ 未检测到任何可用的转换引擎！")
            log.error("请安装 Microsoft Word 或 LibreOffice 后重试。")
            sys.exit(1)

    # ── 解析路径 ──
    input_path = Path(args.input).resolve()
    output_dir = Path(args.output).resolve() if args.output else None

    if not input_path.exists():
        log.error(f"❌ 路径不存在: {input_path}")
        sys.exit(1)

    # ── 生成任务 ──
    if input_path.is_file():
        if input_path.suffix.lower() not in WORD_SUPPORTED_EXT:
            log.error(f"❌ 不支持的文件格式: {input_path.suffix}")
            log.error(f"支持的格式: {', '.join(WORD_SUPPORTED_EXT)}")
            sys.exit(1)
        out_path = (output_dir / (input_path.stem + ".pdf")) if output_dir else input_path.with_suffix(".pdf")
        tasks = [ConvertTask(input_path=input_path, output_path=out_path)]
    else:
        tasks = discover_tasks(
            directory=input_path,
            include_subdirs=args.recursive,
            overwrite=args.overwrite,
            output_dir=output_dir,
        )

    if not tasks:
        log.info("✅ 没有需要转换的文件。")
        sys.exit(0)

    # ── 预览模式 ──
    if args.dry_run:
        log.info(f"\n📋 待转换文件列表（共 {len(tasks)} 个）：")
        log.info("-" * 60)
        total_size = 0
        for i, t in enumerate(tasks, 1):
            if t.input_path.exists():
                size = t.input_path.stat().st_size
                total_size += size
                log.info(f"  [{i}] {t.input_path.name} ({size/1024:.0f} KB)")
            else:
                log.info(f"  [{i}] {t.input_path.name} (文件不存在!)")
        log.info("-" * 60)
        log.info(f"总大小: {total_size / (1024*1024):.1f} MB")
        log.info(f"引擎: {'Microsoft Word' if engine == 'word' else 'LibreOffice'}")
        if args.output:
            log.info(f"输出目录: {output_dir}")
        log.info(f"\n日志文件: {log_file}")
        return

    # ── 执行转换 ──
    converter = BatchConverter(
        engine=engine,
        libreoffice_path=lo_path,
        workers=args.workers if engine == "word" else 1,
        retry=args.retry,
        show_progress=not args.no_progress,
    )
    stats = converter.convert_batch(tasks)

    # ── 退出码 ──
    sys.exit(0 if stats.failed == 0 else 1)

# ── 入口 ──────────────────────────────────────────────────────────────

if __name__ == "__main__":
    try:
        cli_mode()
    except KeyboardInterrupt:
        print("\n\n⚠️  用户中断操作。")
        sys.exit(130)
    except Exception as e:
        print(f"\n❌ 发生未预期的错误: {e}")
        sys.exit(1)
