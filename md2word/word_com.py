import json
import os
import shutil
import subprocess
import sys
from pathlib import Path
from tempfile import TemporaryDirectory

from .fields import clear_update_flags
from .timing import TIMING_FILE, collect, include_worker, step


_TIMEOUT = 120
_WORD_UNAVAILABLE = 4


def convert_doc(source: Path) -> Path:
    """用 Word 将 .doc 转换成同名 .docx。"""
    source = source.resolve()
    if source.suffix.lower() != ".doc":
        raise ValueError("输入文件的扩展名必须为 .doc。")
    if not source.is_file():
        raise FileNotFoundError(f"找不到输入文件 {source}。")
    output = source.with_suffix(".docx")
    if output.exists():
        raise FileExistsError(f"输出文件 {output} 已存在。")
    if sys.platform != "win32":
        raise OSError("转换 .doc 需要 Windows 和 Microsoft Word。")

    from pywintypes import com_error
    from win32com.client import DispatchEx

    try:
        with TemporaryDirectory(prefix="md2word-", dir=output.parent) as temp_dir:
            staged = Path(temp_dir) / output.name
            # 使用独立的 Word 实例，转换完成后只退出该实例。
            word = DispatchEx("Word.Application")
            try:
                word.Visible = False
                word.DisplayAlerts = 0
                document = word.Documents.Open(
                    str(source), ReadOnly=True, AddToRecentFiles=False
                )
                try:
                    document.SaveAs2(str(staged), FileFormat=16, AddToRecentFiles=False)
                finally:
                    document.Close(SaveChanges=0)
            finally:
                word.Quit(SaveChanges=0)
            # Windows 上的重命名会在目标已存在时报错。
            staged.rename(output)
    except com_error as error:
        detail = (error.excepinfo and error.excepinfo[2]) or error.strerror
        raise OSError(f"Word 转换失败（{detail}）。") from error

    return output


def _update_page_stories(document):
    for section in document.Sections:
        for stories in (section.Headers, section.Footers):
            for i in range(1, 4):
                story = stories(i)
                if story.Exists and not story.LinkToPrevious:
                    story.Range.Fields.Update()


def _update_and_export(source, output, pdf, identity):
    import win32api
    import win32con
    import win32process
    from pywintypes import com_error
    from win32com.client import DispatchEx

    existing = set(win32process.EnumProcesses())
    try:
        with step("启动 Word 进程"):
            word = DispatchEx("Word.Application")
    except com_error as error:
        if error.hresult in (-2147221164, -2147221005):
            return _WORD_UNAVAILABLE
        raise
    owned = False
    blank = None
    try:
        with step("确认独立 Word 进程"):
            # Word.Application 没有 Hwnd，先用隐藏窗口证明实例和 PID 的对应关系。
            blank = word.Documents.Add(Visible=False)
            _, pid = win32process.GetWindowThreadProcessId(blank.ActiveWindow.Hwnd)
            if not pid or pid in existing or word.Documents.Count != 1:
                raise OSError("无法取得独立的 Word 实例。")
            owned = True
            handle = win32api.OpenProcess(win32con.PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
            try:
                created = win32process.GetProcessTimes(handle)["CreationTime"].isoformat()
            finally:
                handle.Close()
            identity.write_text(json.dumps({"pid": pid, "created": created}), encoding="utf-8", newline="\n")
        with step("关闭探测文档"):
            blank.Close(SaveChanges=0)
        blank = None
        word.Visible = False
        word.DisplayAlerts = 0
        word.AutomationSecurity = 3
        with step("打开 Word 文档"):
            document = word.Documents.Open(str(source), ReadOnly=True, AddToRecentFiles=False,
                                           ConfirmConversions=False, Visible=False)
        try:
            with step("Fields.Update 第 1 轮"):
                document.Fields.Update()
            tocs = [document.TablesOfContents(i) for i in range(1, document.TablesOfContents.Count + 1)]
            with step("TablesOfContents.Update", detail=f"{len(tocs)} 个目录"):
                for toc in tocs:
                    toc.Update()
            with step("Word 重新分页第 1 轮"):
                document.Repaginate()
            with step("Fields.Update 第 2 轮"):
                document.Fields.Update()
            with step("重置目录直接格式"):
                # Word 生成条目时会另写直接缩进，重置后按模板的目录样式排版。
                for toc in tocs:
                    toc.Range.ParagraphFormat.Reset()
                    toc.Range.Font.Reset()
            with step("Word 重新分页第 2 轮"):
                document.Repaginate()
            with step("TablesOfContents.UpdatePageNumbers"):
                for toc in tocs:
                    toc.UpdatePageNumbers()
            with step("Fields.Update 页眉页脚"):
                _update_page_stories(document)
            with step("Word 保存 DOCX"):
                document.SaveAs2(str(output), FileFormat=16, AddToRecentFiles=False)
            with step("Word 导出 PDF"):
                document.ExportAsFixedFormat(str(pdf), ExportFormat=17, OpenAfterExport=False, CreateBookmarks=1)
        finally:
            with step("关闭 Word 文档"):
                document.Close(SaveChanges=0)
    finally:
        try:
            if blank is not None:
                with step("关闭探测文档"):
                    blank.Close(SaveChanges=0)
        finally:
            if owned:
                with step("退出 Word"):
                    word.Quit(SaveChanges=0)
    return 0


def _terminate_owned(identity):
    import win32api
    import win32con
    import win32event
    import win32process
    from pywintypes import error as win_error

    try:
        record = json.loads(identity.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return "尚无经确认的 Word PID"
    pid = record["pid"]
    rights = win32con.PROCESS_QUERY_LIMITED_INFORMATION | win32con.PROCESS_TERMINATE | win32con.SYNCHRONIZE
    try:
        handle = win32api.OpenProcess(rights, False, pid)
    except win_error as error:
        if error.winerror == 87:
            return f"PID {pid} 已退出"
        return f"无法打开 PID {pid}，{error}"
    try:
        if win32process.GetProcessTimes(handle)["CreationTime"].isoformat() != record["created"]:
            return f"PID {pid} 已被复用"
        if win32event.WaitForSingleObject(handle, 0) != win32event.WAIT_OBJECT_0:
            win32api.TerminateProcess(handle, 1)
            if win32event.WaitForSingleObject(handle, 5000) != win32event.WAIT_OBJECT_0:
                return f"PID {pid} 已请求终止，尚未确认退出"
        return f"本次 Word PID {pid} 已结束"
    finally:
        handle.Close()


def _libreoffice_pdf(source, pdf):
    executable = shutil.which("soffice")
    if executable is None and sys.platform == "win32":
        for key in ("ProgramFiles", "ProgramFiles(x86)"):
            if (root := os.environ.get(key)) and (candidate := Path(root, "LibreOffice", "program", "soffice.exe")).is_file():
                executable = str(candidate)
                break
    if executable is None:
        raise OSError("找不到 Microsoft Word 或 LibreOffice，无法导出 PDF。")
    with TemporaryDirectory(prefix="md2word-lo-", dir=pdf.parent) as temporary:
        directory = Path(temporary)
        result = subprocess.run(
            [executable, f"-env:UserInstallation={(directory / 'profile').as_uri()}", "--headless",
             "--convert-to", "pdf", "--outdir", str(directory), str(source)],
            capture_output=True, encoding="utf-8", errors="replace", timeout=_TIMEOUT,
        )
        created = directory / source.with_suffix(".pdf").name
        if result.returncode or not created.is_file():
            raise OSError(f"LibreOffice 导出 PDF 失败。{result.stderr.strip() or result.stdout.strip()}")
        created.replace(pdf)


def export(source: Path, output: Path, pdf: Path) -> bool:
    """更新并导出。返回是否由 Word 更新了 DOCX。"""
    source, output, pdf = (path.resolve() for path in (source, output, pdf))
    if sys.platform == "win32":
        with TemporaryDirectory(prefix="md2word-word-", dir=output.parent) as temporary:
            identity = Path(temporary) / "process.json"
            try:
                with step("Word 子进程"):
                    result = subprocess.run(
                        [sys.executable, "-X", "utf8", "-m", "md2word.word_com",
                         str(source), str(output), str(pdf), str(identity)],
                        capture_output=True, encoding="utf-8", errors="replace", timeout=_TIMEOUT,
                        creationflags=subprocess.CREATE_NO_WINDOW,
                    )
                    include_worker(identity.with_name(TIMING_FILE))
            except subprocess.TimeoutExpired as error:
                with step("超时后回收 Word 进程"):
                    detail = _terminate_owned(identity)
                raise OSError(f"Word 后台更新超过 {_TIMEOUT} 秒。{detail}。") from error
            if result.returncode == 0:
                with step("清除更新域标记"):
                    clear_update_flags(output)
                return True
            if result.returncode != _WORD_UNAVAILABLE:
                raise OSError(f"Word 后台更新失败。{result.stderr.strip() or result.stdout.strip()}")
    try:
        with step("LibreOffice 回退导出 PDF"):
            _libreoffice_pdf(source, pdf)
    except subprocess.TimeoutExpired as error:
        raise OSError(f"LibreOffice 导出超过 {_TIMEOUT} 秒。") from error
    return False


if __name__ == "__main__":
    args = [Path(value) for value in sys.argv[1:]]
    with collect("word_com") as timing:
        try:
            code = _update_and_export(*args)
        except Exception as error:
            print(error, file=sys.stderr)
            code = 3
    if len(args) == 4:
        timing.write(args[-1].with_name(TIMING_FILE))
    sys.exit(code)
