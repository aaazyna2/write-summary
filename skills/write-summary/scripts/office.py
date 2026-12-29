# /// script
# requires-python = ">=3.10"
# dependencies = ["pypdfium2", "pillow", "pywin32; sys_platform == 'win32'"]
# ///
"""调用本机 Word/Excel/PowerPoint、WPS 或 LibreOffice：转换旧格式、渲染成图片供目检。

  office.py convert --input 旧表.doc --out-dir <目录>          转成 docx/xlsx/pptx
  office.py render  --input 成稿.docx --out-dir <目录>         转成 PDF 与逐页 PNG，并报告页数

始终先复制到临时目录再打开，原文件不会被 Office 触碰。
"""
import sys

sys.dont_write_bytecode = True
import argparse
import shutil
import subprocess
import tempfile
from pathlib import Path

from common import EXCEL_NEW, EXCEL_OLD, PPT_NEW, PPT_OLD, WORD_NEW, WORD_OLD, die, safe_output, setup

KINDS = [("word", WORD_NEW | WORD_OLD, ".docx", ("Word.Application", "KWPS.Application")),
         ("excel", EXCEL_NEW | EXCEL_OLD, ".xlsx", ("Excel.Application", "KET.Application")),
         ("ppt", PPT_NEW | PPT_OLD, ".pptx", ("PowerPoint.Application", "KWPP.Application"))]


def kind_of(path):
    for name, suffixes, target, apps in KINDS:
        if path.suffix.lower() in suffixes:
            return name, target, apps
    die(f"不支持的格式：{path.suffix}")


def soffice():
    found = shutil.which("soffice") or shutil.which("libreoffice")
    for path in (r"C:\Program Files\LibreOffice\program\soffice.exe",
                 "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        found = found or (path if Path(path).exists() else None)
    return found


def by_com(source, target, kind, prog_ids):
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    errors = []
    for prog_id in prog_ids:
        app = doc = None
        try:
            app = win32com.client.DispatchEx(prog_id)
            try:
                app.AutomationSecurity = 3  # 禁用宏
            except Exception:
                pass
            pdf = target.suffix == ".pdf"
            if kind == "word":
                app.Visible, app.DisplayAlerts = False, 0
                doc = app.Documents.Open(str(source), ConfirmConversions=False, ReadOnly=True,
                                         AddToRecentFiles=False, PasswordDocument="?")
                doc.SaveAs2(str(target), FileFormat=17 if pdf else 16)
                doc.Close(False)
            elif kind == "excel":
                app.Visible, app.DisplayAlerts = False, False
                doc = app.Workbooks.Open(str(source), UpdateLinks=0, ReadOnly=True, Password="?")
                if pdf:
                    app.CalculateFull()
                    doc.ExportAsFixedFormat(0, str(target))
                else:
                    doc.SaveAs(str(target), FileFormat=51)
                doc.Close(False)
            else:
                doc = app.Presentations.Open(str(source), ReadOnly=True, WithWindow=False)
                doc.SaveAs(str(target), 32 if pdf else 24)
                doc.Close()
            doc = None
            if target.exists():
                return
        except Exception as error:
            errors.append(f"{prog_id}: {error}")
        finally:
            try:
                if doc is not None:
                    doc.Close(False) if kind != "ppt" else doc.Close()
            except Exception:
                pass
            try:
                if app is not None and (kind != "ppt" or app.Presentations.Count == 0):
                    app.Quit()
            except Exception:
                pass
    raise RuntimeError("；".join(errors) or "没有可用的 Office")


def transform(source, target):
    """把 source 转成 target（按 target 后缀决定格式）。成功返回 target。"""
    source, target = Path(source).resolve(), Path(target).resolve()
    kind, _, prog_ids = kind_of(source)
    problems = []
    with tempfile.TemporaryDirectory(prefix="xzj_", ignore_cleanup_errors=True) as temp:
        copy = Path(temp) / ("in" + source.suffix)
        shutil.copyfile(source, copy)
        made = Path(temp) / ("out" + target.suffix)
        if sys.platform == "win32":
            try:
                by_com(copy, made, kind, prog_ids)
            except Exception as error:
                problems.append(str(error))
        if not made.exists() and soffice():
            produced = Path(temp) / "lo" / ("in" + target.suffix)
            try:
                result = subprocess.run([soffice(), "--headless", "--convert-to", target.suffix[1:], "--outdir",
                                         str(produced.parent), str(copy)], capture_output=True, timeout=180)
                note = result.stderr.decode("utf-8", "replace")[:200]
            except subprocess.TimeoutExpired:
                note = "转换超过 3 分钟，已停止"
            if produced.exists():
                made = produced
            else:
                problems.append("LibreOffice: " + note)
        if not made.exists():
            raise RuntimeError("本机 Office/WPS/LibreOffice 都没能打开它（可能加密或损坏）。" + "；".join(problems)[:400])
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(made, target)
    return target


def render_pdf(pdf, out_dir, stem, pages=None, scale=1.6):
    import pypdfium2
    document = pypdfium2.PdfDocument(str(pdf))
    total, images = len(document), []
    for number in range(min(total, pages or total)):
        path = Path(out_dir) / f"{stem}_第{number + 1}页.png"
        document[number].render(scale=scale).to_pil().save(path)
        images.append(path)
    document.close()
    return total, images


def main():
    setup()
    parser = argparse.ArgumentParser(description="Office 格式转换与渲染")
    parser.add_argument("action", choices=["convert", "render"])
    parser.add_argument("--input", required=True)
    parser.add_argument("--out-dir", required=True)
    parser.add_argument("--pages", type=int, default=6, help="最多渲染几页图片")
    args = parser.parse_args()
    source, out_dir = Path(args.input).resolve(), Path(args.out_dir).resolve()
    if not source.is_file():
        die(f"文件不存在：{source}")
    out_dir.mkdir(parents=True, exist_ok=True)
    try:
        if args.action == "convert":
            target = safe_output(out_dir / (source.stem + kind_of(source)[1]), [source])
            print(f"已转换：{transform(source, target)}")
        else:
            pdf = source if source.suffix.lower() == ".pdf" else transform(source, out_dir / (source.stem + "_预览.pdf"))
            total, images = render_pdf(pdf, out_dir, source.stem, args.pages)
            print(f"共 {total} 页，已渲染 {len(images)} 页：")
            for image in images:
                print(image)
    except RuntimeError as error:
        die(str(error))


if __name__ == "__main__":
    main()
