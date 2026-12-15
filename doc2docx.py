#!/usr/bin/env python3
"""
doc2docx.py - 將舊版 Word (.doc) 轉換為 .docx，支援單檔與資料夾批次轉換。

轉換引擎（依保真度排序，預設自動選擇）：
  1. word         本機安裝的 Microsoft Word 2010 以上（僅 Windows，需 pip install pywin32）
  2. libreoffice  LibreOffice（Windows / macOS / Linux），版面可能與 Word 有差異

用法：
  python doc2docx.py 報告.doc                     輸出到目前路徑
  python doc2docx.py 報告.doc -o D:\\out           輸出到指定資料夾
  python doc2docx.py 報告.doc -o D:\\out\\新名稱.docx 指定輸出檔名
  python doc2docx.py D:\\舊文件 -o D:\\out          批次轉換資料夾
  python doc2docx.py D:\\舊文件 -o D:\\out -r       含子資料夾，並保留目錄結構

原始 .doc 一律以唯讀方式開啟，不會被修改。
結束代碼：0 = 全部成功或略過，1 = 有檔案轉換失敗，2 = 參數或環境錯誤。
"""

import argparse
import os
import re
import shutil
import subprocess
import sys
import tempfile
import uuid
from pathlib import Path


class ConvertError(Exception):
    """單一檔案轉換失敗，批次作業會繼續處理下一個檔案。"""


class EngineUnavailable(Exception):
    """此電腦無法使用該轉換引擎。"""


def normalize(text):
    """去除空白與控制字元，只留下用來比對的實際文字。"""
    return re.sub(r"[\s\x00-\x1f]+", "", text or "")


# --------------------------------------------------------------------------
# 引擎 1：Microsoft Word
# --------------------------------------------------------------------------
class WordEngine:
    WD_ALERTS_NONE = 0
    WD_DO_NOT_SAVE = 0
    WD_FORMAT_DOCX = 12          # wdFormatXMLDocument
    WD_STATISTIC_PAGES = 2
    MSO_DISABLE_MACROS = 3       # msoAutomationSecurityForceDisable

    # 有密碼的檔案會因密碼錯誤而直接失敗，不會跳出對話框卡住批次；
    # 沒有密碼的檔案會忽略此值。
    DUMMY_PASSWORD = "?no-password?"

    COUNTS = {
        "頁數": lambda d: d.ComputeStatistics(WordEngine.WD_STATISTIC_PAGES),
        "表格": lambda d: d.Tables.Count,
        "內嵌圖片/物件": lambda d: d.InlineShapes.Count,
        "浮動圖形": lambda d: d.Shapes.Count,
        "註腳": lambda d: d.Footnotes.Count,
        "章節附註": lambda d: d.Endnotes.Count,
        "註解": lambda d: d.Comments.Count,
        "追蹤修訂": lambda d: d.Revisions.Count,
        "節": lambda d: d.Sections.Count,
        "書籤": lambda d: d.Bookmarks.Count,
    }

    def __init__(self):
        if sys.platform != "win32":
            raise EngineUnavailable("Microsoft Word 引擎僅支援 Windows")
        try:
            import pywintypes
            import win32com.client
        except ImportError:
            raise EngineUnavailable("缺少 pywin32，請執行：pip install pywin32") from None
        self._client = win32com.client
        self._com_error = pywintypes.com_error
        self._app = None
        self._start()
        self.name = f"{self._app.Name} {self._app.Version}"

    def _start(self):
        try:
            # DispatchEx 會啟動獨立的 Word，不影響使用者已開啟的 Word 視窗
            self._app = self._client.DispatchEx("Word.Application")
        except self._com_error as e:
            raise EngineUnavailable(f"無法啟動 Microsoft Word：{self._message(e)}") from None
        self._app.Visible = False
        self._app.DisplayAlerts = self.WD_ALERTS_NONE
        self._app.AutomationSecurity = self.MSO_DISABLE_MACROS

    def _restart_if_dead(self):
        try:
            self._app.Version
        except Exception:
            self._start()

    @staticmethod
    def _message(e):
        info = getattr(e, "excepinfo", None)
        text = info[2] if info and len(info) > 2 and info[2] else str(e)
        return " ".join(str(text).split())

    def _open(self, path):
        # 依序為 FileName, ConfirmConversions, ReadOnly, AddToRecentFiles, PasswordDocument
        return self._app.Documents.Open(str(path), False, True, False, self.DUMMY_PASSWORD)

    def convert(self, src, dst):
        # 暫存檔放在目的資料夾，讓 Word 以正確的位置處理相對連結，
        # 完成後才改名，因此中途失敗不會留下壞檔或破壞既有檔案。
        tmp = dst.parent / f"~{uuid.uuid4().hex}.docx"
        doc = None
        try:
            doc = self._open(src)
            # 不指定 CompatibilityMode，Word 會保留文件原本的相容模式，
            # 避免套用新版排版規則造成版面位移。
            # 依序為 FileName, FileFormat, LockComments, Password, AddToRecentFiles
            doc.SaveAs2(str(tmp), self.WD_FORMAT_DOCX, False, "", False)
            doc.Close(self.WD_DO_NOT_SAVE)
            doc = None
            os.replace(tmp, dst)
        except self._com_error as e:
            raise ConvertError(self._message(e)) from None
        finally:
            self._close_quietly(doc)
            tmp.unlink(missing_ok=True)
            self._restart_if_dead()

    def _close_quietly(self, doc):
        if doc is not None:
            try:
                doc.Close(self.WD_DO_NOT_SAVE)
            except Exception:
                pass

    def _snapshot(self, path):
        doc = self._open(path)
        try:
            try:
                doc.ActiveWindow.View.ShowRevisionsAndComments = True
            except Exception:
                pass
            # StoryRanges 涵蓋本文、頁首頁尾、文字方塊、註腳、註解
            texts = {}
            for story in doc.StoryRanges:
                while story is not None:
                    kind = story.StoryType
                    texts[kind] = texts.get(kind, "") + normalize(story.Text)
                    story = story.NextStoryRange
            counts = {}
            for label, read in self.COUNTS.items():
                try:
                    counts[label] = read(doc)
                except Exception:
                    counts[label] = None
            return {k: v for k, v in texts.items() if v}, counts
        finally:
            self._close_quietly(doc)

    def compare(self, src, dst):
        """重新開啟新舊兩個檔案比對，回傳差異清單。"""
        try:
            old_text, old_counts = self._snapshot(src)
            new_text, new_counts = self._snapshot(dst)
        except self._com_error as e:
            self._restart_if_dead()
            return [f"無法完成比對（{self._message(e)}）"]
        diffs = []
        if old_text != new_text:
            diffs.append("文字內容不一致")
        for label, old in old_counts.items():
            new = new_counts[label]
            if old is None or new is None:
                diffs.append(f"{label}無法比對")
            elif old != new:
                diffs.append(f"{label} {old} → {new}")
        return diffs

    def close(self):
        try:
            self._app.Quit(self.WD_DO_NOT_SAVE)
        except Exception:
            pass


# --------------------------------------------------------------------------
# 引擎 2：LibreOffice
# --------------------------------------------------------------------------
class LibreOfficeEngine:
    TIMEOUT = 300  # 單次轉換秒數上限

    def __init__(self):
        self._exe = self._find()
        if not self._exe:
            raise EngineUnavailable("找不到 LibreOffice，請至 https://www.libreoffice.org 下載安裝")
        self.name = "LibreOffice"
        # 使用獨立設定檔，避免與使用者已開啟的 LibreOffice 互相干擾
        self._profile = tempfile.mkdtemp(prefix="doc2docx_profile_")

    @staticmethod
    def _find():
        for name in ("soffice", "libreoffice"):
            found = shutil.which(name)
            if found:
                return found
        candidates = [Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")]
        for var in ("ProgramFiles", "ProgramFiles(x86)"):
            if os.environ.get(var):
                candidates.append(Path(os.environ[var]) / "LibreOffice/program/soffice.com")
        return next((str(p) for p in candidates if p.is_file()), None)

    def _run(self, src, out_dir, target):
        cmd = [
            self._exe, "--headless", "--norestore", "--nolockcheck",
            f"-env:UserInstallation={Path(self._profile).as_uri()}",
            "--convert-to", target, "--outdir", str(out_dir), str(src),
        ]
        try:
            r = subprocess.run(cmd, stdin=subprocess.DEVNULL, stdout=subprocess.PIPE,
                               stderr=subprocess.STDOUT, timeout=self.TIMEOUT,
                               # 由 GUI 執行時，避免 Windows 跳出黑色主控台視窗
                               creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        except subprocess.TimeoutExpired:
            raise ConvertError(f"LibreOffice 超過 {self.TIMEOUT} 秒未完成") from None
        # LibreOffice 轉換失敗時仍可能回傳 0，因此以輸出檔是否存在為準
        out = Path(out_dir) / f"{src.stem}.{target.split(':')[0]}"
        if not out.is_file() or (out.stat().st_size == 0 and out.suffix == ".docx"):
            log = r.stdout.decode(errors="replace").strip().splitlines()
            detail = f"：{log[-1]}" if log else ""
            raise ConvertError(f"LibreOffice 無法轉換（檔案可能損毀或有密碼保護）{detail}")
        return out

    def convert(self, src, dst):
        # 必須直接輸出到目的資料夾：LibreOffice 依輸出位置改寫相對連結，
        # 若先輸出到別層資料夾再搬移，連結會失效。
        # 輸出檔名固定為「來源主檔名.docx」，同名舊檔先移開，失敗時還原。
        out = dst.parent / f"{src.stem}.docx"
        backup = None
        if out.exists():
            backup = dst.parent / f"~{uuid.uuid4().hex}.bak"
            os.replace(out, backup)
        done = False
        try:
            self._run(src, dst.parent, "docx:MS Word 2007 XML")
            os.replace(out, dst)
            done = True
        finally:
            if not done:
                out.unlink(missing_ok=True)
            if backup:
                if done and out == dst:
                    backup.unlink()
                else:
                    os.replace(backup, out)

    def _text(self, path):
        with tempfile.TemporaryDirectory(prefix="doc2docx_") as tmp:
            out = self._run(path, tmp, "txt:Text (encoded):UTF8")
            return normalize(out.read_text(encoding="utf-8-sig", errors="replace"))

    def compare(self, src, dst):
        try:
            same = self._text(src) == self._text(dst)
        except ConvertError as e:
            return [f"無法完成比對（{e}）"]
        return [] if same else ["本文文字不一致"]

    def close(self):
        shutil.rmtree(self._profile, ignore_errors=True)


# --------------------------------------------------------------------------
# 主流程
# --------------------------------------------------------------------------
ENGINES = {"word": WordEngine, "libreoffice": LibreOfficeEngine}


def create_engine(choice):
    """回傳 (引擎, 提醒訊息清單)。"""
    reasons, notices = [], []
    for key in (ENGINES if choice == "auto" else [choice]):
        try:
            engine = ENGINES[key]()
        except EngineUnavailable as e:
            reasons.append(str(e))
            continue
        if reasons:
            notices.append(f"未使用 Microsoft Word：{reasons[0]}")
        if key == "libreoffice":
            notices.append("LibreOffice 的版面（分頁、字型、浮動圖形）可能與 Word 有差異；"
                           "要求版面一致時請改用 Microsoft Word 引擎。")
        return engine, notices
    raise EngineUnavailable("\n  ".join(["沒有可用的轉換引擎："] + reasons))


def is_doc(path):
    # "~$" 開頭的是 Word 開啟檔案時產生的鎖定檔，不是文件
    return path.is_file() and path.suffix.lower() == ".doc" and not path.name.startswith("~$")


def build_jobs(src, output, recursive):
    """回傳 [(來源檔, 目的檔), ...]"""
    out = Path(output).expanduser().resolve() if output else Path.cwd()
    if src.is_file():
        if src.suffix.lower() != ".doc":
            raise ValueError(f"輸入檔不是 .doc：{src}")
        if out.suffix.lower() == ".docx" and not out.is_dir():
            return [(src, out)]
        return [(src, out / f"{src.stem}.docx")]
    if not src.is_dir():
        raise ValueError(f"找不到輸入檔案或資料夾：{src}")
    if out.is_file() or out.suffix.lower() == ".docx":
        raise ValueError("輸入為資料夾時，-o 必須是資料夾")
    files = sorted(p for p in (src.rglob("*") if recursive else src.iterdir()) if is_doc(p))
    return [(p, (out / p.relative_to(src)).with_suffix(".docx")) for p in files]


def has_macros(path):
    """偵測 OLE 目錄中的 VBA 專案；.docx 格式本身無法存放巨集。"""
    return "_VBA_PROJECT".encode("utf-16-le") in path.read_bytes()


# convert_one 的結果狀態
OK, REVIEW, SKIPPED, FAILED = "ok", "review", "skipped", "failed"


def convert_one(engine, src, dst, overwrite, verify):
    """轉換單一檔案，回傳 (狀態, 說明)。任何錯誤都只影響這個檔案，不會中斷批次。"""
    if dst.exists() and not overwrite:
        return SKIPPED, f"已存在 {dst}"
    try:
        dst.parent.mkdir(parents=True, exist_ok=True)
        notes = ["含 VBA 巨集，.docx 無法保留"] if has_macros(src) else []
        engine.convert(src, dst)
    except (ConvertError, EngineUnavailable, OSError) as e:
        return FAILED, str(e)
    except Exception as e:
        return FAILED, f"{type(e).__name__}: {e}"
    if verify:
        try:
            notes += engine.compare(src, dst)
        except Exception as e:
            notes.append(f"無法完成比對（{e}）")
    return (REVIEW, "；".join(notes)) if notes else (OK, "比對一致" if verify else "")


def run(jobs, engine, overwrite, verify):
    ok, skipped, failed, review = 0, 0, [], []
    for i, (src, dst) in enumerate(jobs, 1):
        print(f"[{i}/{len(jobs)}] {src.name} ... ", end="", flush=True)
        status, note = convert_one(engine, src, dst, overwrite, verify)
        if status == SKIPPED:
            skipped += 1
            print(f"略過（{note}，需覆寫請加 --overwrite）")
        elif status == FAILED:
            failed.append((src, note))
            print(f"失敗：{note}")
        else:
            ok += 1
            if status == REVIEW:
                review.append((dst, note))
                print(f"完成，需人工確認：{note}")
            else:
                print("完成" + (f"，{note}" if note else ""))

    print(f"\n成功 {ok}，略過 {skipped}，失敗 {len(failed)}")
    if review:
        print("\n需人工確認：")
        for path, note in review:
            print(f"  {path}\n    {note}")
    if failed:
        print("\n轉換失敗：")
        for path, reason in failed:
            print(f"  {path}\n    {reason}")
    return 1 if failed else 0


def main():
    for stream in (sys.stdout, sys.stderr):
        # 主控台編碼（如 cp950）無法顯示的檔名字元以 ? 代替，避免程式中斷
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(errors="replace")

    ap = argparse.ArgumentParser(description="將舊版 Word .doc 轉換為 .docx（單檔或資料夾批次）")
    ap.add_argument("input", help="輸入的 .doc 檔案或資料夾")
    ap.add_argument("-o", "--output", help="輸出資料夾；單檔時也可指定 .docx 檔名（預設：目前路徑）")
    ap.add_argument("-r", "--recursive", action="store_true", help="批次時包含子資料夾")
    ap.add_argument("--overwrite", action="store_true", help="覆寫已存在的 .docx（預設略過）")
    ap.add_argument("--engine", choices=["auto", *ENGINES], default="auto", help="轉換引擎（預設 auto）")
    ap.add_argument("--no-verify", action="store_true", help="不做轉換後比對，速度較快")
    args = ap.parse_args()

    try:
        jobs = build_jobs(Path(args.input).expanduser().resolve(), args.output, args.recursive)
        if not jobs:
            raise ValueError("資料夾內沒有 .doc 檔案" + ("" if args.recursive else "（含子資料夾請加 -r）"))
        engine, notices = create_engine(args.engine)
    except (ValueError, EngineUnavailable) as e:
        print(f"錯誤：{e}", file=sys.stderr)
        return 2

    for notice in notices:
        print(f"[注意] {notice}")
    print(f"轉換引擎：{engine.name}\n")
    try:
        return run(jobs, engine, args.overwrite, not args.no_verify)
    except KeyboardInterrupt:
        print("\n已中斷")
        return 130
    finally:
        engine.close()


if __name__ == "__main__":
    sys.exit(main())
