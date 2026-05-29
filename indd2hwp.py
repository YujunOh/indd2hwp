"""
InDesign → HWP 변환기 (GUI)
더블클릭으로 실행 가능. 한컴오피스 필요.

지원: PDF, IDML, HTML, RTF, TXT, JPG/PNG/BMP/TIFF/GIF
"""

import os
import shutil
import sys
import tempfile
import time
import zipfile
import threading
import traceback
import tkinter as tk
from tkinter import filedialog, ttk, messagebox
from xml.etree import ElementTree as ET


# ═══════════════════════════════════════════════════════════════════
#  의존성 체크
# ═══════════════════════════════════════════════════════════════════

def check_dependencies():
    """시작 시 필수 패키지를 확인하고 없으면 안내 메시지를 표시한다."""
    missing = set()
    try:
        import fitz  # noqa: F401
    except ImportError:
        missing.add("PyMuPDF  (pip install PyMuPDF)")
    try:
        import win32com.client  # noqa: F401
    except ImportError:
        missing.add("pywin32  (pip install pywin32)")
    try:
        import pythoncom  # noqa: F401
    except ImportError:
        missing.add("pywin32  (pip install pywin32)")
    if missing:
        msg = (
            "실행에 필요한 환경이 준비되지 않았습니다.\n\n"
            "[필수 Python 패키지]\n"
            + "\n".join(f"  - {m}" for m in sorted(missing))
            + "\n\n[추가 조건]\n"
              "  - Windows 환경\n"
              "  - 한컴오피스 한/글 설치\n"
              "  - 자동화가 처음이면 한/글을 한 번 직접 실행\n"
            + "\n터미널에서 패키지를 설치한 뒤 다시 실행하세요."
        )
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror("필수 패키지 누락", msg)
        root.destroy()
        sys.exit(1)


# ═══════════════════════════════════════════════════════════════════
#  상수
# ═══════════════════════════════════════════════════════════════════

PAPER_SIZES = {
    "A5 (148×210mm)": (148, 210),
    "A4 (210×297mm)": (210, 297),
    "A3 (297×420mm)": (297, 420),
    "B5 (176×250mm)": (176, 250),
    "B4 (250×353mm)": (250, 353),
    "Letter (216×279mm)": (216, 279),
    "Legal (216×356mm)": (216, 356),
}

AUTO_PAPER_LABEL = "자동 (원본 기준)"
DEFAULT_PAPER_LABEL = "A4 (210×297mm)"
PAPER_SIZE_OPTIONS = [AUTO_PAPER_LABEL, *PAPER_SIZES.keys()]

FORMAT_INFO = [
    # (확장자들, 이름, 변환방식, 레이아웃, 편집, 설명, 색상, 카테고리)
    ([".pdf"], "PDF", "이미지 기반",
     "완벽 보존", "불가 (이미지)",
     "페이지별 고해상도 이미지로 변환 [추천]", "#e8f5e9", "image"),
    ([".idml"], "IDML", "텍스트 추출",
     "보존 안 됨", "가능 (텍스트)",
     "InDesign XML에서 텍스트+서식 추출", "#fff8e1", "idml"),
    ([".html", ".htm"], "HTML", "한컴 변환",
     "부분 보존", "가능 (텍스트+표)",
     "한컴오피스가 직접 열어서 HWP 저장", "#e3f2fd", "openable"),
    ([".rtf"], "RTF", "한컴 변환",
     "서식 보존", "가능 (서식 포함)",
     "한컴오피스가 직접 열어서 HWP 저장", "#e3f2fd", "openable"),
    ([".txt"], "TXT", "한컴 변환",
     "없음", "가능 (텍스트만)",
     "한컴오피스가 직접 열어서 HWP 저장", "#e3f2fd", "openable"),
    ([".jpg", ".jpeg", ".png", ".bmp", ".tiff", ".tif", ".gif"],
     "이미지", "이미지 삽입",
     "원본 그대로", "불가 (이미지)",
     "이미지를 HWP 페이지에 그대로 삽입", "#fce4ec", "image_direct"),
]


def get_format_info(ext):
    ext = ext.lower()
    for exts, name, mode, layout, edit, desc, color, cat in FORMAT_INFO:
        if ext in exts:
            return {
                "name": name, "mode": mode, "layout": layout,
                "editable": edit, "desc": desc, "color": color, "category": cat,
            }
    return None


def output_extension(output_format):
    return ".hwpx" if output_format == "HWPX" else ".hwp"


def normalize_output_path(path, output_format):
    if not path:
        return path
    base, _ = os.path.splitext(path)
    return base + output_extension(output_format)


def wait_for(predicate, timeout=10.0, interval=0.1, error_message="작업 대기 시간 초과"):
    deadline = time.time() + timeout
    last_error = None
    while time.time() < deadline:
        try:
            result = predicate()
            if result:
                return result
        except Exception as exc:
            last_error = exc
        time.sleep(interval)
    if last_error is not None:
        raise RuntimeError(error_message) from last_error
    raise RuntimeError(error_message)


def write_error_log(detail):
    timestamp = time.strftime("%Y%m%d_%H%M%S")
    log_path = os.path.join(tempfile.gettempdir(), f"indd2hwp_error_{timestamp}.log")
    with open(log_path, "w", encoding="utf-8") as f:
        f.write(detail)
    return log_path


def validate_output_path(path):
    raw = path.strip()
    if not raw:
        raise ValueError("출력 파일을 지정하세요.")
    if raw.endswith(("\\", "/")):
        raise ValueError("출력 파일명까지 포함한 경로를 입력하세요.")
    abs_path = os.path.abspath(raw)
    if os.path.isdir(abs_path):
        raise ValueError("출력 파일 경로에 폴더만 입력되어 있습니다.")
    parent = os.path.dirname(abs_path) or os.getcwd()
    if not os.path.isdir(parent):
        raise ValueError(f"출력 폴더가 존재하지 않습니다:\n{parent}")
    return abs_path


def get_file_signature(path):
    if not os.path.exists(path):
        return None
    stat = os.stat(path)
    return (stat.st_mtime_ns, stat.st_size)


def points_to_mm(value):
    return value * 25.4 / 72


def get_preferred_page_rect(page):
    base_rect = page.rect
    for attr in ("trimbox", "artbox", "bleedbox", "cropbox"):
        rect = getattr(page, attr, None)
        if not rect or rect.width <= 0 or rect.height <= 0:
            continue
        if rect.width < base_rect.width - 1 and rect.height < base_rect.height - 1:
            return rect
    return base_rect


def get_visual_rect(file_path):
    import fitz

    with fitz.open(file_path) as doc:
        if doc.page_count < 1:
            raise ValueError(f"파일을 읽을 수 없습니다: {os.path.basename(file_path)}")
        page = doc.load_page(0)
        rect = get_preferred_page_rect(page)
        if rect.width <= 0 or rect.height <= 0:
            raise ValueError(f"파일 크기를 확인할 수 없습니다: {os.path.basename(file_path)}")
        return rect


def get_visual_aspect_ratio(image_path):
    rect = get_visual_rect(image_path)
    return rect.width / rect.height


def get_visual_size_mm(file_path):
    rect = get_visual_rect(file_path)
    return points_to_mm(rect.width), points_to_mm(rect.height)


def detect_paper_label(width_mm, height_mm):
    source_w, source_h = sorted((width_mm, height_mm))
    best_label = None
    best_score = None

    for label, (paper_w, paper_h) in PAPER_SIZES.items():
        target_w, target_h = sorted((paper_w, paper_h))
        width_diff = abs(source_w - target_w) / target_w
        height_diff = abs(source_h - target_h) / target_h
        score = width_diff + height_diff
        if best_score is None or score < best_score:
            best_label = label
            best_score = score

    if best_label is None or best_score is None or best_score > 0.2:
        return None
    return best_label


def resolve_auto_paper_from_size(width_mm, height_mm):
    label = detect_paper_label(width_mm, height_mm)
    if not label:
        return DEFAULT_PAPER_LABEL, PAPER_SIZES[DEFAULT_PAPER_LABEL]

    paper_w, paper_h = PAPER_SIZES[label]
    if width_mm > height_mm:
        return label, (paper_h, paper_w)
    return label, (paper_w, paper_h)


def resolve_auto_paper(file_path):
    width_mm, height_mm = get_visual_size_mm(file_path)
    return resolve_auto_paper_from_size(width_mm, height_mm)


def get_effective_paper_size(opts, file_path=None):
    paper_label = opts.get("paper_label", DEFAULT_PAPER_LABEL)
    paper_size = opts.get("paper_size")

    if paper_label == AUTO_PAPER_LABEL and file_path:
        return resolve_auto_paper(file_path)
    if paper_size:
        return paper_label, paper_size
    return DEFAULT_PAPER_LABEL, PAPER_SIZES[DEFAULT_PAPER_LABEL]


def resolve_opts_for_source(opts, file_path=None):
    paper_label, paper_size = get_effective_paper_size(opts, file_path)
    resolved_opts = dict(opts)
    resolved_opts["paper_label"] = paper_label
    resolved_opts["paper_size"] = paper_size
    return resolved_opts


def fit_size_in_box(aspect_ratio, max_width_mm, max_height_mm):
    if aspect_ratio <= 0:
        raise ValueError("유효하지 않은 이미지 비율입니다.")

    width_mm = max_width_mm
    height_mm = width_mm / aspect_ratio

    if height_mm > max_height_mm:
        height_mm = max_height_mm
        width_mm = height_mm * aspect_ratio

    width_mm = min(width_mm, max_width_mm)
    height_mm = min(height_mm, max_height_mm)
    width_mm = min(int(max_width_mm), int(round(width_mm)))
    height_mm = min(int(max_height_mm), int(round(height_mm)))
    return max(1, width_mm), max(1, height_mm)


# ═══════════════════════════════════════════════════════════════════
#  변환 엔진
# ═══════════════════════════════════════════════════════════════════

def pdf_to_images(pdf_path, dpi=300, on_progress=None):
    import fitz
    paths = []
    tmp = tempfile.mkdtemp(prefix="indd2hwp_")
    try:
        with fitz.open(pdf_path) as doc:
            total = doc.page_count
            for i in range(total):
                page = doc.load_page(i)
                zoom = dpi / 72
                render_rect = get_preferred_page_rect(page)
                pix = page.get_pixmap(
                    matrix=fitz.Matrix(zoom, zoom),
                    clip=render_rect,
                    annots=False,
                    alpha=False,
                )
                p = os.path.join(tmp, f"page_{i+1:04d}.png")
                pix.save(p)
                pix = None
                paths.append(p)
                if on_progress:
                    on_progress(f"PDF 이미지 변환: {i+1}/{total}", (i+1)/total*50)
        return paths, tmp
    except Exception:
        shutil.rmtree(tmp, ignore_errors=True)
        raise


def get_pdf_spread_size_mm(pdf_path):
    import fitz

    widths = []
    heights = []
    with fitz.open(pdf_path) as doc:
        for i in range(doc.page_count):
            rect = get_preferred_page_rect(doc.load_page(i))
            widths.append(points_to_mm(rect.width))
            heights.append(points_to_mm(rect.height))

    if not widths or not heights:
        raise ValueError("PDF spread 크기를 계산할 수 없습니다.")
    return sum(widths), max(heights)


def stitch_images_horizontally(image_paths, workdir):
    try:
        from PIL import Image
    except ImportError as exc:
        raise RuntimeError(
            "PDF spread 합치기 기능에는 Pillow가 필요합니다.\n"
            "pip install Pillow 후 다시 시도하세요."
        ) from exc

    if not image_paths:
        raise ValueError("합칠 PDF 페이지 이미지가 없습니다.")

    images = [Image.open(path).convert("RGB") for path in image_paths]
    try:
        total_width = sum(img.width for img in images)
        max_height = max(img.height for img in images)
        canvas = Image.new("RGB", (total_width, max_height), "white")

        x = 0
        for img in images:
            y = (max_height - img.height) // 2
            canvas.paste(img, (x, y))
            x += img.width

        output_path = os.path.join(workdir, "joined_spread.png")
        canvas.save(output_path)
        return output_path
    finally:
        for img in images:
            img.close()


def extract_idml_text(idml_path, on_progress=None):
    paragraphs = []
    with zipfile.ZipFile(idml_path, "r") as zf:
        styles = {}
        try:
            with zf.open("Resources/Styles.xml") as f:
                for ps in ET.parse(f).getroot().iter("ParagraphStyle"):
                    styles[ps.get("Self", "")] = {
                        "font_size": ps.get("PointSize", "10"),
                        "font_style": ps.get("FontStyle", "Regular"),
                    }
        except Exception:
            pass

        story_files = [n for n in zf.namelist()
                       if n.startswith("Stories/") and n.endswith(".xml")]
        total = len(story_files)
        for idx, sf in enumerate(story_files):
            try:
                with zf.open(sf) as f:
                    root = ET.parse(f).getroot()
                for psr in root.iter("ParagraphStyleRange"):
                    si = styles.get(psr.get("AppliedParagraphStyle", ""), {})
                    parts = []
                    for csr in psr.iter("CharacterStyleRange"):
                        fs = csr.get("FontStyle") or si.get("font_style", "Regular") or "Regular"
                        ps = csr.get("PointSize") or si.get("font_size", "10") or "10"
                        for c in csr.iter("Content"):
                            if c.text:
                                parts.append({
                                    "text": c.text,
                                    "bold": "Bold" in fs,
                                    "italic": "Italic" in fs,
                                    "size": float(ps) if ps else 10,
                                })
                        for _ in csr.iter("Br"):
                            if parts:
                                paragraphs.append(parts)
                                parts = []
                    if parts:
                        paragraphs.append(parts)
            except Exception:
                continue
            if on_progress:
                on_progress(f"IDML 추출: {idx+1}/{total}", (idx+1)/total*50)
    return paragraphs


# ─── HWP COM 헬퍼 ─────────────────────────────────────────────────

def _init_com():
    """워커 스레드에서 COM 아파트먼트를 초기화한다."""
    import pythoncom
    pythoncom.CoInitialize()


def _uninit_com():
    """워커 스레드에서 COM 아파트먼트를 해제한다."""
    import pythoncom
    pythoncom.CoUninitialize()


def _launch_hwp():
    import win32com.client.gencache as gencache
    try:
        hwp = gencache.EnsureDispatch("HWPFrame.HwpObject")
    except Exception as exc:
        raise RuntimeError(
            "한컴오피스를 찾을 수 없습니다.\n\n"
            "한컴오피스(한/글)가 설치되어 있는지 확인하세요.\n"
            "설치되어 있다면 한컴오피스를 한 번 실행한 뒤 다시 시도하세요."
        ) from exc

    def _window_ready():
        hwp.XHwpWindows.Item(0).Visible = True
        return True

    wait_for(
        _window_ready,
        timeout=5.0,
        interval=0.1,
        error_message="한컴오피스 창을 초기화하지 못했습니다.",
    )

    try:
        hwp.RegisterModule("FilePathCheckDLL", "FilePathCheckerModule")
    except Exception as exc:
        raise RuntimeError(
            "한/글 자동화 보안 모듈을 등록하지 못했습니다.\n"
            "한컴오피스를 다시 실행한 뒤 재시도하세요."
        ) from exc
    return hwp


def _quit_hwp(hwp):
    """HWP COM 객체를 안전하게 종료한다."""
    if hwp is None:
        return
    try:
        hwp.Clear(1)
    except Exception:
        pass
    try:
        hwp.Quit()
    except Exception:
        pass


def _save_hwp(hwp, output_path, fmt="HWP"):
    abs_out = validate_output_path(output_path)
    previous_signature = get_file_signature(abs_out)
    result = hwp.SaveAs(abs_out, fmt, "")
    if result is False:
        raise RuntimeError(f"파일 저장에 실패했습니다: {abs_out}")

    def _save_completed():
        if not os.path.exists(abs_out) or os.path.getsize(abs_out) <= 0:
            return False
        current_signature = get_file_signature(abs_out)
        if previous_signature is None:
            return True
        return current_signature != previous_signature

    wait_for(
        _save_completed,
        timeout=30.0,
        interval=0.2,
        error_message=f"저장된 파일을 확인하지 못했습니다: {abs_out}",
    )


def _apply_page_setup(hwp, paper_size, margin):
    paper_w, paper_h = paper_size
    portrait_w, portrait_h = sorted((paper_w, paper_h))
    hwp.HAction.GetDefault("PageSetup", hwp.HParameterSet.HSecDef.HSet)
    option = hwp.HParameterSet.HSecDef
    option.PageDef.PaperWidth = hwp.MiliToHwpUnit(portrait_w)
    option.PageDef.PaperHeight = hwp.MiliToHwpUnit(portrait_h)
    option.PageDef.LeftMargin = hwp.MiliToHwpUnit(margin)
    option.PageDef.RightMargin = hwp.MiliToHwpUnit(margin)
    option.PageDef.TopMargin = hwp.MiliToHwpUnit(margin)
    option.PageDef.BottomMargin = hwp.MiliToHwpUnit(margin)
    option.PageDef.HeaderLen = 0
    option.PageDef.FooterLen = 0
    option.PageDef.GutterLen = 0
    option.PageDef.Landscape = 1 if paper_w > paper_h else 0
    hwp.HAction.Execute("PageSetup", hwp.HParameterSet.HSecDef.HSet)


# ─── HWP 생성 함수들 ──────────────────────────────────────────────

def images_to_hwp(image_paths, output_path, opts, on_progress=None):
    hwp = None
    try:
        hwp = _launch_hwp()

        _, (paper_w, paper_h) = get_effective_paper_size(
            opts,
            image_paths[0] if image_paths else None,
        )
        margin = opts["margin"]
        out_fmt = opts["output_format"]
        content_w = paper_w - margin * 2
        content_h = paper_h - margin * 2
        if content_w <= 0 or content_h <= 0:
            raise ValueError(
                f"여백({margin}mm)이 너무 커서 콘텐츠 영역이 없습니다.\n"
                f"용지({paper_w}×{paper_h}mm)의 절반 미만으로 설정하세요."
            )

        _apply_page_setup(hwp, (paper_w, paper_h), margin)

        total = len(image_paths)
        for i, img_path in enumerate(image_paths):
            if i > 0:
                hwp.HAction.Run("BreakPage")
                time.sleep(0.15)

            aspect_ratio = get_visual_aspect_ratio(img_path)
            insert_w_mm, insert_h_mm = fit_size_in_box(
                aspect_ratio,
                content_w,
                content_h,
            )

            ctrl = hwp.InsertPicture(
                 os.path.abspath(img_path), True, 3, False, False, 0,
                insert_w_mm, insert_h_mm)

            if ctrl:
                try:
                    pp = ctrl.Properties
                    pp.SetItem("Width", hwp.MiliToHwpUnit(insert_w_mm))
                    pp.SetItem("Height", hwp.MiliToHwpUnit(insert_h_mm))
                    pp.SetItem("TreatAsChar", True)
                    ctrl.Properties = pp
                except AttributeError:
                    pass
                hwp.HAction.Run("ParagraphShapeAlignCenter")

            if on_progress:
                on_progress(f"HWP 삽입: {i+1}/{total}", 50 + (i+1)/total*50)
            time.sleep(0.15)

        hwp.HAction.Run("Cancel")
        _save_hwp(hwp, output_path, out_fmt)
    finally:
        _quit_hwp(hwp)


def text_to_hwp(paragraphs, output_path, opts, on_progress=None):
    hwp = None
    try:
        hwp = _launch_hwp()
        out_fmt = opts["output_format"]
        total = len(paragraphs)

        for i, parts in enumerate(paragraphs):
            for part in parts:
                act = hwp.CreateAction("CharShape")
                pset = act.CreateSet()
                act.GetDefault(pset)
                if part.get("size"):
                    pset.SetItem("Height", int(part["size"] * 100))
                pset.SetItem("Bold", 1 if part.get("bold") else 0)
                pset.SetItem("Italic", 1 if part.get("italic") else 0)
                act.Execute(pset)

                hwp.HAction.GetDefault("InsertText", hwp.HParameterSet.HInsertText.HSet)
                hwp.HParameterSet.HInsertText.Text = part["text"]
                hwp.HAction.Execute("InsertText", hwp.HParameterSet.HInsertText.HSet)
            hwp.HAction.Run("BreakPara")
            if on_progress and i % 10 == 0:
                on_progress(f"텍스트 작성: {i+1}/{total}", 50 + (i+1)/total*50)

        _save_hwp(hwp, output_path, out_fmt)
    finally:
        _quit_hwp(hwp)


def openable_to_hwp(input_path, output_path, opts, on_progress=None):
    hwp = None
    try:
        hwp = _launch_hwp()
        out_fmt = opts["output_format"]
        fmt_map = {".html": "HTML", ".htm": "HTML", ".rtf": "RTF",
                   ".txt": "TEXT", ".doc": "MSWord", ".docx": "MSWord"}
        ext = os.path.splitext(input_path)[1].lower()
        if on_progress:
            on_progress("파일 열기...", 30)
        opened = hwp.Open(os.path.abspath(input_path), fmt_map.get(ext, "AUTO"), "")
        if opened is False:
            raise RuntimeError(
                f"한/글에서 파일을 열지 못했습니다: {os.path.basename(input_path)}"
            )
        time.sleep(1)
        if on_progress:
            on_progress("HWP 저장 중...", 70)
        _save_hwp(hwp, output_path, out_fmt)
    finally:
        _quit_hwp(hwp)


# ─── 메인 변환 로직 ───────────────────────────────────────────────

def convert(input_path, output_path, opts,
            on_progress=None, on_done=None, on_error=None):
    com_initialized = False
    try:
        _init_com()
        com_initialized = True
        ext = os.path.splitext(input_path)[1].lower()
        info = get_format_info(ext)
        if not info:
            raise ValueError(f"지원하지 않는 형식: {ext}")

        cat = info["category"]

        if cat == "image":
            if on_progress:
                on_progress("PDF → 이미지 변환 중...", 0)
            imgs, tmp = pdf_to_images(input_path, dpi=opts["dpi"],
                                       on_progress=on_progress)
            try:
                image_targets = imgs
                source_for_paper = input_path
                if opts.get("pdf_spread_mode") and len(imgs) > 1:
                    if on_progress:
                        on_progress("PDF 페이지 합치는 중...", 55)
                    stitched_path = stitch_images_horizontally(imgs, tmp)
                    image_targets = [stitched_path]
                    source_for_paper = input_path

                resolved_opts = resolve_opts_for_source(opts, source_for_paper)
                images_to_hwp(image_targets, output_path, resolved_opts, on_progress)
            finally:
                shutil.rmtree(tmp, ignore_errors=True)

        elif cat == "idml":
            if on_progress:
                on_progress("IDML 추출 중...", 0)
            paras = extract_idml_text(input_path, on_progress)
            if not paras:
                raise ValueError("IDML에서 텍스트를 찾을 수 없습니다.")
            text_to_hwp(paras, output_path, opts, on_progress)

        elif cat == "openable":
            openable_to_hwp(input_path, output_path, opts, on_progress)

        elif cat == "image_direct":
            if on_progress:
                on_progress("이미지 → HWP...", 0)
            resolved_opts = resolve_opts_for_source(opts, input_path)
            images_to_hwp([input_path], output_path, resolved_opts, on_progress)

        if on_done:
            on_done(output_path)
    except Exception as e:
        if on_error:
            on_error(str(e), traceback.format_exc())
        else:
            raise
    finally:
        if com_initialized:
            _uninit_com()


def convert_multi_images(image_paths, output_path, opts,
                         on_progress=None, on_done=None, on_error=None):
    """다중 이미지 → 하나의 HWP"""
    com_initialized = False
    try:
        _init_com()
        com_initialized = True
        if on_progress:
            on_progress("다중 이미지 → HWP...", 0)
        resolved_opts = resolve_opts_for_source(opts, image_paths[0] if image_paths else None)
        images_to_hwp(image_paths, output_path, resolved_opts, on_progress)
        if on_done:
            on_done(output_path)
    except Exception as e:
        if on_error:
            on_error(str(e), traceback.format_exc())
        else:
            raise
    finally:
        if com_initialized:
            _uninit_com()


# ═══════════════════════════════════════════════════════════════════
#  GUI
# ═══════════════════════════════════════════════════════════════════

C_BG       = "#f0f2f5"
C_CARD     = "#ffffff"
C_PRIMARY  = "#3b82f6"
C_PRIMARY_H = "#2563eb"
C_SUCCESS  = "#22c55e"
C_ERROR    = "#ef4444"
C_TEXT     = "#1e293b"
C_TEXT2    = "#475569"
C_TEXT3    = "#94a3b8"
C_BORDER   = "#e2e8f0"
FONT       = "맑은 고딕"

# 테이블 컬럼 픽셀 너비
COL_WIDTHS = [58, 82, 78, 108, 310]


class App:
    ALL_EXTS = (
        "*.pdf;*.idml;*.html;*.htm;*.rtf;*.txt;"
        "*.jpg;*.jpeg;*.png;*.bmp;*.tiff;*.tif;*.gif"
    )

    def __init__(self):
        self.root = tk.Tk()
        self.root.title("InDesign → HWP 변환기")
        self.root.geometry("720x760")
        self.root.resizable(False, False)
        self.root.configure(bg=C_BG)

        self.input_path = tk.StringVar()
        self.output_path = tk.StringVar()
        self.dpi_var = tk.IntVar(value=300)
        self.paper_var = tk.StringVar(value=AUTO_PAPER_LABEL)
        self.margin_var = tk.IntVar(value=0)
        self.format_var = tk.StringVar(value="HWP")
        self.pdf_spread_var = tk.BooleanVar(value=False)
        self.multi_images = []
        self.converting = False

        self._setup_styles()
        self._build_ui()
        self.format_var.trace_add("write", self._on_format_change)

    # ── ttk 스타일 ───────────────────────────────────────────────

    def _setup_styles(self):
        style = ttk.Style()
        style.theme_use("default")
        style.configure("Custom.Horizontal.TProgressbar",
                        troughcolor=C_BORDER, background=C_PRIMARY,
                        thickness=10)
        style.configure("Light.TCombobox",
                        fieldbackground="white",
                        background="#f8fafc",
                        foreground=C_TEXT,
                        arrowcolor=C_TEXT2)
        style.map("Light.TCombobox",
                  fieldbackground=[("readonly", "white")],
                  selectbackground=[("readonly", "white")],
                  selectforeground=[("readonly", C_TEXT)])

    # ── 카드 프레임 헬퍼 ─────────────────────────────────────────

    def _card(self, parent, title, **kw):
        outer = tk.Frame(parent, bg=C_BG)
        outer.pack(fill="x", padx=24, pady=(0, 10), **kw)
        tk.Label(outer, text=title, font=(FONT, 10, "bold"),
                 bg=C_BG, fg=C_TEXT2, anchor="w").pack(
            fill="x", pady=(0, 4), padx=2)
        card = tk.Frame(outer, bg=C_CARD, relief="flat",
                        highlightbackground=C_BORDER, highlightthickness=1)
        card.pack(fill="x")
        inner = tk.Frame(card, bg=C_CARD, padx=16, pady=12)
        inner.pack(fill="x")
        return inner

    # ── 테이블 셀 헬퍼 ───────────────────────────────────────────

    @staticmethod
    def _table_cell(parent, col, text, bg, fg=C_TEXT2,
                    font_weight="normal", font_size=9):
        cell = tk.Frame(parent, bg=bg, width=COL_WIDTHS[col], height=24)
        cell.pack_propagate(False)
        cell.grid(row=0, column=col, padx=1, sticky="nsew")
        tk.Label(cell, text=text, font=(FONT, font_size, font_weight),
                 bg=bg, fg=fg, anchor="w",
                 padx=6).pack(fill="both", expand=True)

    # ── UI 빌드 ──────────────────────────────────────────────────

    def _build_ui(self):
        r = self.root

        # 헤더
        hdr = tk.Frame(r, bg=C_PRIMARY, height=60)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)
        tk.Label(hdr, text="InDesign → HWP 변환기",
                 font=(FONT, 16, "bold"), bg=C_PRIMARY, fg="white").pack(
            side="left", padx=24, pady=14)
        tk.Label(hdr, text="PDF / IDML / HTML / RTF / TXT / 이미지",
                 font=(FONT, 9), bg=C_PRIMARY, fg="#bfdbfe").pack(
            side="right", padx=24)

        tk.Frame(r, bg=C_BG, height=10).pack(fill="x")

        # ── 지원 형식 테이블 ─────────────────────────────────────
        guide = self._card(r, "지원 형식")

        hdr_row = tk.Frame(guide, bg="#e9edf3")
        hdr_row.pack(fill="x", pady=(0, 3))
        for col, text in enumerate(["형식", "변환 방식", "레이아웃", "편집 가능", "설명"]):
            self._table_cell(hdr_row, col, text, bg="#e9edf3",
                             fg=C_TEXT, font_weight="bold", font_size=9)
        for c in range(5):
            hdr_row.columnconfigure(c, minsize=COL_WIDTHS[c])

        for exts, name, mode, layout, edit, desc, color, cat in FORMAT_INFO:
            row = tk.Frame(guide, bg=color)
            row.pack(fill="x", pady=1)
            vals = [name, mode, layout, edit, desc]
            for col, text in enumerate(vals):
                weight = "bold" if col == 0 else "normal"
                fg = C_TEXT if col == 0 else C_TEXT2
                self._table_cell(row, col, text, bg=color, fg=fg,
                                 font_weight=weight, font_size=9)
            for c in range(5):
                row.columnconfigure(c, minsize=COL_WIDTHS[c])

        # ── 변환 옵션 ───────────────────────────────────────────
        opts = self._card(r, "변환 옵션")

        r1 = tk.Frame(opts, bg=C_CARD)
        r1.pack(fill="x", pady=(0, 8))

        tk.Label(r1, text="출력 형식", font=(FONT, 10),
                 bg=C_CARD, fg=C_TEXT2).pack(side="left")
        for val in ("HWP", "HWPX"):
            tk.Radiobutton(r1, text=val, variable=self.format_var,
                           value=val, font=(FONT, 10), bg=C_CARD,
                           fg=C_TEXT, activebackground=C_CARD,
                           selectcolor=C_CARD).pack(side="left", padx=(8, 0))

        tk.Frame(r1, width=2, height=20, bg=C_BORDER).pack(
            side="left", padx=18, pady=2)

        tk.Label(r1, text="용지", font=(FONT, 10),
                 bg=C_CARD, fg=C_TEXT2).pack(side="left")
        paper_cb = ttk.Combobox(r1, textvariable=self.paper_var,
                                values=PAPER_SIZE_OPTIONS,
                                state="readonly", width=20,
                                font=(FONT, 10),
                                style="Light.TCombobox")
        paper_cb.pack(side="left", padx=(8, 0))

        r2 = tk.Frame(opts, bg=C_CARD)
        r2.pack(fill="x", pady=(0, 6))

        tk.Label(r2, text="여백 (mm)", font=(FONT, 10),
                 bg=C_CARD, fg=C_TEXT2).pack(side="left")
        tk.Spinbox(r2, from_=0, to=50, textvariable=self.margin_var,
                   width=4, font=(FONT, 10), justify="center",
                   relief="solid", bd=1).pack(side="left", padx=(8, 0))

        tk.Frame(r2, width=2, height=20, bg=C_BORDER).pack(
            side="left", padx=18, pady=2)

        tk.Label(r2, text="PDF DPI", font=(FONT, 10),
                 bg=C_CARD, fg=C_TEXT2).pack(side="left")
        for val, label in [(150, "150"), (300, "300"), (600, "600")]:
            tk.Radiobutton(r2, text=label, variable=self.dpi_var,
                           value=val, font=(FONT, 10), bg=C_CARD,
                           fg=C_TEXT, activebackground=C_CARD,
                           selectcolor=C_CARD).pack(side="left", padx=(8, 0))

        tk.Label(opts,
                  text="* 용지 / 여백 / DPI 설정은 PDF·이미지 변환에만 적용됩니다. "
                   "자동 용지 인식은 PDF trimbox/이미지 크기 기준이며, 꽉 채우려면 여백 0mm를 권장합니다.",
                  font=(FONT, 9), bg=C_CARD, fg=C_TEXT3,
                  anchor="w").pack(fill="x", pady=(4, 0))

        tk.Checkbutton(
            opts,
            text="PDF 여러 페이지를 한 장 spread로 합치기 (표지/띠지용)",
            variable=self.pdf_spread_var,
            font=(FONT, 9),
            bg=C_CARD,
            fg=C_TEXT2,
            activebackground=C_CARD,
            selectcolor=C_CARD,
            anchor="w",
        ).pack(fill="x", pady=(8, 0))

        # ── 파일 선택 ───────────────────────────────────────────
        files = self._card(r, "파일 선택")

        r_in = tk.Frame(files, bg=C_CARD)
        r_in.pack(fill="x", pady=(0, 6))
        tk.Label(r_in, text="입력", font=(FONT, 10, "bold"),
                 bg=C_CARD, fg=C_TEXT, width=4, anchor="w").pack(side="left")
        tk.Entry(r_in, textvariable=self.input_path,
                 font=(FONT, 9), width=40,
                 relief="solid", bd=1).pack(side="left", padx=(6, 6))
        tk.Button(r_in, text="파일 선택", command=self._browse_input,
                  font=(FONT, 9), cursor="hand2", relief="solid", bd=1,
                  bg="#f8fafc", fg=C_TEXT2,
                  padx=8, pady=2).pack(side="left", padx=(0, 5))
        tk.Button(r_in, text="이미지 여러장", command=self._browse_multi,
                  font=(FONT, 9), cursor="hand2", relief="solid", bd=1,
                  bg="#f8fafc", fg=C_TEXT2,
                  padx=8, pady=2).pack(side="left")

        r_out = tk.Frame(files, bg=C_CARD)
        r_out.pack(fill="x", pady=(0, 6))
        tk.Label(r_out, text="출력", font=(FONT, 10, "bold"),
                 bg=C_CARD, fg=C_TEXT, width=4, anchor="w").pack(side="left")
        tk.Entry(r_out, textvariable=self.output_path,
                 font=(FONT, 9), width=40,
                 relief="solid", bd=1).pack(side="left", padx=(6, 6))
        tk.Button(r_out, text="출력 폴더", command=self._browse_output,
                   font=(FONT, 9), cursor="hand2", relief="solid", bd=1,
                   bg="#f8fafc", fg=C_TEXT2,
                   padx=8, pady=2).pack(side="left")

        self.mode_label = tk.Label(files, text="", font=(FONT, 9),
                                   bg=C_CARD, fg=C_PRIMARY, anchor="w")
        self.mode_label.pack(fill="x", pady=(4, 0))

        # ── 프로그레스 + 버튼 ────────────────────────────────────
        bottom = tk.Frame(r, bg=C_BG)
        bottom.pack(fill="x", padx=24, pady=(6, 0))

        self.progress_var = tk.DoubleVar()
        ttk.Progressbar(bottom, variable=self.progress_var,
                        maximum=100, length=670,
                        style="Custom.Horizontal.TProgressbar"
                        ).pack(pady=(0, 6))

        self.status_label = tk.Label(bottom,
                                     text="파일을 선택한 뒤 변환을 시작하세요",
                                     font=(FONT, 10), bg=C_BG, fg=C_TEXT3)
        self.status_label.pack(pady=(0, 8))

        self.convert_btn = tk.Button(
            r, text="변환 시작", command=self._start_convert,
            font=(FONT, 14, "bold"),
            bg=C_PRIMARY, fg="white", width=24, height=1,
            relief="flat", cursor="hand2", bd=0,
            activebackground=C_PRIMARY_H, activeforeground="white",
        )
        self.convert_btn.pack(pady=(0, 18))

    # ── 파일 선택 핸들러 ─────────────────────────────────────────

    def _on_format_change(self, *_):
        out = self.output_path.get().strip()
        if out:
            self.output_path.set(normalize_output_path(out, self.format_var.get()))

    def _set_default_output_path(self, source_path, default_name=None):
        ext = output_extension(self.format_var.get())
        if default_name:
            self.output_path.set(os.path.join(source_path, default_name + ext))
            return
        self.output_path.set(normalize_output_path(source_path, self.format_var.get()))

    def _get_output_basename(self):
        current_output = self.output_path.get().strip()
        if current_output and not current_output.endswith(("\\", "/")):
            return os.path.splitext(os.path.basename(current_output))[0]
        if self.multi_images:
            return "combined"

        source_path = self.input_path.get().strip()
        if source_path and os.path.exists(source_path):
            return os.path.splitext(os.path.basename(source_path))[0]
        return "output"

    def _browse_input(self):
        self.multi_images = []
        path = filedialog.askopenfilename(
            title="입력 파일 선택",
            filetypes=[
                ("지원 형식", self.ALL_EXTS),
                ("PDF", "*.pdf"), ("IDML", "*.idml"),
                ("HTML", "*.html;*.htm"), ("RTF", "*.rtf"),
                ("텍스트", "*.txt"),
                ("이미지", "*.jpg;*.jpeg;*.png;*.bmp;*.tiff;*.tif;*.gif"),
                ("모든 파일", "*.*"),
            ]
        )
        if not path:
            return
        self.input_path.set(path)
        ext = os.path.splitext(path)[1].lower()
        self._set_default_output_path(path)

        info = get_format_info(ext)
        if info:
            self.mode_label.config(
                text=f"{info['name']} | {info['mode']} | "
                     f"레이아웃: {info['layout']} | 편집: {info['editable']}")
        self.status_label.config(text="준비 완료", fg=C_TEXT)

    def _browse_multi(self):
        paths = filedialog.askopenfilenames(
            title="이미지 여러 장 선택 (순서대로 HWP에 삽입)",
            filetypes=[
                ("이미지", "*.jpg;*.jpeg;*.png;*.bmp;*.tiff;*.tif;*.gif"),
                ("모든 파일", "*.*"),
            ]
        )
        if not paths:
            return
        self.multi_images = list(paths)
        self.input_path.set(f"[{len(paths)}개 이미지 선택됨]")
        base_dir = os.path.dirname(paths[0])
        self._set_default_output_path(base_dir, default_name="combined")
        self.mode_label.config(
            text=f"다중 이미지 {len(paths)}장 → 하나의 HWP로 합치기")
        self.status_label.config(text="준비 완료", fg=C_TEXT)

    def _browse_output(self):
        current_output = self.output_path.get().strip()
        initial_dir = os.getcwd()
        if current_output:
            current_abs = os.path.abspath(current_output)
            if os.path.isdir(current_abs):
                initial_dir = current_abs
            else:
                parent = os.path.dirname(current_abs)
                if parent and os.path.isdir(parent):
                    initial_dir = parent

        directory = filedialog.askdirectory(
            title="출력 폴더 선택",
            initialdir=initial_dir,
            mustexist=True,
        )
        if directory:
            filename = self._get_output_basename() + output_extension(self.format_var.get())
            self.output_path.set(os.path.join(directory, filename))

    # ── 옵션 수집 ────────────────────────────────────────────────

    def _get_opts(self):
        paper_label = self.paper_var.get()
        return {
            "dpi": self.dpi_var.get(),
            "paper_label": paper_label,
            "paper_size": PAPER_SIZES.get(paper_label),
            "margin": self.margin_var.get(),
            "output_format": self.format_var.get(),
            "pdf_spread_mode": self.pdf_spread_var.get(),
        }

    # ── 변환 실행 ────────────────────────────────────────────────

    def _start_convert(self):
        if self.converting:
            return

        out = self.output_path.get().strip()

        is_multi = bool(self.multi_images)
        inp = self.input_path.get().strip()

        if is_multi:
            missing_images = [path for path in self.multi_images if not os.path.exists(path)]
            if missing_images:
                messagebox.showerror(
                    "오류",
                    "선택한 이미지 중 일부를 찾을 수 없습니다:\n"
                    + "\n".join(missing_images[:5]),
                )
                return
        else:
            if not inp:
                messagebox.showwarning("알림", "입력 파일을 선택하세요.")
                return
            if not os.path.exists(inp):
                messagebox.showerror("오류", f"파일을 찾을 수 없습니다:\n{inp}")
                return

        # 출력 확장자 자동 맞추기
        fmt = self.format_var.get()
        expected_ext = output_extension(fmt)
        if not out.lower().endswith(expected_ext):
            out = normalize_output_path(out, fmt)
            self.output_path.set(out)

        try:
            out = validate_output_path(out)
        except ValueError as exc:
            messagebox.showerror("오류", str(exc))
            return
        self.output_path.set(out)

        # 출력 파일이 이미 존재하면 덮어쓰기 확인
        if os.path.exists(out):
            ok = messagebox.askyesno(
                "파일 덮어쓰기",
                f"출력 파일이 이미 존재합니다:\n{out}\n\n덮어쓰시겠습니까?")
            if not ok:
                return

        self.converting = True
        self.convert_btn.config(state="disabled", bg="#94a3b8")
        self.progress_var.set(0)
        opts = self._get_opts()

        def on_progress(msg, pct):
            self.root.after(0, lambda: self.status_label.config(
                text=msg, fg=C_PRIMARY))
            self.root.after(0, lambda: self.progress_var.set(pct))

        def on_done(path):
            self.converting = False
            self.root.after(0, lambda: self.progress_var.set(100))
            self.root.after(0, lambda: self.status_label.config(
                text="변환 완료!", fg=C_SUCCESS))
            self.root.after(0, lambda: self.convert_btn.config(
                state="normal", bg=C_PRIMARY))
            self.root.after(0, lambda: messagebox.showinfo(
                "완료", f"변환 완료!\n{path}"))

        def on_error(msg, detail=""):
            self.converting = False
            full_msg = msg
            if detail:
                try:
                    log_path = write_error_log(detail)
                    full_msg = f"{msg}\n\n상세 로그가 저장되었습니다:\n{log_path}"
                except OSError:
                    full_msg = f"{msg}\n\n상세 로그를 저장하지 못했습니다."
            self.root.after(0, lambda: self.status_label.config(
                text="오류 발생", fg=C_ERROR))
            self.root.after(0, lambda: self.convert_btn.config(
                state="normal", bg=C_PRIMARY))
            self.root.after(0, lambda: messagebox.showerror("변환 오류", full_msg))

        if is_multi:
            target = convert_multi_images
            args = (self.multi_images, out, opts)
        else:
            target = convert
            args = (inp, out, opts)

        thread = threading.Thread(
            target=target, args=args,
            kwargs={"on_progress": on_progress,
                    "on_done": on_done, "on_error": on_error},
            daemon=True,
        )
        thread.start()

    def run(self):
        self.root.mainloop()


if __name__ == "__main__":
    check_dependencies()
    App().run()
