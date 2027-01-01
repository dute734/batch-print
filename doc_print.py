# -*- coding: utf-8 -*-
"""批量打印 · Word / PDF 打印核心

- Word：走 WPS 文字 COM（KWps.Application，兼容 Word.Application），
  可切方向、可按份数打印，整篇文档作为一条"内容"。
- PDF：用 PyMuPDF 把页面渲染成图，再用 Windows GDI 直接送到打印机，
  可横向/纵向切纸张方向，可"适应一页宽"（超出部分自动续页）。

所有接口都不弹窗，报错以异常形式返回给上层写日志。
"""
import os

WORD_PROGIDS = ("KWps.Application", "Word.Application")
WORD_EXT = (".doc", ".docx", ".docm", ".dot", ".dotx", ".rtf", ".wps", ".wpt")
PDF_EXT = (".pdf",)

WD_ORIENT_PORTRAIT = 0
WD_ORIENT_LANDSCAPE = 1
WD_STAT_PAGES = 2

PDF_RENDER_DPI = 200
PDF_RENDER_DPI_MAX = 300   # 渲染上限，兼顾清晰度和内存
BLIT_BAND_PX = 512         # 每次送去打印机的条带高度（像素）
# 调试用：设了环境变量就把每页实际送去打印的图存下来（排查打印异常用）
_DUMP_DIR = os.environ.get("BATCHPRINT_DUMP_DIR") or ""


# ------------------------------------------------------------------ Word
class WpsWriterSession:
    """一次批量任务复用一个 WPS 文字实例（和表格实例分开）"""

    def __init__(self):
        import pythoncom
        import win32com.client as win32

        self.app = None
        self.progid = None
        self.last_error = None
        self._com_ready = False
        try:
            pythoncom.CoInitialize()
            self._com_ready = True
        except Exception:
            self._com_ready = False
        for pid in WORD_PROGIDS:
            try:
                try:
                    app = win32.DispatchEx(pid)
                except Exception:
                    app = win32.Dispatch(pid)
                app.Visible = False
                try:
                    app.DisplayAlerts = 0
                except Exception:
                    pass
                self.app = app
                self.progid = pid
                break
            except Exception as e:  # noqa: BLE001
                self.last_error = "%s: %s" % (pid, e)
        if self.app is None:
            self._uninit()
            raise RuntimeError("无法启动 WPS 文字 COM 接口 —— %s" % self.last_error)

    def _uninit(self):
        if self._com_ready:
            try:
                import pythoncom
                pythoncom.CoUninitialize()
            except Exception:
                pass
            self._com_ready = False

    @property
    def info(self):
        app = self.app
        try:
            name = str(app.Name)
        except Exception:
            name = ""
        try:
            ver = str(app.Version)
        except Exception:
            ver = ""
        return {"progid": self.progid, "name": name, "version": ver}

    def set_printer(self, printer_name):
        from wps_print import build_active_printer, port_of

        if not printer_name:
            return True, "默认打印机"
        # WPS 文字（KWps）只认**纯打印机名**：带「名 在 NeXX:」的写法会被静默忽略，
        # 但保险起见两种写法都试，谁真正生效就用谁。
        candidates = [printer_name]
        port = port_of(printer_name)
        if port:
            candidates.append(build_active_printer(printer_name))
        errors = []
        for target in candidates:
            try:
                self.app.ActivePrinter = target
            except Exception as e:  # noqa: BLE001
                errors.append("%s → 报错 %s" % (target, e))
                continue
            try:
                now = str(self.app.ActivePrinter)
            except Exception:
                now = target
            if printer_name.lower() in now.lower():
                return True, now
            errors.append("%s → 仍是 %s" % (target, now))
        return False, "打印机未生效（%s）" % "；".join(errors[:2])

    def open(self, path):
        errors = []
        candidates = [
            dict(FileName=path, ReadOnly=True, AddToRecentFiles=False,
                 ConfirmConversions=False, Revert=False),
            dict(FileName=path, ReadOnly=True),
            None,
        ]
        for kw in candidates:
            try:
                if kw is None:
                    doc = self.app.Documents.Open(path)
                else:
                    doc = self.app.Documents.Open(**kw)
                return doc
            except Exception as e:  # noqa: BLE001
                errors.append(str(e))
        raise RuntimeError("打开失败：%s" % " | ".join(errors[:2]))

    def quit(self):
        try:
            if self.app is not None:
                self.app.Quit()
        except Exception:
            pass
        self.app = None
        self._uninit()


def _word_blank_pages(doc, pages):
    """找出没有文字的页（空白页）；返回 [页码,...]（1 起）

    做法：逐段落读它所在页码（Range.Information(3) = wdActiveEndPageNumber），
    把该段的可见字符累加到页码上；再叠加锚定在该页的图片/图形，都没内容的页算空白。
    """
    text_len = {}
    try:
        for para in doc.Paragraphs:
            try:
                rng = para.Range
                pg = int(rng.Information(3))
            except Exception:
                continue
            try:
                t = (rng.Text or "").strip()
            except Exception:
                t = ""
            if t:
                text_len[pg] = text_len.get(pg, 0) + len(t)
    except Exception:
        return []

    shape_pages = set()
    for coll in ("InlineShapes", "Shapes"):
        try:
            items = getattr(doc, coll)
            for k in range(1, int(items.Count) + 1):
                try:
                    anchor = items(k).Anchor if coll == "Shapes" else items(k).Range
                    shape_pages.add(int(anchor.Information(3)))
                except Exception:
                    continue
        except Exception:
            continue

    blanks = []
    for p in range(1, int(pages) + 1):
        if text_len.get(p, 0) == 0 and p not in shape_pages:
            blanks.append(p)
    # 整篇都空就别报了，交给调用方判断
    if len(blanks) >= int(pages):
        return []
    return blanks


def _pages_range_text(pages, blanks, total):
    """把「要打印的页」转成 PrintOut 的 PageRanges 字符串（如 1,3-5）；全要打就返回空串"""
    keep = [p for p in range(1, int(total) + 1) if p not in set(blanks or ())]
    if not keep or len(keep) == int(total):
        return ""
    parts = []
    start = prev = keep[0]
    for p in keep[1:]:
        if p == prev + 1:
            prev = p
            continue
        parts.append("%d" % start if start == prev else "%d-%d" % (start, prev))
        start = prev = p
    parts.append("%d" % start if start == prev else "%d-%d" % (start, prev))
    return ",".join(parts)


def inspect_word(session, path):
    """Word 文档没有工作表概念，整篇作为一条内容

    性能：WPS 文字逐段落读 Range.Information 找空白页 + ComputeStatistics 重排，
    一篇 50~100 页的文档要 20~90 秒并吃满一个核。
    改成：导出一次临时 PDF（本来就是打印要走的通道）→ 用 pdfium 数页数、
    按 24dpi 渲染判断空白页，通常 1~5 秒搞定；导出失败才退回老的 COM 方式。
    """
    import tempfile
    data = {"path": path, "name": os.path.basename(path), "sheets": [], "error": None,
            "blank_pages": []}
    doc = None
    tmp = None
    try:
        doc = session.open(path)
        try:
            orient = int(doc.PageSetup.Orientation)
        except Exception:
            orient = WD_ORIENT_PORTRAIT

        # ---- 快速通道：导出临时 PDF，再用 pdfium 读页数与空白页
        fd, tmp = tempfile.mkstemp(suffix=".pdf", prefix="bp_iw_")
        os.close(fd)
        exported = False
        try:
            try:
                doc.ExportAsFixedFormat(tmp, 17)
                exported = True
            except Exception:
                try:
                    doc.SaveAs2(tmp, 17)
                    exported = True
                except Exception:
                    exported = False
        finally:
            try:
                doc.Close(0)
            except Exception:
                pass
            doc = None

        if exported and os.path.exists(tmp) and os.path.getsize(tmp) > 0:
            info = inspect_pdf(tmp)
            page_count = info["sheets"][0]["pages"] if info.get("sheets") else 0
            if not info.get("error") and page_count:
                blanks = info.get("blank_pages") or []
                data["blank_pages"] = blanks
                note = "Word 文档按整篇打印"
                if blanks:
                    note = "共 %d 页，第 %s 页是空白页（自动跳过）" % (
                        page_count, "、".join(str(p) for p in blanks))
                data["sheets"].append({
                    "index": 1,
                    "name": "整篇文档",
                    "visible": "文档",
                    "orientation": "横向" if orient == WD_ORIENT_LANDSCAPE else "纵向",
                    "pages": page_count,
                    "print_area": "",
                    "rows": None,
                    "cols": None,
                    "note": note,
                })
                return data

        # ---- 兜底：老的 COM 逐段方式（导出失败时才会走到这里）
        doc = session.open(path)
        pages = None
        try:
            pages = int(doc.ComputeStatistics(WD_STAT_PAGES))
        except Exception:
            pages = None
        blanks = _word_blank_pages(doc, pages) if pages else []
        data["blank_pages"] = blanks
        note = "Word 文档按整篇打印"
        if blanks:
            note = "共 %d 页，第 %s 页是空白页（自动跳过）" % (
                pages, "、".join(str(p) for p in blanks))
        data["sheets"].append({
            "index": 1,
            "name": "整篇文档",
            "visible": "文档",
            "orientation": "横向" if orient == WD_ORIENT_LANDSCAPE else "纵向",
            "pages": pages,
            "print_area": "",
            "rows": None,
            "cols": None,
            "note": note,
        })
    except Exception as e:  # noqa: BLE001
        data["error"] = str(e)
    finally:
        if doc is not None:
            try:
                doc.Close(0)
            except Exception:
                pass
        if tmp:
            try:
                os.remove(tmp)
            except Exception:
                pass
    return data


def print_word(session, path, copies, orient, blank_pages=None, printer_name=None,
               page_copies=None, duplex=None, nup=1):
    """打印整篇 Word；返回说明文字。

    默认和 WPS 里点「打印」完全一样：由 WPS 文字自己排版、自己送打印机，
    页边距/字体清晰度原汁原味，不再导出 PDF 再转成图片贴图。
    只有用到逐页控制能力时才走「导出临时 PDF → 逐页贴图」通道：
      - 分页份数（某页单独打几份/不打）；
      - 多页合一（nup > 1）；
      - 指定双面（simplex / long / short）。
    （WPS 的 PrintOut 不认页码范围，所以直打模式下末尾空白页不会被跳过。）
    """
    import time
    from wps_print import hide_print_dialogs

    n = max(1, int(copies))
    nup = int(nup or 1)
    per = {}
    for k, v in (page_copies or {}).items():
        try:
            per[int(k)] = max(0, int(v))
        except Exception:
            pass
    custom = any(v != n for v in per.values())
    blanks = list(blank_pages or [])
    use_raster = bool(custom or nup > 1 or duplex in (1, 2, 3))

    doc = None
    try:
        doc = session.open(path)
        if nup > 1:
            pass           # 拼版不改页面方向，由 print_pdf 决定横向纸张
        elif orient == "landscape":
            doc.PageSetup.Orientation = WD_ORIENT_LANDSCAPE
        elif orient == "portrait":
            doc.PageSetup.Orientation = WD_ORIENT_PORTRAIT

        if use_raster and printer_name:
            # 逐页控制：导出临时 PDF，走贴图通道（现在只给分页份数/拼版/双面用）
            import tempfile
            fd, tmp = tempfile.mkstemp(suffix=".pdf", prefix="bp_w_")
            os.close(fd)
            exported = False
            try:
                try:
                    doc.ExportAsFixedFormat(tmp, 17)      # 17 = PDF
                    exported = True
                except Exception:
                    try:
                        doc.SaveAs2(tmp, 17)
                        exported = True
                    except Exception:
                        exported = False
                if exported and os.path.exists(tmp) and os.path.getsize(tmp) > 0:
                    try:
                        doc.Close(0)
                    except Exception:
                        pass
                    doc = None
                    return print_pdf(tmp, n, orient, printer_name, blank_pages=blanks,
                                     page_copies=per, duplex=duplex, nup=nup)
            finally:
                try:
                    os.remove(tmp)
                except Exception:
                    pass
            if doc is None:
                doc = session.open(path)

        # ---- 直接打印：完全交给 WPS，和手动在 WPS 里打印一致
        kwargs = {"Background": False}
        if orient == "fitwidth":
            kwargs["PrintZoomColumn"] = 1
            kwargs["PrintZoomRow"] = 99
        for i in range(n):
            hide_print_dialogs()
            doc.PrintOut(**kwargs)
            hide_print_dialogs()
            if i < n - 1:
                time.sleep(1.0)
        note = "已发送 %d 份（WPS 直接打印）" % n
        if orient == "fitwidth":
            note += "（按一页宽缩放）"
        return note
    finally:
        if doc is not None:
            try:
                doc.Close(0)
            except Exception:
                pass


def export_word_pdf(session, path, out_path, orient=None):
    """把 Word 导出成 PDF（打印预览 / 合并导出 PDF 用）。out_path 必须是 .pdf 路径"""
    doc = session.open(path)
    try:
        if orient == "landscape":
            doc.PageSetup.Orientation = WD_ORIENT_LANDSCAPE
        elif orient == "portrait":
            doc.PageSetup.Orientation = WD_ORIENT_PORTRAIT
        try:
            doc.ExportAsFixedFormat(out_path, 17)
        except Exception:
            try:
                doc.SaveAs2(out_path, 17)
            except Exception as e:  # noqa: BLE001
                raise RuntimeError("导出 PDF 失败：%s" % e)
    finally:
        try:
            doc.Close(0)
        except Exception:
            pass
    if not os.path.exists(out_path) or os.path.getsize(out_path) == 0:
        raise RuntimeError("导出 PDF 失败（没有生成文件）")
    return out_path


# ------------------------------------------------------------------ PDF
class _PdfDoc:
    """PDF 打开适配层：优先 pypdfium2（体积小），没有就退回 PyMuPDF"""

    def __init__(self, path):
        self.engine = None
        self._doc = None
        try:  # 轻量引擎
            import pypdfium2 as pdfium
            self._doc = pdfium.PdfDocument(path)
            self.engine = "pdfium"
            self.page_count = len(self._doc)
        except Exception:
            import pymupdf
            self._doc = pymupdf.open(path)
            self.engine = "mupdf"
            self.page_count = self._doc.page_count

    def page_size(self, index):
        """返回页面尺寸（点，1 点 = 1/72 英寸）"""
        if self.engine == "pdfium":
            w, h = self._doc[index].get_size()
            return float(w), float(h)
        rect = self._doc[index].rect
        return float(rect.width), float(rect.height)

    def render(self, index, dpi=PDF_RENDER_DPI):
        """渲染成 PIL 图像（白底 RGB）"""
        from PIL import Image
        if self.engine == "pdfium":
            bmp = self._doc[index].render(scale=dpi / 72.0)
            img = bmp.to_pil()
            if img.mode in ("RGBA", "LA", "P"):
                img = img.convert("RGBA")
                bg = Image.new("RGB", img.size, "white")
                bg.paste(img, mask=img.split()[-1])
                return bg
            return img.convert("RGB")
        page = self._doc[index]
        pix = page.get_pixmap(dpi=dpi)
        return Image.frombytes("RGB", (pix.width, pix.height), pix.samples)

    def close(self):
        try:
            self._doc.close()
        except Exception:
            pass


def pdf_page_count(path):
    doc = _PdfDoc(path)
    try:
        return doc.page_count
    finally:
        doc.close()


def _page_is_blank(doc, index, dpi=24):
    """把该页按极低 DPI 渲染出来看是不是全白（空白页）；渲染失败就当非空白"""
    try:
        from PIL import Image
        img = doc.render(index, dpi)
        g = img.convert("L")
        lo, hi = g.getextrema()
        return lo >= 245          # 最暗的点都接近白 → 整页空白
    except Exception:
        return False


def _pdf_blank_pages(doc, limit=400):
    """返回空白页列表（1 起）；页数过多的文件只查前 limit 页，避免拖慢导入"""
    out = []
    n = doc.page_count
    if n > limit:
        return []
    for i in range(n):
        if _page_is_blank(doc, i):
            out.append(i + 1)
    if len(out) >= n:
        return []                 # 整份都空白，交给调用方按“全空白”处理
    return out


def inspect_pdf(path):
    data = {"path": path, "name": os.path.basename(path), "sheets": [], "error": None,
            "blank_pages": []}
    doc = None
    try:
        doc = _PdfDoc(path)
        page_count = doc.page_count
        landscape = False
        if page_count:
            w, h = doc.page_size(0)
            landscape = w > h
        blanks = _pdf_blank_pages(doc)
        data["blank_pages"] = blanks
        note = "PDF 按页面渲染后送打印机"
        if blanks:
            note = "共 %d 页，第 %s 页是空白页（自动跳过）" % (
                page_count, "、".join(str(p) for p in blanks))
        data["sheets"].append({
            "index": 1,
            "name": "PDF 全文（%d 页）" % page_count,
            "visible": "文档",
            "orientation": "横向" if landscape else "纵向",
            "pages": page_count,
            "print_area": "",
            "rows": None,
            "cols": None,
            "note": note,
        })
    except Exception as e:  # noqa: BLE001
        data["error"] = str(e)
    finally:
        if doc is not None:
            doc.close()
    return data


def _make_dc(printer_name, landscape, duplex=None):
    """按指定纸张方向创建打印机 DC（不影响系统默认设置）

    duplex: None 不指定；1 单面；2 双面长边；3 双面短边
    """
    import win32print
    import win32gui
    import win32ui

    h = win32print.OpenPrinter(printer_name)
    try:
        dm = win32print.GetPrinter(h, 2)["pDevMode"]
    finally:
        win32print.ClosePrinter(h)
    dm.Orientation = 2 if landscape else 1
    if duplex in (1, 2, 3):
        try:
            dm.Duplex = int(duplex)
            dm.Fields = int(dm.Fields) | 0x1000        # DM_DUPLEX
        except Exception:
            pass
    hdc = win32gui.CreateDC("WINSPOOL", printer_name, dm)
    return win32ui.CreateDCFromHandle(hdc)


def _raw_blit(hdc, img, x, y, band=BLIT_BAND_PX):
    """把一张「已经是最终尺寸」的图按横向条带 1:1 贴到打印机 DC 上。

    为什么要分条：以前是整页一次性 ImageWin.Dib.draw 给驱动，
    A4 横版在 600dpi 设备上要贴 6800×4760（约 96MB）的单张位图，
    驱动要在内部把它缩放并分带缓冲，HP 这类主机型驱动扛不住就会出现
    整页斜纹/点阵噪点、内容被吞。改成自行缩放 + 512 像素一条贴上去，
    驱动只做 1:1 拷贝，画质和内容都稳定。
    """
    from PIL import ImageWin, Image
    w, h = img.size
    top = 0
    while top < h:
        bottom = min(h, top + band)
        piece = img.crop((0, top, w, bottom))
        if piece.mode != "RGB":
            piece = piece.convert("RGB")
        ImageWin.Dib(piece).draw(hdc, (x, y + top, x + w, y + bottom))
        top = bottom


def _blit_fit(dc, img, box_w, box_h, dpi_hint=None):
    """把图等比缩放居中贴进 box_w×box_h（设备像素），分条 1:1 绘制。

    缩放由 Python 侧按设备像素算准，驱动不再负责放大/缩小。
    """
    from PIL import Image
    hdc = dc.GetHandleOutput()
    iw, ih = img.size
    if iw <= 0 or ih <= 0:
        return
    scale = min(box_w / float(iw), box_h / float(ih))
    nw = max(1, int(round(iw * scale)))
    nh = max(1, int(round(ih * scale)))
    x = (box_w - nw) // 2
    y = (box_h - nh) // 2
    band = BLIT_BAND_PX
    top = 0
    while top < nh:
        bottom = min(nh, top + band)
        # 目标条带 → 源图对应的浮点区间（多取 1 像素，避免接缝）
        st = int(top / scale) if scale else 0
        sb = int(bottom / scale + 0.999999)
        st = max(0, min(ih - 1, st))
        sb = max(st + 1, min(ih, sb))
        piece = img.crop((0, st, iw, sb))
        if (nw, bottom - top) != piece.size:
            piece = piece.resize((nw, bottom - top), Image.LANCZOS)
        if piece.mode != "RGB":
            piece = piece.convert("RGB")
        from PIL import ImageWin
        ImageWin.Dib(piece).draw(hdc, (x, y + top, x + nw, y + bottom))
        top = bottom


def _blit_exact_page(dc, img, pw_pt, ph_pt, x_cal=None, y_cal=None):
    """把整页图按「真实物理尺寸」贴到纸面的正确位置（默认不缩放、不居中）。

    按 dpi 把页面的 pt 尺寸换算成设备像素，并用 PHYSICALOFFSETX/Y 补偿打印
    原点偏移，让纸面左上角和页面左上角对齐；落在硬件不可打印区域的部分由
    驱动裁掉（和 Word 直接打印一样）。

    x_cal / y_cal: (a, b) —— 该方向实测校准，把「纸面 mm」映射为
    a * (设备坐标 mm + 驱动偏移) + b。默认 (1.0, 0.0)。部分驱动（如 HP P1100
    横版）上报的偏移/比例和实际走纸有 1~2mm 出入，用单页实测值校正。
    """
    from PIL import Image, ImageWin
    hdc = dc.GetHandleOutput()
    dpi_x = dc.GetDeviceCaps(88) or 600      # LOGPIXELSX
    dpi_y = dc.GetDeviceCaps(90) or 600      # LOGPIXELSY
    off_x = max(0, dc.GetDeviceCaps(112))     # PHYSICALOFFSETX
    off_y = max(0, dc.GetDeviceCaps(113))     # PHYSICALOFFSETY
    pw = dc.GetDeviceCaps(8)                  # HORZRES
    ph = dc.GetDeviceCaps(10)                 # VERTRES
    if not (pw and ph):
        return
    ax, bx = x_cal or (1.0, 0.0)
    ay, by = y_cal or (1.0, 0.0)
    page_w_mm = pw_pt / 72.0 * 25.4
    page_h_mm = ph_pt / 72.0 * 25.4
    iw, ih = img.size
    if iw <= 0 or ih <= 0 or page_w_mm <= 0 or page_h_mm <= 0:
        return
    if img.mode != "RGB":
        img = img.convert("RGB")
    mm_at = lambda dpx, dpy: (ax * (dpx + off_x) * 25.4 / dpi_x + bx,
                              ay * (dpy + off_y) * 25.4 / dpi_y + by)
    x0_mm, _ = mm_at(0, 0)
    x1_mm, _ = mm_at(pw, 0)
    sl = int(x0_mm / page_w_mm * iw)
    sr = int(x1_mm / page_w_mm * iw + 0.999999)
    band = BLIT_BAND_PX
    top = 0
    while top < ph:
        bottom = min(ph, top + band)
        bh = bottom - top
        _, yt_mm = mm_at(0, top)
        _, yb_mm = mm_at(0, bottom)
        st = int(yt_mm / page_h_mm * ih)
        sb = int(yb_mm / page_h_mm * ih + 0.999999)
        piece = Image.new("RGB", (pw, bh), "white")
        st_c, sb_c = max(0, st), min(ih, sb)
        sl_c, sr_c = max(0, sl), min(iw, sr)
        if sb_c > st_c and sr_c > sl_c and sr > sl and sb > st:
            part = img.crop((sl_c, st_c, sr_c, sb_c))
            dest_x = int(round((sl_c - sl) * pw / float(sr - sl)))
            dest_w = max(1, int(round((sr_c - sl_c) * pw / float(sr - sl))))
            dest_y = int(round((st_c - st) * bh / float(sb - st)))
            dest_h = max(1, int(round((sb_c - st_c) * bh / float(sb - st))))
            if (dest_w, dest_h) != part.size:
                part = part.resize((dest_w, dest_h), Image.LANCZOS)
            piece.paste(part, (dest_x, dest_y))
        ImageWin.Dib(piece).draw(hdc, (0, top, pw, bottom))
        top = bottom


def _compose_nup(doc, chunk, dpi_use, pw, ph, nup):
    """把 nup（2 或 4）页拼到一张设备像素大小的白纸上，返回 RGB 图"""
    from PIL import Image
    cols, rows = 2, nup // 2          # 2合1：2列×1行；4合1：2×2
    canvas = Image.new("RGB", (pw, ph), "white")
    margin = max(6, int(min(pw, ph) * 0.025))
    cw = max(1, (pw - margin * (cols + 1)) // cols)
    ch = max(1, (ph - margin * (rows + 1)) // rows)
    for idx, i in enumerate(chunk):
        img = doc.render(i, dpi_use)
        if img.mode != "RGB":
            img = img.convert("RGB")
        scale = min(cw / float(img.width), ch / float(img.height))
        nw = max(1, int(round(img.width * scale)))
        nh = max(1, int(round(img.height * scale)))
        if (nw, nh) != img.size:
            img = img.resize((nw, nh), Image.LANCZOS)
        r, c = divmod(idx, cols)
        x = margin + c * (cw + margin) + (cw - nw) // 2
        y = margin + r * (ch + margin) + (ch - nh) // 2
        canvas.paste(img, (x, y))
    return canvas


def print_pdf(path, copies, orient, printer_name, dpi=PDF_RENDER_DPI, blank_pages=None,
              page_copies=None, duplex=None, nup=1):
    """打印 PDF；orient: keep / landscape / portrait / fitwidth；返回说明文字

    blank_pages 里的页码（1 起）会被跳过，不送打印。
    page_copies 是「某页单独打几份」的字典，如 {1: 2} 表示第 1 页打 2 份，
    没写到的页按 copies 打；值为 0 表示该页不打印（指定页码功能）。
    duplex: None 保持打印机默认；1 单面；2 双面长边；3 双面短边
    nup: 每张纸拼几页（1 / 2 / 4）
    """
    from PIL import ImageWin, Image
    import win32con

    base = max(1, int(copies))
    nup = int(nup or 1)
    if nup not in (1, 2, 4):
        nup = 1
    per = {}
    for k, v in (page_copies or {}).items():
        try:
            per[int(k)] = max(0, int(v))
        except Exception:
            pass
    doc = _PdfDoc(path)
    try:
        if not doc.page_count:
            raise RuntimeError("这个 PDF 没有页面")
        skip = {int(p) for p in (blank_pages or ())}
        keep = [i for i in range(doc.page_count)
                if (i + 1) not in skip and per.get(i + 1, base) > 0]
        if not keep:
            raise RuntimeError("整份 PDF 都是空白页，已跳过")

        def copies_of(page_no):
            return per.get(page_no, base)

        custom = any(copies_of(i + 1) != base for i in keep) or any(
            per.get(i + 1, base) == 0 for i in range(doc.page_count)
            if (i + 1) not in skip)
        w0, h0 = doc.page_size(0)
        base_landscape = w0 > h0
        if nup > 1:
            landscape = (orient != "portrait")     # 拼版默认横向更省纸
        elif orient == "landscape":
            landscape = True
        elif orient == "portrait":
            landscape = False
        else:
            landscape = base_landscape
        if custom:
            # 分页份数：严格按页序展开，同一页的份数连着打完再打下一页
            # 例：第 1 页 2 份、其余 1 份 → 1,1,2,3…（而不是 1,2,3 再补一张 1）
            batches = [[i for i in keep for _n in range(copies_of(i + 1))]]
        else:
            batches = [list(keep) for _c in range(base)]
        for this_round in batches:
            if not this_round:
                continue
            dc = _make_dc(printer_name, landscape, duplex)
            # 实测校准（HP LaserJet Pro P1100 单页试打量的）：纸张 297mm 长边方向
            # 实际被拉长约 0.58%（源边对齐时远端会多出 1.5mm，竖版表现为下边距
            # 1.85cm、横版表现为左边距 1.85cm），210mm 短边方向准确。
            # 竖版：y 轴从顶边对齐拉长；横版：x 轴从右边对齐拉长。
            x_cal, y_cal = (1.0, 0.0), (1.0, 0.0)
            if printer_name and "P1100" in printer_name:
                _a = 1.00584
                try:
                    if landscape:
                        _l = dc.GetDeviceCaps(win32con.PHYSICALWIDTH) * 25.4 / (
                            dc.GetDeviceCaps(88) or 600)
                        x_cal = (_a, (1.0 - _a) * _l)
                    else:
                        y_cal = (_a, 0.0)
                except Exception:
                    x_cal, y_cal = (1.0, 0.0), (1.0, 0.0)
            try:
                pw = dc.GetDeviceCaps(win32con.HORZRES)
                ph = dc.GetDeviceCaps(win32con.VERTRES)
                # 设备实际方向校验：DEVMODE 万一没生效（部分驱动会忽略），
                # 按真实方向补救，避免把图贴到错误的纸张上
                try:
                    # 按物理纸张宽高判断 DC 真实方向（之前用 GetDeviceCaps(10) 取到的是
                    # VERTRES 不是方向，恒不成立，导致横版页被强制当竖版旋转）
                    real_land = dc.GetDeviceCaps(win32con.PHYSICALWIDTH) > dc.GetDeviceCaps(
                        win32con.PHYSICALHEIGHT)
                except Exception:
                    real_land = landscape
                if real_land != landscape and pw and ph:
                    landscape = real_land
                try:
                    dc.SetStretchBltMode(win32con.COLORONCOLOR)
                except Exception:
                    pass
                dpi_use = min(PDF_RENDER_DPI_MAX, max(PDF_RENDER_DPI,
                                                     dc.GetDeviceCaps(win32con.LOGPIXELSY)))
                dc.StartDoc("批量打印 - %s" % os.path.basename(path))
                try:
                    if nup > 1:
                        for k in range(0, len(this_round), nup):
                            chunk = this_round[k:k + nup]
                            canvas = _compose_nup(doc, chunk, dpi_use, pw, ph, nup)
                            dc.StartPage()
                            _raw_blit(dc.GetHandleOutput(), canvas, 0, 0)
                            dc.EndPage()
                            if _DUMP_DIR:
                                try:
                                    canvas.save(os.path.join(_DUMP_DIR, "%s_nup%02d.png" % (
                                        os.path.splitext(os.path.basename(path))[0], k // nup + 1)))
                                except Exception:
                                    pass
                    else:
                        for i in this_round:
                            img = doc.render(i, dpi_use)
                            pw_pt, ph_pt = doc.page_size(i)
                            page_landscape = pw_pt > ph_pt
                            if page_landscape != landscape:
                                img = img.rotate(90, expand=True)
                                pw_pt, ph_pt = ph_pt, pw_pt
                            if img.mode != "RGB":
                                img = img.convert("RGB")
                            if orient == "fitwidth":
                                # 适应一页宽：按页宽缩放定比例，再按页高切片续页
                                scale = pw / float(img.width)
                                total_h = max(1, int(round(img.height * scale)))
                                slices = (total_h + ph - 1) // ph
                                for s in range(slices):
                                    top = s * ph
                                    band_h = min(ph, total_h - top)
                                    if band_h <= 0:
                                        break
                                    st = int(top / scale)
                                    sb = int((top + band_h) / scale + 0.999999)
                                    st = max(0, min(img.height - 1, st))
                                    sb = max(st + 1, min(img.height, sb))
                                    piece = img.crop((0, st, img.width, sb))
                                    piece = piece.resize((pw, band_h), Image.LANCZOS)
                                    dc.StartPage()
                                    _raw_blit(dc.GetHandleOutput(), piece, 0, 0)
                                    dc.EndPage()
                            else:
                                dc.StartPage()
                                _blit_exact_page(dc, img, pw_pt, ph_pt,
                                                 x_cal=x_cal, y_cal=y_cal)
                                dc.EndPage()
                            if _DUMP_DIR:
                                try:
                                    img.save(os.path.join(_DUMP_DIR, "%s_p%02d.png" % (
                                        os.path.splitext(os.path.basename(path))[0], i + 1)))
                                except Exception:
                                    pass
                finally:
                    dc.EndDoc()
            finally:
                dc.DeleteDC()
        total_sheets = sum(copies_of(i + 1) for i in keep)
        skipped_pages = sorted(p for p in per if per[p] == 0 and p not in skip)
        if total_sheets == len(keep) * base:
            note = "已发送 %d 份（%d 页）" % (base, len(keep))
        else:
            diff = [p for p in sorted(per) if per[p] != base and per[p] > 0 and p not in skip]
            note = "已发送 %d 张（共 %d 页，按分页份数）" % (total_sheets, len(keep))
            if diff:
                note = "已发送 %d 张（%s，其余 %d 份）" % (
                    total_sheets,
                    "、".join("第%d页×%d" % (p, per[p]) for p in diff[:4]) + ("…" if len(diff) > 4 else ""),
                    base)
        if skipped_pages:
            note += "，只打 %d 页" % len(keep)
        if nup > 1:
            note += "，%d合1" % nup
        if duplex in (2, 3):
            note += "，双面%s" % ("长边" if duplex == 2 else "短边")
        elif duplex == 1:
            note += "，单面"
        if skip:
            note += "，跳过 %d 页空白" % len(skip)
        return note
    finally:
        doc.close()


def test_pdf_printer(printer_name):
    """PDF 打印前确认打印机可用"""
    dc = _make_dc(printer_name, False)
    try:
        return True, printer_name
    finally:
        dc.DeleteDC()
