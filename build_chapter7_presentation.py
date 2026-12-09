from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import re

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.util import Inches, Pt
from pptx.oxml.ns import qn

from reportlab.pdfgen import canvas as pdfcanvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.colors import HexColor
import arabic_reshaper
from bidi.algorithm import get_display

ROOT = Path(__file__).resolve().parent
PPTX_PATH = ROOT / "chapter-7-guilds-presentation.pptx"
PDF_PATH = ROOT / "chapter-7-guilds-presentation.pdf"

W, H = 13.333333, 7.5
SCALE = 72

# restrained editorial palette: deep ink, sea green, warm amber, paper
C = {
    "navy": "#122B3A",
    "navy2": "#1B3A4B",
    "ink": "#203744",
    "muted": "#607681",
    "teal": "#16877E",
    "teal2": "#2A9D90",
    "mint": "#DDF0EA",
    "mint2": "#EEF7F3",
    "gold": "#E4AD52",
    "gold2": "#F7EEDC",
    "coral": "#D87866",
    "coral2": "#F8EAE5",
    "blue2": "#E9F0F4",
    "paper": "#F4F6F3",
    "white": "#FFFFFF",
    "line": "#D9E3E0",
    "line_dark": "#466271",
}

PPT_FONT = "Tahoma"
PDF_REGULAR = "DejaVu"
PDF_BOLD = "DejaVu-Bold"
RESHAPER = arabic_reshaper.ArabicReshaper(configuration={"delete_harakat": False, "support_ligatures": True})


def fa_num(n: int, width: int = 0) -> str:
    s = str(n).zfill(width)
    return s.translate(str.maketrans("0123456789", "۰۱۲۳۴۵۶۷۸۹"))


def ppt_rgb(value: str) -> RGBColor:
    value = value.lstrip("#")
    return RGBColor(int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16))


def bidi(s: str) -> str:
    return get_display(RESHAPER.reshape(s), base_dir="R")


class PptxRenderer:
    def __init__(self, slide):
        self.slide = slide

    def background(self, color: str):
        fill = self.slide.background.fill
        fill.solid()
        fill.fore_color.rgb = ppt_rgb(color)

    def rect(self, x, y, w, h, fill, radius=0.0, line=None, line_width=1.0):
        shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE
        sh = self.slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
        sh.fill.solid()
        sh.fill.fore_color.rgb = ppt_rgb(fill)
        if line:
            sh.line.color.rgb = ppt_rgb(line)
            sh.line.width = Pt(line_width)
        else:
            sh.line.fill.background()
        if radius and hasattr(sh, "adjustments"):
            try:
                sh.adjustments[0] = 0.12
            except Exception:
                pass
        return sh

    def circle(self, cx, cy, r, fill, line=None, line_width=1.0):
        sh = self.slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx-r), Inches(cy-r), Inches(2*r), Inches(2*r))
        sh.fill.solid()
        sh.fill.fore_color.rgb = ppt_rgb(fill)
        if line:
            sh.line.color.rgb = ppt_rgb(line)
            sh.line.width = Pt(line_width)
        else:
            sh.line.fill.background()
        return sh

    def line(self, x1, y1, x2, y2, color, width=1.25):
        sh = self.slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
        sh.line.color.rgb = ppt_rgb(color)
        sh.line.width = Pt(width)
        return sh

    def text(self, x, y, w, h, text, size=16, color=None, bold=False, align="right", valign="middle", margin=0.02, leading=1.12):
        tb = self.slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = tb.text_frame
        tf.clear()
        tf.word_wrap = True
        tf.auto_size = MSO_AUTO_SIZE.NONE
        tf.margin_left = Inches(margin)
        tf.margin_right = Inches(margin)
        tf.margin_top = Inches(margin)
        tf.margin_bottom = Inches(margin)
        tf.vertical_anchor = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}[valign]
        parts = text.split("\n")
        for i, part in enumerate(parts):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.text = part
            p.alignment = {"right": PP_ALIGN.RIGHT, "center": PP_ALIGN.CENTER, "left": PP_ALIGN.LEFT}[align]
            p.space_before = Pt(0)
            p.space_after = Pt(0)
            p.line_spacing = leading
            ppr = p._p.get_or_add_pPr()
            ppr.set("rtl", "1")
            for run in p.runs:
                run.font.name = PPT_FONT
                run.font.size = Pt(size)
                run.font.bold = bold
                if color:
                    run.font.color.rgb = ppt_rgb(color)
                rpr = run._r.get_or_add_rPr()
                rpr.set("lang", "fa-IR")
                rpr.set("rtl", "1")
                # Set complex-script as well as Latin typefaces for reliable Persian rendering.
                for tag in ("a:latin", "a:ea", "a:cs"):
                    node = rpr.find(qn(tag))
                    if node is None:
                        from pptx.oxml.xmlchemy import OxmlElement
                        node = OxmlElement(tag)
                        rpr.append(node)
                    node.set("typeface", PPT_FONT)
        return tb


class PdfRenderer:
    def __init__(self, pdf):
        self.pdf = pdf

    def _xy(self, x, y):
        return x * SCALE, H * SCALE - y * SCALE

    def background(self, color: str):
        self.pdf.setFillColor(HexColor(color))
        self.pdf.rect(0, 0, W*SCALE, H*SCALE, stroke=0, fill=1)

    def rect(self, x, y, w, h, fill, radius=0.0, line=None, line_width=1.0):
        self.pdf.setFillColor(HexColor(fill))
        if line:
            self.pdf.setStrokeColor(HexColor(line))
            self.pdf.setLineWidth(line_width)
        else:
            self.pdf.setStrokeColor(HexColor(fill))
            self.pdf.setLineWidth(0)
        px, py = x*SCALE, H*SCALE-(y+h)*SCALE
        if radius:
            self.pdf.roundRect(px, py, w*SCALE, h*SCALE, min(radius*SCALE, h*SCALE/2), stroke=1 if line else 0, fill=1)
        else:
            self.pdf.rect(px, py, w*SCALE, h*SCALE, stroke=1 if line else 0, fill=1)

    def circle(self, cx, cy, r, fill, line=None, line_width=1.0):
        self.pdf.setFillColor(HexColor(fill))
        if line:
            self.pdf.setStrokeColor(HexColor(line))
            self.pdf.setLineWidth(line_width)
        else:
            self.pdf.setStrokeColor(HexColor(fill))
            self.pdf.setLineWidth(0)
        self.pdf.circle(cx*SCALE, H*SCALE-cy*SCALE, r*SCALE, stroke=1 if line else 0, fill=1)

    def line(self, x1, y1, x2, y2, color, width=1.25):
        self.pdf.setStrokeColor(HexColor(color))
        self.pdf.setLineWidth(width)
        self.pdf.line(x1*SCALE, H*SCALE-y1*SCALE, x2*SCALE, H*SCALE-y2*SCALE)

    def _wrap(self, text, max_width, font, size):
        all_lines = []
        for para in text.split("\n"):
            if not para:
                all_lines.append("")
                continue
            words = para.split()
            cur = ""
            for word in words:
                test = word if not cur else cur + " " + word
                visual = bidi(test)
                if cur and pdfmetrics.stringWidth(visual, font, size) > max_width:
                    all_lines.append(cur)
                    cur = word
                else:
                    cur = test
            if cur:
                all_lines.append(cur)
        return all_lines

    def text(self, x, y, w, h, text, size=16, color=None, bold=False, align="right", valign="middle", margin=0.02, leading=1.12):
        font = PDF_BOLD if bold else PDF_REGULAR
        self.pdf.setFont(font, size)
        self.pdf.setFillColor(HexColor(color or C["ink"]))
        max_width = max(8, (w - 2*margin) * SCALE)
        lines = self._wrap(text, max_width, font, size)
        step = size * leading
        total = max(size, len(lines) * step)
        top_pt = y * SCALE + margin * SCALE
        if valign == "middle":
            first_baseline = H*SCALE - top_pt - (h*SCALE - 2*margin*SCALE - total)/2 - size*0.92
        elif valign == "bottom":
            first_baseline = H*SCALE - (y+h-margin)*SCALE - size*0.92 - (len(lines)-1)*step
        else:
            first_baseline = H*SCALE - top_pt - size*0.92
        for i, line_text in enumerate(lines):
            visual = bidi(line_text)
            baseline = first_baseline - i*step
            if align == "right":
                self.pdf.drawRightString((x+w-margin)*SCALE, baseline, visual)
            elif align == "left":
                self.pdf.drawString((x+margin)*SCALE, baseline, visual)
            else:
                self.pdf.drawCentredString((x+w/2)*SCALE, baseline, visual)


class DualCanvas:
    def __init__(self, pptx_renderer, pdf_renderer):
        self.pptx = pptx_renderer
        self.pdf = pdf_renderer

    def background(self, *a, **kw):
        self.pptx.background(*a, **kw); self.pdf.background(*a, **kw)

    def rect(self, *a, **kw):
        self.pptx.rect(*a, **kw); self.pdf.rect(*a, **kw)

    def circle(self, *a, **kw):
        self.pptx.circle(*a, **kw); self.pdf.circle(*a, **kw)

    def line(self, *a, **kw):
        self.pptx.line(*a, **kw); self.pdf.line(*a, **kw)

    def text(self, *a, **kw):
        self.pptx.text(*a, **kw); self.pdf.text(*a, **kw)


def source_text(c: DualCanvas, text: str):
    c.text(0.78, 1.25, 11.80, 0.24, text, size=9.5, color=C["muted"], align="right", valign="middle", margin=0)


def frame(c: DualCanvas, number: int, title: str, source: str):
    c.background(C["paper"])
    c.rect(12.48, 0.48, 0.14, 0.38, C["teal"], radius=0.06)
    c.text(0.73, 0.40, 4.8, 0.25, "ارائه آموزشی  ·  فصل هفتم", size=10, color=C["teal"], bold=True, align="left", margin=0)
    c.text(0.73, 0.72, 11.85, 0.52, title, size=25.5, color=C["navy"], bold=True, align="right", margin=0)
    source_text(c, source)
    c.line(0.68, 7.02, 12.65, 7.02, C["line"], 0.8)
    c.text(0.73, 7.08, 5.4, 0.20, "قانون نظام صنفی کشور  |  فصل هفتم", size=8.6, color=C["muted"], align="left", margin=0)
    c.text(11.50, 7.07, 1.12, 0.22, f"{fa_num(number,2)} / ۱۱", size=9, color=C["muted"], bold=True, align="right", margin=0)
    # Progress indicator: one highlighted segment among eleven.
    start_x, seg_w, gap = 7.85, 0.22, 0.055
    for i in range(11):
        c.rect(start_x + i*(seg_w+gap), 7.14, seg_w, 0.055, C["teal"] if i < number else C["line"], radius=0.025)


def takeaway_card(c: DualCanvas, text: str):
    """A short visual takeaway; the full speaking script lives in PowerPoint notes."""
    c.rect(0.68, 5.22, 11.97, 1.16, C["mint2"], radius=0.14, line=C["line"], line_width=0.7)
    c.rect(12.42, 5.43, 0.09, 0.74, C["teal"], radius=0.035)
    c.text(9.36, 5.33, 2.85, 0.23, "نکته کلیدی", size=10.4, color=C["teal"], bold=True, align="right", margin=0)
    c.text(0.98, 5.67, 11.15, 0.50, text, size=14.5, color=C["ink"], bold=True, align="right", valign="middle", margin=0.01, leading=1.12)


def add_card(c: DualCanvas, x, y, w, h, title, body="", accent=None, fill=None, title_size=17.0, body_size=13.2, title_color=None, body_color=None):
    fill = fill or C["white"]
    accent = accent or C["teal"]
    c.rect(x, y, w, h, fill, radius=0.13, line=C["line"], line_width=0.7)
    c.rect(x+w-0.13, y+0.19, 0.055, h-0.38, accent, radius=0.025)
    c.text(x+0.18, y+0.14, w-0.43, 0.40, title, size=title_size, color=title_color or C["navy"], bold=True, align="right", margin=0.01)
    if body:
        c.text(x+0.18, y+0.58, w-0.43, h-0.70, body, size=body_size, color=body_color or C["muted"], align="right", valign="top", margin=0.01, leading=1.14)


SLIDES = [
    {
        "title": "هیأت عالی نظارت",
        "source": "فصل هفتم قانون نظام صنفی کشور  |  مواد ۵۳ تا ۵۶",
        "script": "سلام. موضوع ارائه من فصل هفتم قانون نظام صنفی کشور، یعنی «هیأت عالی نظارت» است. این فصل در مواد ۵۳ تا ۵۶ ترکیب هیأت، نقش دبیرخانه، اختیارات و امکان تفویض وظایف را توضیح می‌دهد. در این ارائه متن قانون را به زبان ساده می‌خوانم و با مثال صدور پروانه کسب و نرخ‌گذاری نشان می‌دهم این ساختار چگونه از تصمیم ملی به اجرای محلی می‌رسد.",
    },
    {
        "title": "جایگاه هیأت در نقشه نظام صنفی",
        "source": "پیش‌زمینه قانونی: ماده ۱۱  |  وظایف اصلی: برنامه‌ریزی، هدایت، هماهنگی و نظارت",
        "script": "برای فهم جایگاه هیأت، آن را در بالاترین سطح زنجیره ببینیم. ماده ۱۱ می‌گوید این هیأت برای برنامه‌ریزی، هدایت، هماهنگی و نظارت بر اتحادیه‌ها، اتاق‌های اصناف شهرستان، اتاق اصناف ایران و کمیسیون‌های نظارت تشکیل می‌شود و بالاترین مرجع نظارت بر امور اصناف کشور است. پس تمرکز این فصل، هماهنگی در مقیاس ملی است.",
    },
    {
        "title": "ترکیب هیأت؛ تصمیم‌گیری چندبخشی",
        "source": "ماده ۵۳ قانون نظام صنفی کشور  |  دو نماینده کمیسیون اقتصادی مجلس: ناظر و بدون حق رأی",
        "script": "ماده ۵۳ هیأت را فقط از مدیران دولتی تشکیل نمی‌دهد. وزیر صمت رئیس است و پنج وزیر دیگر نیز حضور دارند. در کنار دولت، رئیس شورای عالی استان‌ها، فرمانده نیروی انتظامیِ نام‌برده در قانون، نمایندگان تشکل‌های اصناف، بازرگانی و تعاون و نماینده بسیج اصناف هم عضو هستند. دو نماینده کمیسیون اقتصادی مجلس ناظرند و حق رأی ندارند. این ترکیب، صنفی‌بودن موضوع و چندبخشی‌بودن تصمیم را کنار هم می‌نشاند.",
    },
    {
        "title": "قانون برای جلسه چه می‌گوید؟",
        "source": "ماده ۵۳، تبصره‌های ۱ تا ۳  |  تفاوت میان عضو، ناظر و کارشناس دعوت‌شده",
        "script": "قانون میان عضو، ناظر و کارشناس تفاوت می‌گذارد. جلسات با نصاب اکثریت نسبی اعضا رسمیت می‌یابد. اگر دستور جلسه مرتبط باشد، وزیران دیگر نیز با حق رأی شرکت می‌کنند؛ اما دو نماینده مجلس در این ساختار ناظرِ بدون حق رأی هستند. هیأت همچنین می‌تواند صاحب‌نظران را برای حضور بدون رأی دعوت کند. بنابراین همه حاضرین جلسه، جایگاه یکسانی ندارند.",
    },
    {
        "title": "دبیرخانه؛ بازوی اجرایی هیأت",
        "source": "ماده ۵۴  |  محل استقرار: وزارت صنعت، معدن و تجارت",
        "script": "طبق ماده ۵۴، دبیرخانه در وزارت صمت مستقر است و بازوی اجرایی هیأت به شمار می‌آید. کار آن هماهنگ‌کردن امور، تهیه و تدوین نوشته‌های مورد نیاز برای تصمیم‌گیری و ارائه پیشنهاد است. تشکیلات اداری و مالی دبیرخانه هم تابع آیین‌نامه‌ای است که وزیر صمت تصویب می‌کند. به زبان ساده، هیأت تصمیم‌ساز است و دبیرخانه کار آماده‌سازی و پیگیری را منظم می‌کند.",
    },
    {
        "title": "اختیارات ماده ۵۵ در سه خوشه",
        "source": "ماده ۵۵  |  خلاصه‌سازی آموزشیِ بندهای قانونی، نه فهرست کامل متن ماده",
        "script": "ماده ۵۵ را می‌توان در سه خوشه خواند. نخست، سلامت تشکل‌ها: قانون امکان ابطال انتخابات یا عزل هیأت‌رئیسه بعضی نهادهای صنفی را پیش‌بینی کرده است. دوم، هماهنگی و نظارت: حل اختلاف میان کمیسیون‌ها و اتاق‌ها و تدوین دستورالعمل صدور پروانه کسب. سوم، سامان‌دهی بازار: تعیین صنوف مشمول و تصویب دستورالعمل‌های نرخ‌گذاری و راهکارهای اجرایی کالاها و خدمات. همه این اختیارها در محدوده قانون معنا دارند.",
    },
    {
        "title": "از سیاست ملی تا اجرای محلی",
        "source": "نمونه آموزشی بر پایه ماده ۵۵، بند «د»  |  دستورالعمل صدور پروانه کسب",
        "script": "این نمودار، مسیر آموزشی یک دستورالعمل کشوری را نشان می‌دهد: هیأت عالی نظارت جهت و قواعد کلان را تعیین می‌کند؛ دبیرخانه متن و هماهنگی لازم را پیش می‌برد؛ سپس کمیسیون‌های نظارت و تشکل‌های صنفی در حوزه خود پیگیری می‌کنند. برای نمونه، دستورالعمل نظارت بر صدور پروانه کسب می‌تواند معیار واحدی در سراسر کشور ایجاد کند. جزئیات هر فرایند، تابع ماده و آیین‌نامه مربوط است.",
    },
    {
        "title": "نرخ‌گذاری؛ نمونه ملموس از اجرای قانون",
        "source": "مواد ۵۵ بند «ط» و ۵۱  |  بررسی تکمیلی: دستورالعمل نرخ‌گذاری اتاق اصناف ایران",
        "script": "یک نمونه ملموس، نرخ‌گذاری است. بند «ط» ماده ۵۵ اختیار تصویب دستورالعمل‌های نرخ‌گذاری را به هیأت می‌دهد. سپس ماده ۵۱ می‌گوید کمیسیون نظارت، نرخ کالاها و خدمات عمومی و انحصاری و کالاهای اساسی یارانه‌ای یا ضروری را که هیأت قیمت‌گذاری آن‌ها را لازم تشخیص داده، بر پایه همان دستورالعمل برای مدتی معین تعیین می‌کند. دستورالعمل منتشرشده در وبگاه اتاق اصناف ایران هم مسیر پیشنهاد اتحادیه، بررسی اتاق و کمیته نرخ‌گذاری تا تصویب کمیسیون را شرح می‌دهد.", 
    },
    {
        "title": "نظارت مؤثر، پاسخ‌گو هم هست",
        "source": "نکته تحلیلی بر پایه ماده ۵۵  |  اصول سه‌گانه زیر نقل‌قول مستقیم از قانون نیستند",
        "script": "قدرت نظارت، مسئولیت هم می‌آورد. ماده ۵۵ امکان ابطال انتخابات یا عزل برخی هیأت‌رئیسه‌ها را پیش‌بینی می‌کند؛ پس اعمال این اختیار باید به مستند قانونی و حدود صلاحیت تکیه داشته باشد. شفاف‌گویی درباره دلیل تصمیم، ثبت روند و اطلاع‌رسانی روشن، از نظر حکمرانی به پاسخ‌گویی کمک می‌کند. این سه اصل، تحلیل آموزشی من از متن قانون‌اند، نه نقل‌قول جداگانه ماده.",
    },
    {
        "title": "تفویض؛ نزدیک‌کردن اجرا به استان",
        "source": "ماده ۵۶  |  عبارت کلیدی قانون: «بخشی از وظایف»",
        "script": "ماده ۵۶ می‌گوید هیأت می‌تواند بخشی از وظایف خود را به کمیسیون‌های نظارت مراکز استان‌ها تفویض کند. واژه «بخشی» مهم است؛ قانون از انتقال همه اختیارها صحبت نمی‌کند. از نگاه اجرایی، تفویض می‌تواند تصمیم را به شرایط محلی نزدیک‌تر کند و پیگیری را سریع‌تر سازد. برای آن‌که هماهنگی ملی هم حفظ شود، شرح وظیفه، معیار اجرا و مسیر گزارش‌دهی باید روشن باشد.",
    },
    {
        "title": "جمع‌بندی؛ از قانون تا اجرا",
        "source": "منابع در همین اسلاید  |  متن پیوست و منابع تکمیلی وبگاه اتاق اصناف ایران",
        "script": "اگر بخواهم فصل را در یک جمله جمع‌بندی کنم، هیأت عالی نظارت حلقه اتصال سیاست ملی، هماهنگی نهادهای صنفی و اجرای قانون است. ماده ۵۳ ترکیب، ماده ۵۴ دبیرخانه، ماده ۵۵ اختیارها و ماده ۵۶ تفویض محدود وظایف را معرفی می‌کند. پیام اصلی این است: نظارت کارآمد، هم به هماهنگی مرکزی نیاز دارد و هم به اجرای شفاف و پاسخ‌گو در استان‌ها.",
    },
]

TAKEAWAYS = [
    "",
    "ماده ۱۱، هیأت را در جایگاه هماهنگ‌کننده ملیِ نهادهای اصلی نظام صنفی قرار می‌دهد.",
    "در ترکیب هیأت، دولت، نهادهای صنفی و اقتصادی و نقش نظارتی مجلس کنار هم قرار می‌گیرند.",
    "قانون میان عضوِ رأی‌دهنده، ناظر و کارشناسِ دعوت‌شده تفاوت می‌گذارد.",
    "دبیرخانه، هماهنگی و آماده‌سازی کارهای هیأت را پشتیبانی می‌کند.",
    "اختیارهای ماده ۵۵ از سلامت تشکل‌ها تا نظارت و چارچوب بازار را دربرمی‌گیرند.",
    "دستورالعمل ملی زمانی اثر دارد که مسیر اجرا و نظارت محلی هم روشن باشد.",
    "چارچوب نرخ‌گذاری ملی و تعیین نرخ در سطح محلی، دو بخش مکمل‌اند.",
    "نظارت مؤثر باید مستند به قانون، شفاف و پاسخ‌گو باشد.",
    "ماده ۵۶ از تفویض بخشی از وظایف سخن می‌گوید، نه واگذاری همه اختیارها.",
    "",
]


def draw_cover(c: DualCanvas):
    c.background(C["navy"])
    c.rect(12.50, 0.58, 0.16, 0.72, C["gold"], radius=0.07)
    c.text(6.30, 0.76, 5.85, 0.34, "قانون‌خوانی  ·  ارائه آموزشی", size=12, color=C["gold"], bold=True, align="right", margin=0)
    c.text(5.20, 1.42, 6.95, 0.90, "هیأت عالی نظارت", size=36, color=C["white"], bold=True, align="right", margin=0)
    c.text(5.20, 2.34, 6.95, 0.52, "فصل هفتم قانون نظام صنفی کشور", size=22, color=C["white"], align="right", margin=0)
    c.text(6.35, 3.04, 5.78, 0.36, "مواد ۵۳ تا ۵۶   |   ۱۱ اسلاید", size=13, color=C["mint"], bold=True, align="right", margin=0)
    c.text(6.20, 3.58, 5.90, 0.34, "از سیاست ملی تا اجرای محلی", size=16, color="#AFC7D1", align="right", margin=0)

    # Abstract governance network: the central node is linked to four functions.
    cx, cy = 3.02, 2.57
    points = [(1.25,1.58),(4.54,1.62),(1.23,3.62),(4.64,3.63),(3.0,0.95),(3.02,4.02)]
    for x,y in points:
        c.line(cx,cy,x,y,C["line_dark"],1.25)
    c.circle(cx, cy, 0.78, C["teal"], line="#72C9BB", line_width=1.2)
    c.text(cx-0.63, cy-0.29, 1.26, 0.55, "نظام\nصنفی", size=18, color=C["white"], bold=True, align="center", margin=0.02, leading=1.03)
    labels = ["هدایت", "هماهنگی", "نظارت", "اجرا", "قانون", "بازار"]
    for (x,y), label, col in zip(points, labels, [C["gold"], C["coral"], C["mint"], C["gold"], C["coral"], C["mint"]]):
        c.circle(x, y, 0.22, col)
        c.text(x-0.53, y+0.27, 1.06, 0.25, label, size=10.5, color="#D8E6E8", bold=True, align="center", margin=0)
    c.rect(0.70, 4.65, 4.70, 0.32, C["navy2"], radius=0.12)
    c.text(0.82, 4.67, 4.45, 0.25, "ترکیب  ·  دبیرخانه  ·  اختیارها  ·  تفویض", size=10.5, color=C["mint"], align="center", margin=0)
    cover_items = [
        (8.85, "۵۳", "ترکیب هیأت", C["teal"]),
        (4.78, "۵۴", "دبیرخانه", C["coral"]),
        (0.71, "۵۵", "اختیار و تفویض", C["gold"]),
    ]
    for x, number, label, accent in cover_items:
        c.rect(x, 5.45, 3.78, 0.83, C["navy2"], radius=0.14, line=C["line_dark"], line_width=0.7)
        c.circle(x+3.34, 5.87, 0.19, accent)
        c.text(x+3.08, 5.69, 0.52, 0.33, number, size=10.7, color=C["white"], bold=True, align="center", margin=0)
        c.text(x+0.24, 5.63, 2.66, 0.47, label, size=15.3, color=C["white"], bold=True, align="right", margin=0)
    c.line(0.68, 7.02, 12.65, 7.02, C["line_dark"], 0.8)
    c.text(0.73, 7.08, 5.4, 0.20, "قانون نظام صنفی کشور  |  فصل هفتم", size=8.6, color="#AFC7D1", align="left", margin=0)
    c.text(11.50, 7.07, 1.12, 0.22, "۰۱ / ۱۱", size=9, color="#AFC7D1", bold=True, align="right", margin=0)
    start_x, seg_w, gap = 7.85, 0.22, 0.055
    for i in range(11):
        c.rect(start_x + i*(seg_w+gap), 7.14, seg_w, 0.055, C["teal"] if i == 0 else C["line_dark"], radius=0.025)


def draw_slide_2(c):
    frame(c, 2, SLIDES[1]["title"], SLIDES[1]["source"])
    c.rect(4.43, 1.63, 4.45, 0.72, C["navy"], radius=0.16)
    c.circle(4.78, 1.99, 0.10, C["gold"])
    c.text(4.98, 1.72, 3.67, 0.52, "هیأت عالی نظارت\nمرجع ملی نظارت بر امور اصناف", size=16.0, color=C["white"], bold=True, align="right", margin=0.01, leading=1.05)
    # hierarchy / oversight network
    mid_x, join_y = 6.65, 2.86
    c.line(mid_x, 2.35, mid_x, join_y, C["teal"], 1.4)
    c.line(2.12, join_y, 11.17, join_y, C["teal"], 1.4)
    xs = [0.73, 3.77, 6.81, 9.85]
    names = ["کمیسیون‌های نظارت", "اتاق اصناف ایران", "اتاق‌های اصناف شهرستان", "اتحادیه‌ها"]
    desc = ["ارتباط و پایش", "هماهنگی ملی", "سطح شهرستان", "تشکل‌های صنفی"]
    for i, (x, name, sub) in enumerate(zip(xs, names, desc)):
        center = x+1.38
        c.line(center, join_y, center, 3.34, C["teal"], 1.15)
        c.circle(center, 3.34, 0.075, C["teal"])
        c.rect(x, 3.41, 2.76, 1.12, C["white"], radius=0.13, line=C["line"], line_width=0.7)
        c.text(x+0.15, 3.55, 2.45, 0.42, name, size=15.2, color=C["navy"], bold=True, align="center", margin=0.01)
        c.text(x+0.15, 4.02, 2.45, 0.30, sub, size=11.3, color=C["muted"], align="center", margin=0.01)
    c.rect(2.22, 4.65, 8.86, 0.28, C["mint"], radius=0.11)
    c.text(2.35, 4.65, 8.60, 0.26, "ماده ۱۱: برنامه‌ریزی  ·  هدایت  ·  هماهنگی  ·  نظارت", size=11.2, color=C["teal"], bold=True, align="center", margin=0)
    takeaway_card(c, TAKEAWAYS[1])


def draw_slide_3(c):
    frame(c, 3, SLIDES[2]["title"], SLIDES[2]["source"])
    add_card(c, 6.88, 1.55, 5.73, 1.42, "دولت؛ رئیس و پنج وزیر", "رئیس: وزیر صمت  |  فرهنگ، کشور، بهداشت، دادگستری و اقتصاد", accent=C["teal"], fill=C["mint2"], title_size=17, body_size=13.6)
    add_card(c, 0.73, 1.55, 5.73, 1.42, "تشکل‌ها و اقتصاد", "هیأت‌رئیسه اتاق اصناف ایران  ·  رئیس اتاق بازرگانی  ·  دبیرکل اتاق تعاون  ·  نماینده بسیج اصناف", accent=C["gold"], fill=C["gold2"], title_size=17, body_size=13.2)
    add_card(c, 6.88, 3.16, 5.73, 1.42, "نهادهای عمومی", "رئیس شورای عالی استان‌ها  ·  فرمانده نیروی انتظامیِ نام‌برده در قانون", accent=C["coral"], fill=C["coral2"], title_size=17, body_size=13.5)
    add_card(c, 0.73, 3.16, 5.73, 1.42, "مجلس؛ نقش نظارتی", "دو نماینده از کمیسیون اقتصادی مجلس  ·  ناظر، بدون حق رأی", accent=C["teal"], fill=C["blue2"], title_size=17, body_size=13.5)
    takeaway_card(c, TAKEAWAYS[2])


def draw_slide_4(c):
    frame(c, 4, SLIDES[3]["title"], SLIDES[3]["source"])
    # Three roles, explicitly distinguished.
    cards = [
        (8.90, C["mint2"], C["teal"], "عضو رسمی", "شرکت در تصمیم‌گیری\nطبق ترکیب ماده ۵۳"),
        (4.77, C["gold2"], C["gold"], "دو نماینده مجلس", "ناظر\nبدون حق رأی"),
        (0.64, C["blue2"], C["coral"], "کارشناس دعوتی", "حضور برای اظهارنظر\nبدون حق رأی"),
    ]
    for x, fill, accent, title, desc in cards:
        c.rect(x, 1.72, 3.78, 1.74, fill, radius=0.15, line=C["line"], line_width=0.7)
        c.circle(x+3.32, 2.12, 0.16, accent)
        c.text(x+0.22, 1.93, 3.00, 0.44, title, size=17.2, color=C["navy"], bold=True, align="right", margin=0)
        c.text(x+0.22, 2.47, 3.20, 0.62, desc, size=14.3, color=C["muted"], align="right", valign="top", margin=0.02, leading=1.12)
    c.rect(1.14, 3.82, 11.04, 0.82, C["navy"], radius=0.14)
    c.circle(11.76, 4.23, 0.13, C["gold"])
    c.text(1.52, 3.96, 10.03, 0.48, "نصاب رسمیت جلسه: حضور اکثریت نسبی اعضا  |  وزیران دیگر: بر اساس دستور جلسه، با حق رأی", size=14.0, color=C["white"], bold=True, align="center", margin=0)
    takeaway_card(c, TAKEAWAYS[3])


def draw_slide_5(c):
    frame(c, 5, SLIDES[4]["title"], SLIDES[4]["source"])
    # governance-to-secretariat path
    c.rect(9.57, 1.58, 2.78, 0.66, C["navy"], radius=0.13)
    c.text(9.76, 1.65, 2.39, 0.48, "هیأت عالی نظارت", size=16.5, color=C["white"], bold=True, align="center", margin=0)
    c.text(8.72, 1.69, 0.70, 0.40, "←", size=24, color=C["teal"], bold=True, align="center", margin=0)
    c.rect(5.39, 1.58, 3.05, 0.66, C["teal"], radius=0.13)
    c.text(5.57, 1.65, 2.69, 0.48, "دبیرخانه", size=16.5, color=C["white"], bold=True, align="center", margin=0)
    c.text(4.57, 1.65, 0.62, 0.48, "←", size=24, color=C["teal"], bold=True, align="center", margin=0)
    c.rect(1.38, 1.58, 3.08, 0.66, C["mint"], radius=0.13)
    c.text(1.55, 1.65, 2.74, 0.48, "مستقر در وزارت صمت", size=14.2, color=C["navy"], bold=True, align="center", margin=0)
    # tasks
    add_card(c, 8.88, 2.78, 3.58, 1.65, "هماهنگی امور", "پیوند دادن کارهای هیأت و نهادهای مرتبط", accent=C["teal"], fill=C["mint2"], title_size=16, body_size=12.8)
    add_card(c, 4.88, 2.78, 3.58, 1.65, "تهیه و تدوین", "آماده‌سازی مکتوبات لازم برای تصویب هیأت", accent=C["gold"], fill=C["gold2"], title_size=16, body_size=12.8)
    add_card(c, 0.88, 2.78, 3.58, 1.65, "ارائه پیشنهاد", "پشتیبانی کارشناسی از تصمیم‌سازی", accent=C["coral"], fill=C["coral2"], title_size=16, body_size=12.8)
    c.text(2.20, 4.55, 8.95, 0.30, "تشکیلات اداری و مالی: تابع آیین‌نامه مصوب وزیر صنعت، معدن و تجارت", size=11.2, color=C["muted"], align="center", margin=0)
    takeaway_card(c, TAKEAWAYS[4])


def draw_slide_6(c):
    frame(c, 6, SLIDES[5]["title"], SLIDES[5]["source"])
    # Three grouped sets of statutory powers.
    cards = [
        (8.89, C["mint2"], C["teal"], "۱  سلامت تشکل‌ها", "ابطال انتخابات یا عزل هیأت‌رئیسه اتحادیه‌ها و اتاق‌های اصناف\n\nابطال انتخابات یا عزل هیأت‌رئیسه اتاق اصناف ایران"),
        (4.72, C["blue2"], C["coral"], "۲  هماهنگی و نظارت", "رسیدگی به اختلاف میان کمیسیون نظارت و اتاق‌ها\n\nدستورالعمل صدور پروانه کسب و هماهنگی نهادها"),
        (0.55, C["gold2"], C["gold"], "۳  چارچوب بازار", "تعیین صنوف مشمول قانون\n\nدستورالعمل نرخ‌گذاری و راهکارهای اجرایی کالاها و خدمات"),
    ]
    for x, fill, accent, title, body in cards:
        c.rect(x, 1.64, 3.88, 3.12, fill, radius=0.15, line=C["line"], line_width=0.7)
        c.rect(x+3.55, 1.88, 0.08, 0.43, accent, radius=0.04)
        c.text(x+0.25, 1.83, 3.15, 0.56, title, size=17.2, color=C["navy"], bold=True, align="right", margin=0.01)
        c.line(x+0.25, 2.51, x+3.52, 2.51, C["line"], 0.8)
        c.text(x+0.25, 2.72, 3.26, 1.84, body, size=13.5, color=C["ink"], align="right", valign="top", margin=0.01, leading=1.18)
    takeaway_card(c, TAKEAWAYS[5])


def draw_slide_7(c):
    frame(c, 7, SLIDES[6]["title"], SLIDES[6]["source"])
    # right-to-left process with explicit step numbers
    stages = [
        (9.93, "۱", "هیأت عالی\nنظارت", "تعیین جهت و\nدستورالعمل ملی", C["navy"]),
        (6.90, "۲", "دبیرخانه", "آماده‌سازی متن\nو هماهنگی", C["teal"]),
        (3.87, "۳", "کمیسیون‌های\nنظارت", "پیگیری در سطح\nاستان و شهرستان", C["coral"]),
        (0.84, "۴", "اتحادیه‌ها و\nاتاق‌های اصناف", "ابلاغ، اطلاع‌رسانی\nو اجرا", C["gold"]),
    ]
    for x, n, title, body, accent in stages:
        c.rect(x, 1.65, 2.56, 2.15, C["white"], radius=0.15, line=C["line"], line_width=0.7)
        c.circle(x+2.18, 2.02, 0.21, accent)
        c.text(x+2.00, 1.83, 0.36, 0.34, n, size=11.5, color=C["white"], bold=True, align="center", margin=0)
        c.text(x+0.17, 2.30, 2.20, 0.63, title, size=15.3, color=C["navy"], bold=True, align="right", margin=0.01, leading=1.02)
        c.text(x+0.17, 3.04, 2.20, 0.52, body, size=12.0, color=C["muted"], align="right", valign="top", margin=0.01, leading=1.08)
    for x in [9.48, 6.45, 3.42]:
        c.text(x, 2.46, 0.39, 0.42, "←", size=25, color=C["teal"], bold=True, align="center", margin=0)
    c.rect(1.12, 4.12, 11.08, 0.52, C["mint"], radius=0.12)
    c.text(1.30, 4.16, 10.72, 0.41, "نمونه: دستورالعمل نظارت بر چگونگی صدور پروانه کسب  |  جزئیات اجرا تابع مقرره مربوط است", size=12.1, color=C["teal"], bold=True, align="center", margin=0)
    takeaway_card(c, TAKEAWAYS[6])


def draw_slide_8(c):
    frame(c, 8, SLIDES[7]["title"], SLIDES[7]["source"])
    # Statutory chain: high-level guideline -> local rate -> communication -> compliance.
    top_stages = [
        (9.92, "هیأت عالی نظارت", "دستورالعمل نرخ‌گذاری", C["navy"]),
        (6.89, "کمیسیون نظارت", "تعیین نرخِ موارد لازم", C["teal"]),
        (3.86, "اتاق و اتحادیه", "اعلان و ابلاغ نرخ", C["coral"]),
        (0.83, "واحد صنفی", "رعایت نرخ اعلام‌شده", C["gold"]),
    ]
    for i, (x, title, sub, accent) in enumerate(top_stages, 1):
        c.rect(x, 1.48, 2.57, 1.05, C["white"], radius=0.13, line=C["line"], line_width=0.7)
        c.circle(x+2.22, 1.78, 0.15, accent)
        c.text(x+2.08, 1.66, 0.28, 0.23, fa_num(i), size=9.5, color=C["white"], bold=True, align="center", margin=0)
        c.text(x+0.16, 1.62, 1.88, 0.31, title, size=14.4, color=C["navy"], bold=True, align="right", margin=0)
        c.text(x+0.16, 1.99, 2.20, 0.28, sub, size=10.9, color=C["muted"], align="right", margin=0)
    for x in [9.49, 6.46, 3.43]:
        c.text(x, 1.78, 0.38, 0.36, "←", size=23, color=C["teal"], bold=True, align="center", margin=0)
    c.text(0.90, 2.72, 11.52, 0.25, "در دستورالعمل نرخ‌گذاری منتشرشده در وبگاه اتاق اصناف ایران، مسیر کارشناسی چنین آمده است:", size=11.2, color=C["muted"], bold=True, align="right", margin=0)
    lower = [
        (9.92, "پیشنهاد اتحادیه"),
        (6.89, "بررسی اتاق اصناف"),
        (3.86, "نظر کمیته نرخ‌گذاری"),
        (0.83, "تصویب کمیسیون نظارت"),
    ]
    for x, label in lower:
        c.rect(x, 3.08, 2.57, 0.72, C["mint2"], radius=0.11, line=C["line"], line_width=0.6)
        c.text(x+0.13, 3.17, 2.31, 0.48, label, size=12.2, color=C["teal"], bold=True, align="center", margin=0)
    for x in [9.49, 6.46, 3.43]:
        c.text(x, 3.25, 0.38, 0.34, "←", size=21, color=C["teal"], bold=True, align="center", margin=0)
    c.rect(1.65, 4.10, 10.02, 0.47, C["gold2"], radius=0.12)
    c.text(1.82, 4.13, 9.68, 0.37, "پیوند ماده ۵۵ «دستورالعمل» با ماده ۵۱ «تعیین نرخ و اطلاع‌رسانی»", size=11.5, color=C["ink"], bold=True, align="center", margin=0)
    takeaway_card(c, TAKEAWAYS[7])


def draw_slide_9(c):
    frame(c, 9, SLIDES[8]["title"], SLIDES[8]["source"])
    c.rect(0.79, 1.52, 2.42, 0.34, C["coral2"], radius=0.12)
    c.text(0.89, 1.55, 2.22, 0.27, "برداشت تحلیلی", size=10.5, color=C["coral"], bold=True, align="center", margin=0)
    safeguards = [
        (8.86, "۱  مستند قانونی", "اختیار، دقیقاً در چارچوب ماده و صلاحیت مربوط اعمال شود.", C["teal"], C["mint2"]),
        (4.73, "۲  دلیل روشن", "چرایی تصمیم و مسیر رسیدگی برای ذی‌نفعان قابل فهم باشد.", C["gold"], C["gold2"]),
        (0.60, "۳  پاسخ‌گویی", "روند ثبت و نتیجه، شفاف و قابل پیگیری باشد.", C["coral"], C["coral2"]),
    ]
    for x, title, body, accent, fill in safeguards:
        c.rect(x, 2.10, 3.88, 2.18, fill, radius=0.15, line=C["line"], line_width=0.7)
        c.circle(x+3.37, 2.49, 0.18, accent)
        c.text(x+0.22, 2.29, 3.01, 0.43, title, size=16.8, color=C["navy"], bold=True, align="right", margin=0)
        c.text(x+0.22, 2.94, 3.22, 0.93, body, size=13.2, color=C["ink"], align="right", valign="top", margin=0.01, leading=1.15)
    c.rect(3.20, 4.49, 6.93, 0.34, C["navy"], radius=0.12)
    c.text(3.38, 4.52, 6.58, 0.25, "نظارت مؤثر = اختیار قانونی + تصمیم مستند + پاسخ‌گویی", size=11.5, color=C["white"], bold=True, align="center", margin=0)
    takeaway_card(c, TAKEAWAYS[8])


def draw_slide_10(c):
    frame(c, 10, SLIDES[9]["title"], SLIDES[9]["source"])
    # central and provincial levels with a clear, limited delegation.
    c.rect(9.30, 1.80, 2.87, 1.14, C["navy"], radius=0.15)
    c.text(9.53, 1.97, 2.40, 0.74, "هیأت عالی\nنظارت", size=17.2, color=C["white"], bold=True, align="center", margin=0.01, leading=1.05)
    c.text(8.32, 2.12, 0.68, 0.50, "←", size=28, color=C["teal"], bold=True, align="center", margin=0)
    c.rect(5.12, 1.80, 3.04, 1.14, C["mint"], radius=0.15, line=C["teal"], line_width=0.8)
    c.text(5.32, 1.96, 2.64, 0.76, "تفویضِ\nبخشی از وظایف", size=16.2, color=C["teal"], bold=True, align="center", margin=0.01, leading=1.05)
    c.text(4.16, 2.12, 0.68, 0.50, "←", size=28, color=C["teal"], bold=True, align="center", margin=0)
    c.rect(0.90, 1.80, 3.05, 1.14, C["white"], radius=0.15, line=C["line"], line_width=0.8)
    c.text(1.09, 1.95, 2.66, 0.77, "کمیسیون‌های نظارت\nمراکز استان‌ها", size=15.5, color=C["navy"], bold=True, align="center", margin=0.01, leading=1.05)
    c.text(1.36, 3.34, 10.62, 0.30, "امکان اجرایی: شناخت محلی  ·  پیگیری نزدیک‌تر  ·  حفظ چارچوب سراسری", size=12.1, color=C["muted"], bold=True, align="center", margin=0)
    # Three checkpoints
    checks = [(8.95,"شرح وظیفه روشن"),(4.90,"معیار اجرا"),(0.85,"مسیر گزارش‌دهی")]
    for x,label in checks:
        c.rect(x, 3.80, 3.48, 0.64, C["blue2"], radius=0.12)
        c.circle(x+3.11, 4.12, 0.09, C["teal"])
        c.text(x+0.17, 3.89, 2.77, 0.43, label, size=13.0, color=C["ink"], bold=True, align="center", margin=0)
    takeaway_card(c, TAKEAWAYS[9])


def draw_slide_11(c):
    frame(c, 11, SLIDES[10]["title"], SLIDES[10]["source"])
    summary = [
        (8.87, "۱", "مرجع ملی", "سیاست‌گذاری و هماهنگی"),
        (4.75, "۲", "بازوی اجرایی", "دبیرخانه در وزارت صمت"),
        (0.63, "۳", "پل اجرا", "کمیسیون‌های استانی و تفویض محدود"),
    ]
    for x, n, title, sub in summary:
        c.rect(x, 1.45, 3.82, 0.98, C["white"], radius=0.14, line=C["line"], line_width=0.7)
        c.circle(x+3.40, 1.79, 0.18, C["teal"])
        c.text(x+3.25, 1.67, 0.30, 0.24, n, size=10.7, color=C["white"], bold=True, align="center", margin=0)
        c.text(x+0.18, 1.56, 2.88, 0.30, title, size=15.3, color=C["navy"], bold=True, align="right", margin=0)
        c.text(x+0.18, 1.91, 3.15, 0.28, sub, size=10.7, color=C["muted"], align="right", margin=0)
    c.rect(0.73, 2.62, 11.90, 4.08, C["white"], radius=0.14, line=C["line"], line_width=0.7)
    c.text(8.90, 2.77, 3.60, 0.32, "منابع و مطالعه تکمیلی", size=13.2, color=C["teal"], bold=True, align="right", margin=0)
    refs = [
        "قانون نظام صنفی کشور، فصل هفتم، مواد ۵۳ تا ۵۶؛ متن PDF پیوست (اصلاحات تا ۱۴۰۳/۰۵/۰۲).",
        "پایگاه اختبار، متن قانون نظام صنفی کشور: ekhtebar.ir/قانون-نظام-صنفی-کشور",
        "اتاق اصناف ایران، فصل هفتم و مواد ۵۳ تا ۵۶: otaghasnafeiran.ir/gf7/",
        "اتاق اصناف ایران، دستورالعمل نرخ‌گذاری و نظارت بر صدور پروانه کسب: otaghasnafeiran.ir/df12/  ·  otaghasnafeiran.ir/df9/",
    ]
    for i, ref in enumerate(refs):
        y = 3.23 + i*0.78
        c.rect(1.00, y, 11.36, 0.60, C["paper"], radius=0.10, line=C["line"], line_width=0.55)
        c.circle(12.02, y+0.30, 0.15, C["teal"] if i < 2 else C["gold"])
        c.text(11.88, y+0.20, 0.28, 0.20, fa_num(i+1), size=9.2, color=C["white"], bold=True, align="center", margin=0)
        c.text(1.25, y+0.07, 10.34, 0.46, ref, size=10.9, color=C["ink"], align="right", valign="middle", margin=0.01, leading=1.10)


def add_speaker_notes(slide, note_text: str):
    """Place the full read-aloud script in the slide's standard PowerPoint Notes pane."""
    tf = slide.notes_slide.notes_text_frame
    tf.text = note_text
    tf.word_wrap = True
    for paragraph in tf.paragraphs:
        paragraph.alignment = PP_ALIGN.RIGHT
        paragraph.space_before = Pt(0)
        paragraph.space_after = Pt(5)
        paragraph.line_spacing = 1.18
        ppr = paragraph._p.get_or_add_pPr()
        ppr.set("rtl", "1")
        for run in paragraph.runs:
            run.font.name = PPT_FONT
            run.font.size = Pt(16)
            run.font.color.rgb = ppt_rgb(C["ink"])
            rpr = run._r.get_or_add_rPr()
            rpr.set("lang", "fa-IR")
            rpr.set("rtl", "1")
            from pptx.oxml.xmlchemy import OxmlElement
            for tag in ("a:latin", "a:ea", "a:cs"):
                node = rpr.find(qn(tag))
                if node is None:
                    node = OxmlElement(tag)
                    rpr.append(node)
                node.set("typeface", PPT_FONT)


def create_deck():
    prs = Presentation()
    prs.slide_width = Inches(W)
    prs.slide_height = Inches(H)
    # Remove template layouts, create blank slides only.
    blank = prs.slide_layouts[6]

    font_regular = Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf")
    font_bold = Path("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf")
    if not font_regular.exists() or not font_bold.exists():
        raise FileNotFoundError("DejaVu Sans fonts are required to render Persian text in the PDF.")
    pdfmetrics.registerFont(TTFont(PDF_REGULAR, str(font_regular)))
    pdfmetrics.registerFont(TTFont(PDF_BOLD, str(font_bold)))

    pdf = pdfcanvas.Canvas(str(PDF_PATH), pagesize=(W*SCALE, H*SCALE), pageCompression=1)
    pdf.setTitle("فصل هفتم قانون نظام صنفی کشور — هیأت عالی نظارت")
    pdf.setAuthor("Arena.ai")
    pdf.setSubject("ارائه آموزشی درباره مواد ۵۳ تا ۵۶ قانون نظام صنفی کشور")

    draw_functions = [draw_cover, draw_slide_2, draw_slide_3, draw_slide_4, draw_slide_5, draw_slide_6, draw_slide_7, draw_slide_8, draw_slide_9, draw_slide_10, draw_slide_11]
    for index, draw in enumerate(draw_functions):
        slide = prs.slides.add_slide(blank)
        dual = DualCanvas(PptxRenderer(slide), PdfRenderer(pdf))
        draw(dual)
        add_speaker_notes(slide, SLIDES[index]["script"])
        pdf.showPage()

    prs.core_properties.title = "فصل هفتم قانون نظام صنفی کشور — هیأت عالی نظارت"
    prs.core_properties.subject = "ارائه آموزشی ۱۱ اسلایدی بر پایه مواد ۵۳ تا ۵۶"
    prs.core_properties.author = ""
    prs.save(PPTX_PATH)
    pdf.save()
    print(f"Created: {PPTX_PATH} ({PPTX_PATH.stat().st_size:,} bytes)")
    print(f"Created: {PDF_PATH} ({PDF_PATH.stat().st_size:,} bytes)")


if __name__ == "__main__":
    create_deck()
