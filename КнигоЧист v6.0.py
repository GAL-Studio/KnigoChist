import base64
import html
import json
import os
import re
import shutil
import struct
import sys
import tempfile
import threading
import time
import tkinter as tk
import webbrowser
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime
from io import BytesIO
from tkinter import filedialog, messagebox, scrolledtext, ttk
from urllib.parse import urlparse

try:
    import pymupdf as fitz
except ImportError:
    import fitz

from docx import Document
from docx.enum.text import WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt

# Необязательные библиотеки для автономного чтения всех форматов (без Calibre и LibreOffice)
try:
    from bs4 import BeautifulSoup
except ImportError:
    BeautifulSoup = None

try:
    import ebooklib
    from ebooklib import epub
except ImportError:
    ebooklib = None
    epub = None

try:
    import mobi
except ImportError:
    mobi = None

try:
    from striprtf.striprtf import rtf_to_text
except ImportError:
    rtf_to_text = None

try:
    from odf.opendocument import load as load_odt
    from odf import text as odf_text, teletype as odf_teletype
except ImportError:
    load_odt = None

try:
    from charset_normalizer import from_bytes as detect_encoding_bytes
except ImportError:
    detect_encoding_bytes = None


# ==================== БЛОК 1: КОНСТАНТЫ И РЕГУЛЯРНЫЕ ВЫРАЖЕНИЯ ====================

APP_VERSION = "v6.0"
APP_DIR = os.path.dirname(sys.executable) if getattr(sys, 'frozen', False) else os.path.dirname(os.path.abspath(__file__))
RULES_FILE = os.path.join(APP_DIR, "knigochist_rules.json")

# Таблица лечения латинских букв-двойников внутри русских слов
LAT_TO_CYR = str.maketrans({
    'A': 'А', 'a': 'а',
    'B': 'В',
    'C': 'С', 'c': 'с',
    'E': 'Е', 'e': 'е',
    'H': 'Н',
    'K': 'К', 'k': 'к',
    'M': 'М',
    'O': 'О', 'o': 'о',
    'P': 'Р', 'p': 'р',
    'T': 'Т',
    'X': 'Х', 'x': 'х',
    'y': 'у',
})

# Поддержка современной и дореволюционной кириллицы (І, Ѣ, Ѳ, Ѵ)
CYR_CHARS = r'А-Яа-яЁёІіѢѣѲѳѴѵ'
CYR_UPPER = r'А-ЯЁІѢѲѴ'
CYR_LOWER = r'а-яёіѣѳѵ'

MIXED_WORD_RE = re.compile(rf'\b[{CYR_CHARS}A-Za-z]+\b')

# Распознавание заголовков глав
CHAPTER_RE = re.compile(
    r'^(?:глава|часть|раздел|том|пролог|эпилог|введение|вступленіе|заключение|предисловие|послесловие|оглавление|оглавленіе|содержание)\b'
    r'|^книга\s+(?:\d+|[IVXLCDM]+|первая|вторая|третья|четв[её]ртая|пятая|шестая|седьмая|восьмая|девятая|десятая|\d+-я)\b'
    r'|^(?:chapter|part|book|prologue|epilogue|introduction)\b'
    r'|^(?:[IVXLCDM]+|\d+)\.\s+[' + CYR_UPPER + r'A-Z][^.!?]+$'
    r'|^\(\d+\)\s+[' + CYR_UPPER + r'A-Z][^.!?]+$',
    re.IGNORECASE
)

# Пиратские штампы (фразу "Конец ознакомительного фрагмента." намеренно НЕ трогаем)
PIRATE_STAMP_RE = re.compile(
    r'(?:все книги автора|эта же книга в других форматах|приятного чтения!|скачано с сайта|спасибо, что скачали|'
    r'бесплатная электронная библиотека|приобрести его можно на сайте|скачать другие книги автора)',
    re.IGNORECASE
)

DEFAULT_SPAM_DOMAINS = []

GLUED_URL_RE = re.compile(r'(?<!://)(?<!\s)(?=https?://|www\.)', re.IGNORECASE)
URL_RE = re.compile(r'(?:https?://|www\.)[^\s<>"\'\)\]]+', re.IGNORECASE)
XML_INVALID_RE = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]')

SUPPORTED_EXTS = (
    '.docx', '.pdf', '.fb2', '.epub', '.mobi', '.azw3',
    '.doc', '.rtf', '.odt', '.txt', '.html', '.htm'
)

ABBR_RE = re.compile(
    r'(?:\b(?:т\.е|т\.д|т\.п|т\.к|см|стр|рис|табл|гл|разд|изд|пер|ред|сост|др|пр|г|гг|в|вв|с|им|ул|д|кв|тел|акад|проф|доц)|(?:\b[' + CYR_UPPER + r'A-Z]))\.$',
    re.IGNORECASE
)

# Шаблоны для очистки метаданных и библиотечных шапок
META_LIB_CODES_RE = re.compile(
    r'^(?:УДК|ББК|ISBN|ISSN|DOI|ГРНТИ)\b|^[А-ЯЁ]\s*\d{2,3}(?:\s|$)',
    re.IGNORECASE
)
META_COPYRIGHT_RE = re.compile(
    r'(?:©|\(c\)|\(с\)|все права защищены|предупреждение об авторских правах|перевод с\s+(?:английского|немецкого|французского|испанского|итальянского|древне|санскрита))',
    re.IGNORECASE
)
META_TYPO_RE = re.compile(
    r'(?:типографи[яи]|типографі[яи]|подписано в печать|формат\s+\d{2,3}[xх×]\d{2,3}|тираж\s+\d+|заказ\s*№|'
    r'издательск[а-яё]+\s+решени[яй]|издательство\s+[«"„]|отпечатано\s+в|усл\.\s*печ\.\s*л\.|бумага\s+офсетная)',
    re.IGNORECASE
)
META_WEBMENU_RE = re.compile(
    r'^(?:поиск по сайту|информация для посетителей сайта|список трудов|главная\s*/\s*библиотека)$',
    re.IGNORECASE
)
AI_WEB_GARBAGE_RE = re.compile(
    r'^(?:'
    r'задайте вопрос|спросите о ч[её]м угодно|показать ещ[её]|скопировать код|'
    r'используйте код с осторожностью|показать ход рассуждений|'
    r'все|картинки|видео|покупки|короткие видео|новости|карты|веб-верс|веб-версия|финансы|авиабилеты|'
    r'\d+\s+(?:of|из)\s+\d+|'
    r'\d{1,2}\.\d{1,2}\.\d{4},?\s+\d{1,2}:\d{2}'
    r')$',
    re.IGNORECASE | re.MULTILINE
)
AI_WEB_INLINE_RE = re.compile(
    r'(?:'
    r'Задайте вопрос\s+\d+\s+(?:of|из)\s+\d+(?:\s+\d{1,2}\.\d{1,2}\.\d{4},?\s+\d{1,2}:\d{2})?'
    r'|Все\s+Картинки\s+Видео(?:\s+Покупки)?(?:\s+Короткие видео)?(?:\s+Новости)?(?:\s+Карты)?(?:\s+Веб-верс(?:ия)?)?(?:\s+Финансы)?(?:\s+Авиабилеты)?'
    r')',
    re.IGNORECASE
)

HELP_TEXT = (
    f"ЧТО ДЕЛАЕТ «КНИГОЧИСТ {APP_VERSION}» И КАК ПОЛЬЗОВАТЬСЯ ПРОГРАММОЙ:\n\n"
    "1. Полностью автономный движок (без Calibre и LibreOffice):\n\n"
    "• Программа напрямую читает .fb2, .fb2.zip, .epub, .mobi, .azw3, .docx, .doc, .rtf, .odt, .txt, .html и текстовые .pdf без установки сторонних офисных пакетов и конвертеров.\n"
    "• В главном окне вы сами отмечаете галочками, какие форматы брать в работу. По умолчанию включены все надёжные книжные и текстовые форматы, а .pdf выключен (его можно включить при необходимости — сканы при этом автоматически пропускаются).\n\n"
    "• На выходе вы сами выбираете удобный формат сохранения:\n"
    "   — .epub (рекомендуется): мировой стандарт для всех современных читалок и озвучки (TTS), формирует системное интерактивное оглавление.\n"
    "   — .fb2: классический формат с вложенными секциями и оглавлением для любых русскоязычных ридеров.\n"
    "   — .docx: привычный документ Word для ручной правки.\n\n"
    "2. Удобный выбор книг в Проводнике:\n\n"
    "• При нажатии «Обзор...» в пункте 1 открывается окно с фильтром по выбранным вами форматам:\n"
    "   — Выберите ОДИН любой файл — программа автоматически возьмёт ВСЮ папку целиком (учитывая отмеченные галочками форматы).\n"
    "   — Выделите несколько книг (через Ctrl/Shift или Ctrl+A) — программа обработает только выбранные файлы.\n\n"
    "3. Двухэтапная система борьбы со спамом и ссылками:\n\n"
    "• ЭТАП 1 («1. Разведка ссылок»): быстро сканирует книги БЕЗ изменения файлов, считает частоту всех сайтов и открывает «Мастер фильтров».\n\n"
    "• В «Мастере фильтров» («⚙ База фильтров») вы распределяете домены по 3 спискам:\n"
    "   🗑 Удалять предложение целиком — для рекламных приписок пиратских библиотек.\n"
    "   ✂ Удалять только саму ссылку — когда текст вокруг полезный.\n"
    "   ✅ Белый список — полезные ресурсы (Википедия, архивы), которые нужно оставить.\n\n"
    "• ЭТАП 2 («2. ОЧИСТИТЬ И ПОДГОТОВИТЬ КНИГИ»): чистит книги по вашей базе. Для редких неизвестных ссылок ставит паузу и даёт выбрать действие на лету.\n\n"
    "4. Интеллектуальная чистка текста, имён и наглядный отчёт:\n\n"
    "• Умные имена: формирует «Автор - Название (Год)», убирает дублирование автора, вырезает копирайты © и игнорирует транслит/кракозябры для русских книг.\n"
    "• Наглядный реестр переименований: результаты выводятся «лесенкой» со сдвигом строк, чтобы записи не сливались, а сомнительные имена помечаются жёлтым значком ⚠️ с подсказкой при наведении курсора.\n\n"
    "• Глубокая чистка под озвучку (TTS): лечит английские буквы-двойники внутри русских слов, склеивает разреженный текст и переносы, убирает колонтитулы, номера страниц и апострофы-ударения (б'ольшую -> большую).\n\n"
    "• Отчёты: после прогона создаются цветной HTML-отчёт и реестр переименований «Было -> Стало»."
)


def normalize_domain(url: str) -> str:
    u = url.strip().rstrip('.,;:!?)]}»"\'')
    if not u.lower().startswith(('http://', 'https://')):
        u = 'http://' + u
    try:
        netloc = urlparse(u).netloc.lower()
        if netloc.startswith('www.'):
            netloc = netloc[4:]
        return netloc
    except Exception:
        return url.lower()


# ==================== БЛОК 2: ПОДСКАЗКИ И АВТОНОМНЫЕ ПАРСЕРЫ ФОРМАТОВ ====================

class ToolTip:
    """Всплывающая подсказка при наведении курсора на виджет."""
    def __init__(self, widget, text: str, delay: int = 400):
        self.widget = widget
        self.text = text
        self.delay = delay
        self.tip_window = None
        self.after_id = None
        self.widget.bind("<Enter>", self._schedule, add="+")
        self.widget.bind("<Leave>", self._hide, add="+")
        self.widget.bind("<ButtonPress>", self._hide, add="+")

    def _schedule(self, _event=None):
        self._cancel()
        self.after_id = self.widget.after(self.delay, self._show)

    def _cancel(self):
        if self.after_id:
            self.widget.after_cancel(self.after_id)
            self.after_id = None

    def _show(self):
        if self.tip_window or not self.text:
            return
        x = self.widget.winfo_rootx() + 16
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 6
        self.tip_window = tw = tk.Toplevel(self.widget)
        tw.wm_overrideredirect(True)
        tw.wm_geometry(f"+{x}+{y}")
        tw.attributes("-topmost", True)
        label = tk.Label(
            tw, text=self.text, justify="left",
            background="#fffde7", foreground="#212121",
            relief="solid", borderwidth=1,
            font=("Segoe UI", 8), padx=8, pady=5, wraplength=380
        )
        label.pack()

    def _hide(self, _event=None):
        self._cancel()
        if self.tip_window:
            self.tip_window.destroy()
            self.tip_window = None


def decode_bytes_smart(raw_bytes: bytes) -> str:
    """Безошибочно декодирует байты (UTF-8, Windows-1251, KOI8-R и др.) в строку."""
    if not raw_bytes:
        return ""
    if detect_encoding_bytes is not None:
        best = detect_encoding_bytes(raw_bytes).best()
        if best is not None:
            return str(best)
    for enc in ("utf-8-sig", "utf-8", "cp1251", "koi8-r", "cp866", "latin-1"):
        try:
            return raw_bytes.decode(enc)
        except Exception:
            continue
    return raw_bytes.decode("utf-8", errors="ignore")


IMG_MARKER_RE = re.compile(r'^\[\[KC_(COVER|IMG):([A-Za-z0-9_.-]+)\]\]$')


def get_image_dimensions(img_bytes: bytes) -> tuple:
    """Определяет (ширина, высота) для PNG, JPEG и GIF без сторонних библиотек."""
    if len(img_bytes) < 24:
        return 0, 0
    if img_bytes.startswith(b'\x89PNG\r\n\x1a\n'):
        w, h = struct.unpack('>LL', img_bytes[16:24])
        return int(w), int(h)
    if img_bytes[:6] in (b'GIF87a', b'GIF89a'):
        w, h = struct.unpack('<HH', img_bytes[6:10])
        return int(w), int(h)
    if img_bytes.startswith(b'\xff\xd8'):
        idx = 2
        while idx < len(img_bytes) - 9:
            if img_bytes[idx] != 0xFF:
                break
            marker = img_bytes[idx + 1]
            if marker in (0xC0, 0xC1, 0xC2, 0xC3):
                h, w = struct.unpack('>HH', img_bytes[idx + 5:idx + 9])
                return int(w), int(h)
            seg_len = struct.unpack('>H', img_bytes[idx + 2:idx + 4])[0]
            idx += 2 + seg_len
    return 200, 200


def register_book_image(images_store: dict, raw_bytes: bytes, ext: str, is_cover: bool = False) -> str:
    """Фильтрует мелкие буквицы (<80x80) и сохраняет картинку в хранилище книги."""
    if not raw_bytes or len(raw_bytes) < 400:
        return ""
    w, h = get_image_dimensions(raw_bytes)
    if w < 80 or h < 80:
        return ""
    ext_clean = ext.lower().lstrip('.')
    if ext_clean == 'jpeg':
        ext_clean = 'jpg'
    if ext_clean not in ('jpg', 'png', 'gif'):
        ext_clean = 'png'
    img_id = f"img_{len(images_store) + 1:04d}"
    images_store[img_id] = {
        "bytes": raw_bytes,
        "ext": ext_clean,
        "is_cover": is_cover,
        "w": w,
        "h": h,
    }
    tag = "COVER" if is_cover else "IMG"
    return f"[[KC_{tag}:{img_id}]]"


def _add_clean_para(doc: Document, text: str, is_heading: bool = False):
    t = XML_INVALID_RE.sub('', text or "").strip()
    if not t:
        return
    p = doc.add_paragraph(t)
    if is_heading:
        if 'Heading 1' not in [s.name for s in doc.styles]:
            doc.styles.add_style('Heading 1', 1)
        p.style = doc.styles['Heading 1']


def _parse_html_to_doc(html_str: str, doc: Document):
    """Извлекает заголовки и абзацы из HTML/XHTML в объект Document."""
    if BeautifulSoup is None:
        raise RuntimeError("Не установлена библиотека beautifulsoup4 (pip install beautifulsoup4 lxml)")
    soup = BeautifulSoup(html_str, "lxml")
    for bad in soup(["script", "style", "nav", "header", "footer"]):
        bad.decompose()

    if not doc.core_properties.title and soup.title and soup.title.string:
        doc.core_properties.title = soup.title.string.strip()

    tags = soup.find_all(["h1", "h2", "h3", "p", "div", "li", "blockquote"])
    if not tags:
        for line in soup.get_text("\n").splitlines():
            _add_clean_para(doc, line)
        return

    for tag in tags:
        if tag.name == "div" and tag.find(["p", "div", "h1", "h2", "h3", "li"]):
            continue
        txt = tag.get_text(" ", strip=True)
        if txt:
            _add_clean_para(doc, txt, is_heading=tag.name in ("h1", "h2", "h3"))


def fb2_to_docx_fast(fb2_path: str, out_docx: str, images_store: dict):
    """Напрямую парсит .fb2 и .fb2.zip в промежуточный Document + извлекает обложку и иллюстрации."""
    if zipfile.is_zipfile(fb2_path):
        with zipfile.ZipFile(fb2_path, 'r') as zf:
            fb2_names = [n for n in zf.namelist() if n.lower().endswith('.fb2')]
            target_name = fb2_names[0] if fb2_names else zf.namelist()[0]
            raw_bytes = zf.read(target_name)
    else:
        with open(fb2_path, 'rb') as f:
            raw_bytes = f.read()

    xml_str = XML_INVALID_RE.sub('', decode_bytes_smart(raw_bytes))
    xml_str_clean = re.sub(r'\sxmlns(?::[^=]+)?="[^"]*"', '', xml_str)
    xml_str_clean = re.sub(r'(</?)[A-Za-z0-9_-]+:', r'\1', xml_str_clean)
    xml_str_clean = re.sub(r'(\s)[A-Za-z0-9_-]+:([A-Za-z0-9_-]+=)', r'\1\2', xml_str_clean)
    root = ET.fromstring(xml_str_clean)

    binaries = {}
    for b_el in root.findall('.//binary'):
        b_id = b_el.get('id', '').lstrip('#')
        ctype = b_el.get('content-type', 'image/jpeg')
        ext = 'png' if 'png' in ctype else ('gif' if 'gif' in ctype else 'jpg')
        if b_id and b_el.text:
            try:
                binaries[b_id] = (base64.b64decode(b_el.text.strip()), ext)
            except Exception:
                pass

    doc = Document()
    cover_id = ""
    title_info = root.find('.//description/title-info')
    if title_info is not None:
        book_title_el = title_info.find('book-title')
        if book_title_el is not None and book_title_el.text:
            doc.core_properties.title = book_title_el.text.strip()
        authors = []
        for a_el in title_info.findall('author'):
            fn = (a_el.findtext('first-name') or '').strip()
            ln = (a_el.findtext('last-name') or '').strip()
            full_a = f"{fn} {ln}".strip()
            if full_a:
                authors.append(full_a)
        if authors:
            doc.core_properties.author = ", ".join(authors)
        cov_img = title_info.find('.//coverpage/image')
        if cov_img is not None:
            for k, v in cov_img.attrib.items():
                if k.endswith('href'):
                    cover_id = v.lstrip('#')
                    break

    if cover_id and cover_id in binaries:
        c_bytes, c_ext = binaries[cover_id]
        marker = register_book_image(images_store, c_bytes, c_ext, is_cover=True)
        if marker:
            _add_clean_para(doc, marker)

    for body in root.findall('.//body'):
        if body.get('name') == 'notes':
            continue
        for elem in body.iter():
            tag_low = elem.tag.lower()
            if tag_low == 'image':
                href = ""
                for k, v in elem.attrib.items():
                    if k.endswith('href'):
                        href = v.lstrip('#')
                        break
                if href and href != cover_id and href in binaries:
                    i_bytes, i_ext = binaries[href]
                    marker = register_book_image(images_store, i_bytes, i_ext, is_cover=False)
                    if marker:
                        _add_clean_para(doc, marker)
            elif tag_low == 'title':
                title_parts = ["".join(p.itertext()).strip() for p in elem.findall('.//p')]
                full_t = " ".join([x for x in title_parts if x]) or "".join(elem.itertext()).strip()
                _add_clean_para(doc, full_t, is_heading=True)
            elif tag_low in ('p', 'v', 'subtitle'):
                txt = "".join(elem.itertext()).strip()
                if txt:
                    _add_clean_para(doc, txt, is_heading=(tag_low == 'subtitle'))

    cleaned_paras = []
    prev_heading = ""
    for p in doc.paragraphs:
        t = p.text.strip()
        if p.style.name == 'Heading 1':
            prev_heading = t
            cleaned_paras.append((t, True))
        else:
            if prev_heading and t and t in prev_heading and len(prev_heading) - len(t) < 25:
                continue
            prev_heading = ""
            cleaned_paras.append((t, False))

    final_doc = Document()
    final_doc.core_properties.author = doc.core_properties.author
    final_doc.core_properties.title = doc.core_properties.title
    for txt, is_h in cleaned_paras:
        _add_clean_para(final_doc, txt, is_heading=is_h)
    final_doc.save(out_docx)
def _parse_html_with_images_to_doc(html_str: str, doc: Document, img_map: dict, images_store: dict):
    """Извлекает текст и иллюстрации <img>/<image> из HTML/XHTML в Document."""
    if BeautifulSoup is None:
        raise RuntimeError("Не установлена библиотека beautifulsoup4 (pip install beautifulsoup4 lxml)")
    soup = BeautifulSoup(html_str, "lxml")
    for bad in soup(["script", "style", "nav", "header", "footer"]):
        bad.decompose()

    if not doc.core_properties.title and soup.title and soup.title.string:
        doc.core_properties.title = soup.title.string.strip()

    tags = soup.find_all(["h1", "h2", "h3", "p", "div", "li", "blockquote", "img", "image"])
    for tag in tags:
        if tag.name in ("img", "image"):
            src = tag.get("src") or tag.get("xlink:href") or tag.get("href") or ""
            fname = os.path.basename(src.split("?")[0]).lower()
            if fname and fname in img_map:
                raw_b, ext = img_map[fname]
                marker = register_book_image(images_store, raw_b, ext, is_cover=False)
                if marker:
                    _add_clean_para(doc, marker)
            continue
        if tag.name == "div" and tag.find(["p", "div", "h1", "h2", "h3", "li", "img", "image"]):
            continue
        txt = tag.get_text(" ", strip=True)
        if txt:
            _add_clean_para(doc, txt, is_heading=tag.name in ("h1", "h2", "h3"))


def epub_to_docx_fast(epub_path: str, out_docx: str, images_store: dict):
    """Напрямую парсит .epub в промежуточный Document + вытаскивает обложку и иллюстрации."""
    if epub is None or BeautifulSoup is None:
        raise RuntimeError("Для чтения EPUB установите библиотеки: pip install ebooklib beautifulsoup4 lxml")

    book = epub.read_epub(epub_path, options={"ignore_ncx": True})
    doc = Document()

    titles = book.get_metadata('DC', 'title')
    if titles and titles[0]:
        doc.core_properties.title = str(titles[0][0]).strip()
    creators = book.get_metadata('DC', 'creator')
    if creators:
        doc.core_properties.author = ", ".join(str(c[0]).strip() for c in creators if c and c[0])

    img_map = {}
    cover_bytes_ext = None
    for item in book.get_items_of_type(ebooklib.ITEM_IMAGE):
        fname = os.path.basename(item.get_name()).lower()
        ext = os.path.splitext(fname)[1].lstrip('.') or 'jpg'
        img_map[fname] = (item.get_content(), ext)
        if 'cover' in fname and cover_bytes_ext is None:
            cover_bytes_ext = (item.get_content(), ext)

    if cover_bytes_ext:
        marker = register_book_image(images_store, cover_bytes_ext[0], cover_bytes_ext[1], is_cover=True)
        if marker:
            _add_clean_para(doc, marker)

    for item in book.get_items_of_type(ebooklib.ITEM_DOCUMENT):
        html_str = decode_bytes_smart(item.get_content())
        _parse_html_with_images_to_doc(html_str, doc, img_map, images_store)

    doc.save(out_docx)


def mobi_to_docx_fast(mobi_path: str, out_docx: str, images_store: dict):
    """Напрямую распаковывает .mobi и .azw3 в промежуточный Document."""
    if mobi is None:
        raise RuntimeError("Для чтения MOBI/AZW3 установите библиотеку: pip install mobi")

    tempdir, filepath = mobi.extract(mobi_path)
    try:
        low = filepath.lower()
        if low.endswith('.epub'):
            epub_to_docx_fast(filepath, out_docx, images_store)
        else:
            with open(filepath, 'rb') as f:
                raw_html = decode_bytes_smart(f.read())
            doc = Document()
            _parse_html_to_doc(raw_html, doc)
            doc.save(out_docx)
    finally:
        shutil.rmtree(tempdir, ignore_errors=True)


def extract_docx_images(docx_path: str, out_docx: str, images_store: dict):
    """Вытаскивает картинки из исходного .docx, отсеивает мелкие буквицы и ставит якоря на их места."""
    doc = Document(docx_path)
    rels = getattr(doc.part, 'rels', {})
    r_id_to_marker = {}

    for r_id, rel in rels.items():
        if "image" in getattr(rel, "reltype", ""):
            try:
                part = rel.target_part
                ext = os.path.splitext(part.partname)[1].lstrip('.') or 'png'
                is_cov = (len(images_store) == 0)
                marker = register_book_image(images_store, part.blob, ext, is_cover=is_cov)
                if marker:
                    r_id_to_marker[r_id] = marker
            except Exception:
                pass

    for p in doc.paragraphs:
        xml_str = p._p.xml
        if 'blip' in xml_str or 'imagedata' in xml_str:
            found_markers = []
            for m in re.finditer(r'(?:r:embed|r:id)="([^"]+)"', xml_str):
                rid = m.group(1)
                if rid in r_id_to_marker and r_id_to_marker[rid] not in found_markers:
                    found_markers.append(r_id_to_marker[rid])
            if found_markers:
                prefix = "\n".join(found_markers)
                p.text = f"{prefix}\n{p.text}".strip()

    doc.save(out_docx)


def rtf_to_docx_fast(rtf_path: str, out_docx: str):
    """Конвертирует .rtf в промежуточный Document."""
    if rtf_to_text is None:
        raise RuntimeError("Для чтения RTF установите библиотеку: pip install striprtf")
    with open(rtf_path, 'rb') as f:
        raw_rtf = decode_bytes_smart(f.read())
    plain = rtf_to_text(raw_rtf)
    doc = Document()
    for line in plain.splitlines():
        _add_clean_para(doc, line)
    doc.save(out_docx)


def odt_to_docx_fast(odt_path: str, out_docx: str):
    """Конвертирует .odt в промежуточный Document."""
    if load_odt is None:
        raise RuntimeError("Для чтения ODT установите библиотеку: pip install odfpy")
    odt_doc = load_odt(odt_path)
    doc = Document()
    for p in odt_doc.getElementsByType(odf_text.P):
        txt = odf_teletype.extractText(p)
        _add_clean_para(doc, txt)
    doc.save(out_docx)


def txt_to_docx_fast(txt_path: str, out_docx: str):
    """Читает .txt с автоопределением кодировки в промежуточный Document."""
    with open(txt_path, 'rb') as f:
        raw_txt = decode_bytes_smart(f.read())
    doc = Document()
    for line in raw_txt.splitlines():
        _add_clean_para(doc, line)
    doc.save(out_docx)


def html_file_to_docx_fast(html_path: str, out_docx: str):
    """Читает локальный .html / .htm в промежуточный Document."""
    with open(html_path, 'rb') as f:
        raw_html = decode_bytes_smart(f.read())
    doc = Document()
    _parse_html_to_doc(raw_html, doc)
    doc.save(out_docx)


def legacy_doc_to_docx_fast(doc_path: str, out_docx: str):
    """Извлекает текст из старого бинарного .doc (Word 97-2003) без установки Office."""
    with open(doc_path, 'rb') as f:
        data = f.read()

    chunks = re.findall(b'(?:[\x20-\x7e\x0d\x0a\x09]\x00|[\x00-\xff]\x04){12,}', data)
    lines = []
    for ch in chunks:
        try:
            decoded = ch.decode('utf-16le', errors='ignore')
            for ln in re.split(r'[\r\n\x07\x0b\x0c]+', decoded):
                s = ln.strip()
                if len(s) >= 2 and re.search(rf'[{CYR_CHARS}A-Za-z0-9]', s):
                    lines.append(s)
        except Exception:
            continue

    if len(lines) < 5:
        raise RuntimeError("Не удалось извлечь текст из бинарного .doc (пересохраните файл в .docx или .rtf)")

    doc = Document()
    for ln in lines:
        _add_clean_para(doc, ln)
    doc.save(out_docx)

def pdf_to_docx_fast(pdf_path: str, out_docx: str, images_store: dict) -> bool:
    """Проверяет PDF через PyMuPDF (отсеивая сканы и битые шрифты) и извлекает текст + иллюстрации."""
    pdf = fitz.open(pdf_path)
    sample_chunks = []
    collected_len = 0
    for page in pdf:
        t = page.get_text("text").strip()
        if t:
            sample_chunks.append(t)
            collected_len += len(t)
            if collected_len >= 5000:
                break

    sample_text = "\n".join(sample_chunks)
    if len(sample_text.strip()) < 300:
        pdf.close()
        return False

    words = re.findall(r'\b\S+\b', sample_text)
    if words:
        mixed_script_words = [
            w for w in words
            if (re.search(r'[А-Яа-яЁёІіѢѣѲѳ]', w) and re.search(r'[A-Za-z]', w))
            or (re.search(r'[A-Za-z]', w) and re.search(r'\d', w))
            or re.search(r'[Ћњљќђѓѕјæøçþðŋħłß]', w)
        ]
        if len(mixed_script_words) >= 8 or (len(mixed_script_words) / len(words) > 0.04):
            pdf.close()
            return False

    doc = Document()
    if pdf.metadata:
        if pdf.metadata.get("author"):
            doc.core_properties.author = pdf.metadata["author"].strip()
        if pdf.metadata.get("title"):
            doc.core_properties.title = pdf.metadata["title"].strip()

    seen_xrefs = set()
    for page in pdf:
        page_area = max(1.0, page.rect.width * page.rect.height)
        items_on_page = []

        for b in page.get_text("blocks"):
            if b[6] == 0:
                items_on_page.append((b[1], "text", b[4]))

        for img_info in page.get_images(full=True):
            xref = img_info[0]
            if xref in seen_xrefs:
                continue
            rects = page.get_image_rects(xref)
            if not rects:
                continue
            r = rects[0]
            img_area = r.width * r.height
            if (img_area / page_area) > 0.80:
                continue
            try:
                base_img = pdf.extract_image(xref)
                raw_b = base_img.get("image")
                ext = base_img.get("ext", "png")
                is_cov = (len(images_store) == 0 and page.number <= 1)
                marker = register_book_image(images_store, raw_b, ext, is_cover=is_cov)
                if marker:
                    seen_xrefs.add(xref)
                    items_on_page.append((r.y0, "img", marker))
            except Exception:
                pass

        items_on_page.sort(key=lambda x: x[0])

        for _, kind, payload in items_on_page:
            if kind == "img":
                doc.add_paragraph(payload)
                continue

            raw_txt = XML_INVALID_RE.sub('', payload).strip()
            if not raw_txt:
                continue

            raw_txt = re.sub(r'-\n([' + CYR_LOWER + r'a-z])', r'\1', raw_txt)
            lines = [ln.strip() for ln in raw_txt.split('\n') if ln.strip()]

            buf = ""
            for ln in lines:
                if not buf:
                    buf = ln
                    continue
                if re.search(r'[.!?:;»"]$', buf) or (len(buf) < 55 and re.match(r'^[' + CYR_UPPER + r'A-Z0-9«—-]', ln)):
                    doc.add_paragraph(buf)
                    buf = ln
                else:
                    buf += " " + ln
            if buf:
                doc.add_paragraph(buf)

    pdf.close()
    doc.save(out_docx)
    return True


# ==================== БЛОК 3: УМНОЕ ИЗВЛЕЧЕНИЕ МЕТАДАННЫХ И ИМЕНИ ФАЙЛА ====================

SINGLE_RUS_AUTHOR_RE = re.compile(
    r'^(?:'
    r'(?:[' + CYR_UPPER + r']\.?\s*){1,2}[' + CYR_UPPER + r'][' + CYR_LOWER + r']{2,25}'
    r'|[' + CYR_UPPER + r'][' + CYR_LOWER + r']{2,25}\s+(?:[' + CYR_UPPER + r']\.?\s*){1,2}'
    r'|[' + CYR_UPPER + r'][' + CYR_LOWER + r']{2,25}(?:\s+[' + CYR_UPPER + r'][' + CYR_LOWER + r']{2,25}){1,3}'
    r')$'
)

MULTI_RUS_AUTHOR_RE = re.compile(
    r'^(?:'
    r'(?:[' + CYR_UPPER + r']\.?\s*){1,2}[' + CYR_UPPER + r'][' + CYR_LOWER + r']{2,25}'
    r'|[' + CYR_UPPER + r'][' + CYR_LOWER + r']{2,25}\s+(?:[' + CYR_UPPER + r']\.?\s*){1,2}'
    r'|[' + CYR_UPPER + r'][' + CYR_LOWER + r']{2,25}\s+[' + CYR_UPPER + r'][' + CYR_LOWER + r']{2,25}'
    r')(?:\s*,\s*(?:'
    r'(?:[' + CYR_UPPER + r']\.?\s*){1,2}[' + CYR_UPPER + r'][' + CYR_LOWER + r']{2,25}'
    r'|[' + CYR_UPPER + r'][' + CYR_LOWER + r']{2,25}\s+(?:[' + CYR_UPPER + r']\.?\s*){1,2}'
    r'|[' + CYR_UPPER + r'][' + CYR_LOWER + r']{2,25}\s+[' + CYR_UPPER + r'][' + CYR_LOWER + r']{2,25}'
    r'))+$'
)

GLUED_AUTHOR_TITLE_RE = re.compile(
    r'^('
    r'(?:[' + CYR_UPPER + r'][' + CYR_LOWER + r']{2,25}\s+[' + CYR_UPPER + r']\.?\s*[' + CYR_UPPER + r']\.?(?:\s*,\s*[' + CYR_UPPER + r'][' + CYR_LOWER + r']{2,25}\s+[' + CYR_UPPER + r']\.?\s*[' + CYR_UPPER + r']\.?)*)'
    r'|(?:[' + CYR_UPPER + r'][' + CYR_LOWER + r']{2,25}\s+[' + CYR_UPPER + r'][' + CYR_LOWER + r']{2,25}(?:\s*,\s*[' + CYR_UPPER + r'][' + CYR_LOWER + r']{2,25}\s+[' + CYR_UPPER + r'][' + CYR_LOWER + r']{2,25})*)'
    r')\s+([' + CYR_UPPER + r'][«"„' + CYR_CHARS + r'\s\d.,:;!?()\-–—]{4,95})$'
)

BAD_META_WORDS = re.compile(
    r'(глава|часть|содержание|оглавление|оглавленіе|предисловие|введение|вступленіе|пролог|эпилог|книга|'
    r'перевод|издательство|типографи|типографі|isbn|удк|ббк|unknown|неизвестн|библиотека|скачано|'
    r'annotation|аннотация|table of contents|contents|конец ознакомительного|все права защищены|'
    r'предупреждение об авторских правах|поиск по сайту|главная\s*/)',
    re.IGNORECASE
)

FAKE_AUTHOR_WORDS = re.compile(
    r'\b(?:советском|союзе|русском|российском|древнем|первом|втором|третьем|новом|великом|святом|золотом)\b',
    re.IGNORECASE
)

FAKE_TITLE_PHRASES = re.compile(
    r'(?:вы когда-нибудь|когда вы|если вы|эта книга|дорогие читатели|в этой книге)',
    re.IGNORECASE
)

GARBAGE_ENCODING_RE = re.compile(r'[□\ufffd\u0530-\u058F\u10A0-\u10FF]')

SUSPECT_NAME_WORDS_RE = re.compile(
    r'\b(?:титульная страница|титульный лист|картинки|рисунки|иллюстрации|обложка|без названия|неизвестн[а-яё]*|'
    r'оглавление|содержание|вступление|введение|предисловие|послесловие|пролог|эпилог|аннотация|глава\s*\d*|часть\s*\d*)\b',
    re.IGNORECASE
)


PATRONYMIC_RE = re.compile(
    r'\b[' + CYR_UPPER + r'][' + CYR_LOWER + r']{2,20}(?:ович|евич|ич|овна|евна|ична|инична)\b'
)

PATRONYMIC_RE = re.compile(
    r'\b[' + CYR_UPPER + r'][' + CYR_LOWER + r']{2,20}(?:ович|евич|ич|овна|евна|ична|инична)\b'
)

DUMMY_AUTHOR_RE = re.compile(
    r'\b(?:иван\s+(?:иванович\s+)?иванов|п[её]тр\s+(?:петрович\s+)?петров|сидор\s+(?:сидорович\s+)?сидоров|user|admin)\b',
    re.IGNORECASE
)

def evaluate_filename_warning(orig_filename: str, new_filename: str) -> str:
    """Проверяет новое имя на признаки ошибки и возвращает текст подсказки для ⚠️ (или пустую строку)."""
    orig_stem = orig_filename[:-8] if orig_filename.lower().endswith('.fb2.zip') else os.path.splitext(orig_filename)[0]
    new_stem = os.path.splitext(new_filename)[0]
    reasons = []

    if is_broken_encoding(new_stem) or re.search(r'[ÏîÌìÐÑÃÂ]', new_stem):
        reasons.append("обнаружены битые символы/кодировка")

    if SUSPECT_NAME_WORDS_RE.search(new_stem):
        reasons.append("в имя попало техническое/служебное слово")

    author_part, title_part = new_stem.split(' - ', 1) if ' - ' in new_stem else ("", new_stem)
    title_clean = re.sub(r'\(\d{4}\)\s*$', '', title_part).strip()

    if len(title_clean) < 4 or re.match(r'^[' + CYR_LOWER + r'a-z]', title_clean):
        reasons.append("название слишком короткое или оборвано")

    if PATRONYMIC_RE.search(title_clean):
        reasons.append("в название попало ФИО с отчеством")

    if author_part:
        if DUMMY_AUTHOR_RE.search(author_part):
            reasons.append("в авторе указано шаблонное имя из примера")
        if PATRONYMIC_RE.search(author_part) and len(author_part.split()) == 2:
            reasons.append("в авторе указаны только имя и отчество без фамилии")

        # Если название книги совпало с исходником, но автор изменился — значит в метаданных файла был вшит чужой автор
        orig_clean_words = {w.lower() for w in re.findall(rf'[{CYR_CHARS}A-Za-z]{{4,}}', orig_stem.replace('_', ' '))}
        title_words_set = {w.lower() for w in re.findall(rf'[{CYR_CHARS}A-Za-z]{{4,}}', title_clean)}
        author_words_set = {w.lower() for w in re.findall(rf'[{CYR_CHARS}A-Za-z]{{4,}}', author_part)}
        leftover_orig = orig_clean_words - title_words_set
        if leftover_orig and author_words_set and not (leftover_orig & author_words_set):
            reasons.append("автор в метаданных файла не совпадает с исходным именем")

    title_words = [w.lower() for w in re.findall(rf'[{CYR_CHARS}A-Za-z]{{4,}}', title_clean)]
    if len(title_words) != len(set(title_words)):
        reasons.append("в названии повторяется одно и то же слово/фамилия")

    orig_words = {w.lower() for w in re.findall(rf'[{CYR_CHARS}A-Za-z]{{4,}}', orig_stem.replace('_', ' '))}
    new_words = {w.lower() for w in re.findall(rf'[{CYR_CHARS}A-Za-z]{{4,}}', new_stem)}
    if len(orig_words) >= 3 and len(new_words) >= 1 and not (orig_words & new_words):
        reasons.append("сильное расхождение с исходным именем файла")

    if not reasons:
        return ""
    return "Возможна ошибка в названии (" + "; ".join(reasons) + "). Требуется ручная проверка."


def has_cyrillic(text: str) -> bool:
    return bool(re.search(rf'[{CYR_CHARS}]', text or ""))


def is_broken_encoding(text: str) -> bool:
    return bool(GARBAGE_ENCODING_RE.search(text or ""))


def collapse_spaced_text(text: str) -> str:
    """Склеивает разреженные слова вроде 'В и д ь я  А н а н д а' -> 'Видья Ананда'."""
    res = re.sub(rf'(?:(?<=\s)|^)(?:[{CYR_CHARS}]\s+){{3,}}[{CYR_CHARS}](?=\s|$|[.,;:!?])', lambda m: m.group(0).replace(' ', ''), text)
    res = re.sub(rf'([{CYR_LOWER}])([{CYR_UPPER}])', r'\1 \2', res)
    res = re.sub(r'\s+([.,;:!?])', r'\1', res)
    return res


def is_book_russian(doc) -> bool:
    cyr_cnt = 0
    lat_cnt = 0
    for p in doc.paragraphs[:35]:
        t = p.text.strip()
        if not t or t.lower() in ("table of contents", "annotation", "contents"):
            continue
        cyr_cnt += len(re.findall(rf'[{CYR_CHARS}]', t))
        lat_cnt += len(re.findall(r'[A-Za-z]', t))
        if cyr_cnt + lat_cnt > 800:
            break
    if cyr_cnt == 0 and lat_cnt == 0:
        return True
    return cyr_cnt >= lat_cnt


def normalize_initials(author_str: str) -> str:
    s = re.sub(r'\s+', ' ', author_str).strip(' .,:;-—–')
    s = re.sub(r'\b([' + CYR_UPPER + r'])\s+([' + CYR_UPPER + r'])(?=\s|$|,)', r'\1.\2.', s)
    s = re.sub(r'(?<=\s[' + CYR_UPPER + r'])(?=\s|,|$)', '.', s)
    return s


def normalize_caps_title(title_str: str) -> str:
    letters = re.findall(rf'[{CYR_CHARS}A-Za-z]', title_str)
    if len(letters) >= 5 and title_str.isupper():
        words = title_str.split()
        res = []
        for idx, w in enumerate(words):
            if idx == 0 or len(w) > 3:
                res.append(w.capitalize())
            else:
                res.append(w.lower())
        return " ".join(res)
    return title_str


def strip_duplicate_author_and_copyright(author: str, title: str) -> str:
    if not title:
        return ""
    res = re.sub(r'\s+', ' ', title).strip()
    res = re.sub(r'\s*©.*$', '', res).strip()
    if author:
        clean_author = re.sub(r'\s+', ' ', author).strip()
        parts = clean_author.split(' ')
        variants = [clean_author]
        if len(parts) == 2:
            variants.append(f"{parts[1]} {parts[0]}")
        for var in variants:
            pattern = re.compile(rf'^{re.escape(var)}\s*[-–—:.,]?\s*', re.IGNORECASE)
            new_res = pattern.sub('', res).strip()
            if new_res and len(new_res) >= 2:
                res = new_res
                break
    return res


def clean_fallback_filename(fallback_name: str, out_ext: str) -> str:
    base, _ = os.path.splitext(fallback_name)
    if is_broken_encoding(base):
        return f"Книга_без_названия{out_ext}"
    cleaned = re.sub(r'^(?:\d+_|InfoBank_me_|avidreaders\.ru__)', '', base, flags=re.IGNORECASE)
    cleaned = cleaned.replace('_', ' ')
    cleaned = re.sub(r'\s*--\s*', ' - ', cleaned)
    cleaned = re.sub(r'\s+', ' ', cleaned).strip(' -.')
    if not cleaned:
        return f"{base}{out_ext}"
    return f"{cleaned}{out_ext}"


def extract_meta_info(doc) -> dict:
    """Извлекает автора, название и год издания ДО зачистки библиотечной шапки."""
    book_ru = is_book_russian(doc)

    meta_author = collapse_spaced_text(re.sub(r'\s+', ' ', (doc.core_properties.author or "")).strip())
    meta_title = collapse_spaced_text(re.sub(r'\s+', ' ', (doc.core_properties.title or "")).strip())

    if (
        BAD_META_WORDS.search(meta_author)
        or FAKE_AUTHOR_WORDS.search(meta_author)
        or is_broken_encoding(meta_author)
        or 'python' in meta_author.lower()
        or len(meta_author) > 75
        or (book_ru and not has_cyrillic(meta_author))
    ):
        meta_author = ""

    if (
        BAD_META_WORDS.search(meta_title)
        or FAKE_TITLE_PHRASES.search(meta_title)
        or is_broken_encoding(meta_title)
        or re.match(r'^[\d\s\-+.:]+$', meta_title)
        or (book_ru and not has_cyrillic(meta_title))
    ):
        meta_title = ""

    author, title = meta_author, meta_title

    lines = []
    for p in doc.paragraphs[:55]:
        t = collapse_spaced_text(re.sub(r'\s+', ' ', p.text).strip())
        if not t or len(t) > 130:
            continue
        if re.match(r'^[\d\s.,:;•*\/\\|—–-]+$', t):
            continue
        lines.append(t)
        if len(lines) >= 35:
            break

    if not (author and title):
        for line in lines[:30]:
            if BAD_META_WORDS.search(line) or is_broken_encoding(line):
                continue
            if book_ru and not has_cyrillic(line):
                continue

            m_quoted = re.match(
                r'^((?:[' + CYR_UPPER + r']\.?\s*){1,2}[' + CYR_UPPER + r'][' + CYR_LOWER + r']+|'
                r'[' + CYR_UPPER + r'][' + CYR_LOWER + r']+(?:\s+[' + CYR_UPPER + r'][' + CYR_LOWER + r']+){1,2})'
                r'[.,:]?\s+[«"„](.+?)[»"“]$',
                line
            )
            if m_quoted and not FAKE_AUTHOR_WORDS.search(m_quoted.group(1)):
                if not author:
                    author = normalize_initials(m_quoted.group(1))
                if not title:
                    title = m_quoted.group(2).strip()
                break

            clean_cand = re.sub(r'\s+\S+@\S+', '', line).strip(' .,:;-—–')
            words_cand = clean_cand.split()
            is_two_word_patronymic = (len(words_cand) == 2 and bool(PATRONYMIC_RE.search(words_cand[1])))
            if (
                not is_two_word_patronymic
                and (SINGLE_RUS_AUTHOR_RE.match(clean_cand) or MULTI_RUS_AUTHOR_RE.match(clean_cand))
                and not BAD_META_WORDS.search(clean_cand)
                and not FAKE_AUTHOR_WORDS.search(clean_cand)
            ):
                if not author:
                    author = normalize_initials(clean_cand)
                if not title:
                    for cand in lines[:18]:
                        if cand == line or BAD_META_WORDS.search(cand) or FAKE_TITLE_PHRASES.search(cand) or is_broken_encoding(cand):
                            continue
                        if book_ru and not has_cyrillic(cand):
                            continue
                        if META_LIB_CODES_RE.search(cand) or META_COPYRIGHT_RE.search(cand) or META_TYPO_RE.search(cand):
                            continue
                        if SINGLE_RUS_AUTHOR_RE.match(cand) or MULTI_RUS_AUTHOR_RE.match(cand) or PATRONYMIC_RE.search(cand):
                            continue
                        if 3 <= len(cand) <= 65 and not cand.endswith('?'):
                            title = cand.strip('«»"„“ .—–-')
                            break
                break

            m_glued = GLUED_AUTHOR_TITLE_RE.match(line)
            if m_glued and not BAD_META_WORDS.search(m_glued.group(1)) and not FAKE_AUTHOR_WORDS.search(m_glued.group(1)):
                cand_a = normalize_initials(m_glued.group(1))
                cand_t = m_glued.group(2).strip('«»"„“ .—–-')
                if 4 <= len(cand_t) <= 75 and not BAD_META_WORDS.search(cand_t) and not FAKE_TITLE_PHRASES.search(cand_t):
                    if not author:
                        author = cand_a
                    if not title:
                        title = cand_t
                    break

    if not title:
        for cand in lines[:8]:
            if BAD_META_WORDS.search(cand) or FAKE_TITLE_PHRASES.search(cand) or is_broken_encoding(cand):
                continue
            if book_ru and not has_cyrillic(cand):
                continue
            if META_LIB_CODES_RE.search(cand) or META_COPYRIGHT_RE.search(cand) or META_TYPO_RE.search(cand):
                continue
            if 4 <= len(cand) <= 65 and not cand.endswith(('.', '?')):
                title = cand.strip('«»"„“ —–-')
                break

    if title:
        title = strip_duplicate_author_and_copyright(author, title)
        title = normalize_caps_title(title)

    year = ""
    for p in doc.paragraphs[:35]:
        t = p.text.strip()
        if t and len(t) < 140 and not re.search(r'\b\d{1,2}\.\d{1,2}\.\d{4}\b', t):
            m_year = re.search(r'\b(18\d\d|19\d\d|20[0-2]\d)\b', t)
            if m_year:
                year = m_year.group(1)
                break

    return {
        "author": author,
        "title": title,
        "year": year,
        "book_ru": book_ru,
    }


def build_clean_filename(doc, meta: dict, fallback_name: str, out_ext: str) -> str:
    """Формирует итоговое безопасное имя файла 'Автор - Название (Год).ext'."""
    author = meta.get("author", "").strip()
    title = meta.get("title", "").strip()
    year = meta.get("year", "").strip()

    if author:
        doc.core_properties.author = author
    if title:
        doc.core_properties.title = title

    if len(author) > 48 and ',' in author:
        first_author = author.split(',')[0].strip()
        author = f"{first_author} и др."

    has_year_in_title = bool(re.search(r'\(\d{4}\)\s*$', title))
    year_suffix = f" ({year})" if (year and not has_year_in_title) else ""

    if author and title:
        raw_fn = f"{author} - {title}{year_suffix}"
    elif title:
        raw_fn = f"{title}{year_suffix}"
    else:
        return clean_fallback_filename(fallback_name, out_ext)

    raw_fn = re.sub(r'\s+', ' ', raw_fn).strip()
    safe_fn = re.sub(r'[\\/*?:"<>|]', '', raw_fn).strip(' .—–-')
    if len(safe_fn) > 165:
        safe_fn = safe_fn[:165].strip(' .—–-')
    return (safe_fn + out_ext) if safe_fn else clean_fallback_filename(fallback_name, out_ext)


# ==================== БЛОК 4: ГЛУБОКАЯ ОЧИСТКА ТЕКСТА, XML-ССЫЛОК И ШАПОК ====================

def fix_mixed_cyrillic(text: str) -> str:
    """Лечит латинские буквы-двойники внутри слов, сохраняя дореволюционные І, Ѣ, Ѳ, Ѵ."""
    def replace_word(match):
        word = match.group(0)
        if re.search(rf'[{CYR_CHARS}]', word) and re.search(r'[A-Za-z]', word):
            return word.translate(LAT_TO_CYR)
        return word
    return MIXED_WORD_RE.sub(replace_word, text)


def fix_ocr_and_tts_artifacts(text: str) -> str:
    """Убирает грязь сканера внутри слов, разреженные буквы и лишние апострофы-ударения."""
    text = re.sub(rf'([{CYR_CHARS}])[\^~|]+(?=\s|$|[.,;:!?])', r'\1', text)
    text = re.sub(rf'(?<=[{CYR_LOWER}])[\'’](?=[{CYR_LOWER}])', '', text)

    def collapse_spaced_letters(m):
        return m.group(0).replace(' ', '')
    text = re.sub(rf'(?:(?<=\s)|^)(?:[{CYR_CHARS}]\s+){{3,}}[{CYR_CHARS}](?=\s|$|[.,;:!?])', collapse_spaced_letters, text)

    return text


def is_ocr_garbage_line(text: str, is_chapter_candidate: bool = False) -> bool:
    """Распознаёт короткие OCR-кляксы и одиночные номера страниц."""
    s = text.strip()
    if not s:
        return True

    if not is_chapter_candidate and re.match(r'^\d{1,15}[.,:;]?$', s):
        return True

    if re.match(r'^\(\d{1,3}\)$', s):
        return True

    if len(s) <= 9 and not is_chapter_candidate:
        if re.match(r'^[IVXLCDM]{1,6}\.?$', s):
            return False
        word_chunks = re.findall(rf'[{CYR_CHARS}A-Za-z]{{2,}}', s)
        if not word_chunks:
            return True
        symbols = re.findall(r'[^' + CYR_CHARS + r'A-Za-z0-9\s.,!?«»"()-]', s)
        if len(symbols) >= 2:
            return True

    return False


def process_paragraph_hyperlinks(paragraph, doc) -> str:
    """Проверяет XML-гиперссылки в абзаце и удаляет скрытые внешние пиратские ссылки."""
    p_xml = paragraph._p
    hyperlinks = p_xml.findall(qn('w:hyperlink'))
    if not hyperlinks:
        return "kept"

    rels = getattr(doc.part, 'rels', {})
    has_external_url = False

    for hl in hyperlinks:
        r_id = hl.get(qn('r:id'))
        if r_id and r_id in rels:
            rel = rels[r_id]
            target = getattr(rel, 'target_ref', '') or ''
            is_ext = getattr(rel, 'is_external', False)
            if is_ext or target.lower().startswith(('http://', 'https://', 'www.')):
                has_external_url = True

        index = list(p_xml).index(hl)
        for child in list(hl):
            p_xml.insert(index, child)
            index += 1
        p_xml.remove(hl)

    full_txt = paragraph.text.strip()
    if has_external_url and full_txt:
        if len(full_txt) < 160 or PIRATE_STAMP_RE.search(full_txt):
            return "delete_para"

    return "kept"


def paragraph_has_image(paragraph) -> bool:
    xml = paragraph._p.xml
    return ('w:drawing' in xml) or ('v:imagedata' in xml) or ('w:pict' in xml)


def should_strip_header_meta(text: str, para_idx: int, opts: dict) -> bool:
    """Проверяет, нужно ли удалить строку метаданных/шапки в начале книги согласно галочкам."""
    if para_idx > 45:
        return False
    s = text.strip()
    if not s:
        return False

    if opts.get('meta_lib_codes') and META_LIB_CODES_RE.search(s) and len(s) < 140:
        return True
    if opts.get('meta_copyright') and META_COPYRIGHT_RE.search(s) and len(s) < 180:
        return True
    if opts.get('meta_typo') and META_TYPO_RE.search(s) and len(s) < 220:
        return True
    if opts.get('meta_annotation') and re.match(r'^(?:annotation|аннотация)\s*:?$', s, re.IGNORECASE):
        return True
    if opts.get('meta_webmenu') and (META_WEBMENU_RE.match(s) or re.match(r'^Главная\s*/\s*.+/\s*\d{1,2}\.\d{1,2}\.\d{4}$', s)):
        return True

    return False


def clean_toc_entry_title(title: str) -> str:
    """Очищает название главы для оглавления от хвостов сносок {1}, (2), [3]."""
    t = re.sub(r'\s*[\{\[\(]\d{1,3}[\}\]\)]\s*$', '', title).strip()
    t = re.sub(r'\s+', ' ', t)
    return t


# ==================== БЛОК 5: ОБРАБОТКА URL, ОГЛАВЛЕНИЕ И ЭКСПОРТ (.EPUB / .FB2 / .DOCX) ====================

def remove_sentence_with_span(text: str, start_idx: int, end_idx: int) -> str:
    """Аккуратно вырезает предложение от точки до точки вокруг [start_idx:end_idx], не ломая сокращения и URL."""
    protected = list(text)
    for m in URL_RE.finditer(text):
        for i in range(m.start(), m.end()):
            if protected[i] in '.!?':
                protected[i] = '_'
    for m in re.finditer(r'\S+@\S+', text):
        for i in range(m.start(), m.end()):
            if protected[i] == '.':
                protected[i] = '_'

    masked = "".join(protected)

    left = 0
    for i in range(start_idx - 1, -1, -1):
        if masked[i] in '.!?…\n':
            left = i + 1
            break

    right = len(text)
    for i in range(end_idx, len(text)):
        if masked[i] in '.!?…\n':
            right = i + 1
            while right < len(text) and text[right] in '»"”\')}]':
                right += 1
            break

    new_text = text[:left] + " " + text[right:]
    return re.sub(r'[ \t\xa0]+', ' ', new_text).strip()


def polish_after_url_cut(text: str) -> str:
    """Убирает пустые скобки и лишние пробелы перед знаками препинания после вырезания ссылок."""
    text = re.sub(r'\(\s*\)|\[\s*\]|\{\s*\}', '', text)
    text = re.sub(r'\s+([.,;:!?])', r'\1', text)
    text = re.sub(r'[ \t\xa0]+', ' ', text)
    return text.strip()


def apply_url_rules(text: str, opts: dict, book_name: str, chapter: str, page_num: int, kept_urls_out: list) -> str:
    """Обрабатывает все ссылки в тексте по правилам."""
    rules = opts['rules']
    delete_sent_domains = rules.get("delete_sentence", set())
    delete_url_domains = rules.get("delete_url", set())
    whitelist_domains = rules.get("whitelist", set())
    ask_unknown = opts.get('ask_unknown_url')

    while True:
        matches = list(URL_RE.finditer(text))
        if not matches:
            break

        handled_any = False
        for m in matches:
            url = m.group(0)
            domain = normalize_domain(url)

            if domain in delete_sent_domains:
                text = remove_sentence_with_span(text, m.start(), m.end())
                handled_any = True
                break

            if domain in delete_url_domains:
                text = text[:m.start()] + " " + text[m.end():]
                text = re.sub(r'[ \t\xa0]+', ' ', text).strip()
                handled_any = True
                break

            if domain in whitelist_domains:
                if (page_num, chapter, url) not in kept_urls_out:
                    kept_urls_out.append((page_num, chapter, url))
                continue

            if ask_unknown and not opts['stop_event'].is_set():
                action, remember_forever = ask_unknown(book_name, chapter, page_num, url, domain, text)

                if action == "delete_sentence":
                    delete_sent_domains.add(domain)
                    if remember_forever:
                        opts['save_rule_cb']("delete_sentence", domain)
                    text = remove_sentence_with_span(text, m.start(), m.end())
                    handled_any = True
                    break

                elif action == "delete_url":
                    delete_url_domains.add(domain)
                    if remember_forever:
                        opts['save_rule_cb']("delete_url", domain)
                    text = text[:m.start()] + " " + text[m.end():]
                    text = re.sub(r'[ \t\xa0]+', ' ', text).strip()
                    handled_any = True
                    break

                else:
                    whitelist_domains.add(domain)
                    if remember_forever:
                        opts['save_rule_cb']("whitelist", domain)
                    if (page_num, chapter, url) not in kept_urls_out:
                        kept_urls_out.append((page_num, chapter, url))
                    continue

        if not handled_any:
            break

    return polish_after_url_cut(text)



def clean_text_base(text: str, fix_wraps: bool) -> str:
    text = XML_INVALID_RE.sub('', text)
    text = text.replace('\xad', '').replace('\u200b', '').replace('\ufeff', '')
    text = GLUED_URL_RE.sub(' ', text)
    while True:
        new_text = re.sub(
            r'((?:https?://|www\.)[^\s<>"\'\)\]]+(?:[-_/?=&]|\b[0-9a-zA-Z]{2,}))\s+((?:[A-Za-z0-9_-]+[/\-_?=&#.])[A-Za-z0-9._~:/?#\[\]@!$&\'()*+,;=%-]*)',
            r'\1\2',
            text
        )
        if new_text == text:
            break
        text = new_text

    if fix_wraps:
        text = re.sub(r'([' + CYR_CHARS + r'])-\s+([' + CYR_LOWER + r'])', r'\1\2', text)
    text = re.sub(r'[ \t\xa0]+', ' ', text)
    return text.strip()


def scan_docx_links(filepath: str, book_label: str, stats: dict):
    """Этап 1 (Разведка): собирает статистику по всем ссылкам и доменам без изменения файла."""
    doc = Document(filepath)
    seen_domains_in_book = set()

    def collect_from_text(txt: str):
        txt = txt.replace('\xad', '').replace('\u200b', '').replace('\ufeff', '')
        txt = GLUED_URL_RE.sub(' ', txt)
        for m in URL_RE.finditer(txt):
            url = m.group(0)
            dom = normalize_domain(url)
            if not dom:
                continue
            entry = stats.setdefault(dom, {
                "count": 0,
                "books": set(),
                "sample_url": url,
                "context": txt[:260].strip()
            })
            entry["count"] += 1
            if dom not in seen_domains_in_book:
                entry["books"].add(book_label)
                seen_domains_in_book.add(dom)

    for p in doc.paragraphs:
        if p.text.strip():
            collect_from_text(p.text)

    for txbx in doc._element.body.findall('.//' + qn('w:txbxContent')):
        for p_el in txbx.findall(qn('w:p')):
            texts = [t.text for t in p_el.findall('.//' + qn('w:t')) if t.text]
            full_t = "".join(texts).strip()
            if full_t:
                collect_from_text(full_t)


def clear_header_footer_container(hf):
    """Полностью очищает колонтитул: абзацы, таблицы и текстовые рамки внутри него."""
    if not hf:
        return
    for p in (hf.paragraphs or []):
        p.text = ""
    for tbl in (hf.tables or []):
        tbl._element.getparent().remove(tbl._element)
    for txbx in hf._element.findall('.//' + qn('w:txbxContent')):
        parent = txbx.getparent()
        if parent is not None:
            parent.remove(txbx)


def is_caps_heading(text: str, para_idx: int) -> bool:
    """Распознаёт короткие заголовки глав КАПСОМ."""
    if para_idx <= 3:
        return False
    s = text.strip()
    if len(s) < 3 or len(s) > 65 or s.endswith('.'):
        return False
    if BAD_META_WORDS.search(s) or META_LIB_CODES_RE.search(s) or META_COPYRIGHT_RE.search(s) or META_TYPO_RE.search(s):
        return False
    letters = re.findall(rf'[{CYR_CHARS}]', s)
    if len(letters) < 3:
        return False
    return s == s.upper()


def insert_auto_toc(doc, toc_items: list, first_chapter_para):
    """Вставляет собранное 'Содержание' перед первой главой, если в книге ещё нет оглавления."""
    if not toc_items or first_chapter_para is None:
        return

    for p in doc.paragraphs[:45]:
        t_low = p.text.strip().lower()
        if t_low in ("содержание", "оглавление", "оглавленіе", "table of contents", "contents"):
            return

    hdr_p = first_chapter_para.insert_paragraph_before("Содержание")
    if 'Heading 1' not in [s.name for s in doc.styles]:
        doc.styles.add_style('Heading 1', 1)
    hdr_p.style = doc.styles['Heading 1']

    for item in toc_items:
        clean_item = clean_toc_entry_title(item)
        if clean_item:
            first_chapter_para.insert_paragraph_before(f"• {clean_item}")

    spacer_p = first_chapter_para.insert_paragraph_before("")
    spacer_p.add_run().add_break(WD_BREAK.PAGE)


def fix_double_punctuation(text: str) -> str:
    """Исправляет опечатки вроде 'читатели!.' -> 'читатели!', 'что?.' -> 'что?', не трогая многоточия."""
    text = re.sub(r'([!?])\.(?!\.)', r'\1', text)
    text = re.sub(r',{2,}', ',', text)
    return text


def export_doc_to_epub(doc: Document, meta_info: dict, images_store: dict, out_epub_path: str):
    """Сохраняет очищенный Document в валидный EPUB с интерактивным оглавлением, обложкой и картинками."""
    if epub is None:
        raise RuntimeError("Для сохранения в EPUB установите библиотеку: pip install ebooklib")

    book = epub.EpubBook()
    title = meta_info.get("title") or os.path.splitext(os.path.basename(out_epub_path))[0]
    author = meta_info.get("author") or "Неизвестный автор"
    lang = "ru" if meta_info.get("book_ru", True) else "en"

    book.set_identifier(f"knigochist-{abs(hash(title + author))}")
    book.set_title(title)
    book.set_language(lang)
    book.add_author(author)

    added_img_names = {}
    cover_set = False
    for img_id, info in images_store.items():
        fname = f"images/{img_id}.{info['ext']}"
        if info.get("is_cover") and not cover_set:
            book.set_cover(f"cover.{info['ext']}", info["bytes"])
            added_img_names[img_id] = f"cover.{info['ext']}"
            cover_set = True
        else:
            img_item = epub.EpubImage()
            img_item.file_name = fname
            img_item.media_type = f"image/{'jpeg' if info['ext'] == 'jpg' else info['ext']}"
            img_item.content = info["bytes"]
            book.add_item(img_item)
            added_img_names[img_id] = fname

    chapters_data = []
    cur_title = "Начало книги"
    cur_blocks = []

    for p in doc.paragraphs:
        raw_lines = [ln.strip() for ln in p.text.splitlines() if ln.strip()]
        if not raw_lines:
            continue
        is_h = (p.style is not None and p.style.name == 'Heading 1')
        if is_h and len(raw_lines) == 1 and not IMG_MARKER_RE.match(raw_lines[0]):
            if cur_blocks:
                chapters_data.append((cur_title, cur_blocks))
            cur_title = clean_toc_entry_title(raw_lines[0]) or raw_lines[0]
            cur_blocks = []
            continue

        for ln in raw_lines:
            m_img = IMG_MARKER_RE.match(ln)
            if m_img:
                kind, img_id = m_img.group(1), m_img.group(2)
                if kind == "COVER" and cover_set:
                    continue
                if img_id in added_img_names:
                    cur_blocks.append(("img", added_img_names[img_id]))
            else:
                cur_blocks.append(("p", ln))

    if cur_blocks or not chapters_data:
        chapters_data.append((cur_title, cur_blocks))

    epub_chapters = []
    toc_links = []

    for idx, (ch_title, blocks) in enumerate(chapters_data, 1):
        c_file = f"chap_{idx:03d}.xhtml"
        c = epub.EpubHtml(title=ch_title, file_name=c_file, lang=lang)
        body_html = [f"<h1>{html.escape(ch_title)}</h1>"]
        for b_kind, val in blocks:
            if b_kind == "img":
                body_html.append(f'<div style="text-align:center; margin:1em 0;"><img src="{val}" alt="illustration" style="max-width:100%; height:auto;"/></div>')
            else:
                body_html.append(f"<p>{html.escape(val)}</p>")
        c.content = f"<html><head><title>{html.escape(ch_title)}</title></head><body>{''.join(body_html)}</body></html>"
        book.add_item(c)
        epub_chapters.append(c)
        toc_links.append(epub.Link(c_file, ch_title, f"id_{idx}"))

    book.toc = tuple(toc_links)
    book.add_item(epub.EpubNcx())
    book.add_item(epub.EpubNav())
    book.spine = ['nav'] + epub_chapters

    epub.write_epub(out_epub_path, book, {})
def export_doc_to_fb2(doc: Document, meta_info: dict, images_store: dict, out_fb2_path: str):
    """Сохраняет очищенный Document в валидный FB2 с обложкой <coverpage>, иллюстрациями <image> и оглавлением."""
    title = meta_info.get("title") or os.path.splitext(os.path.basename(out_fb2_path))[0]
    author = meta_info.get("author") or ""
    year = meta_info.get("year") or ""
    lang = "ru" if meta_info.get("book_ru", True) else "en"

    if author:
        first_a = author.split(",")[0].strip()
        parts = first_a.split()
        if len(parts) >= 2:
            fn, ln = html.escape(parts[0]), html.escape(" ".join(parts[1:]))
        else:
            fn, ln = "", html.escape(first_a)
        author_xml = f"<author><first-name>{fn}</first-name><last-name>{ln}</last-name></author>"
    else:
        author_xml = "<author><last-name>Неизвестный автор</last-name></author>"

    year_xml = f"<date>{html.escape(year)}</date>" if year else ""

    cover_xml = ""
    binaries_xml = []
    valid_ids = set()
    for img_id, info in images_store.items():
        bin_name = f"{img_id}.{info['ext']}"
        ctype = f"image/{'jpeg' if info['ext'] == 'jpg' else info['ext']}"
        b64_str = base64.b64encode(info["bytes"]).decode("ascii")
        binaries_xml.append(f'<binary id="{bin_name}" content-type="{ctype}">{b64_str}</binary>')
        valid_ids.add(img_id)
        if info.get("is_cover") and not cover_xml:
            cover_xml = f'<coverpage><image l:href="#{bin_name}"/></coverpage>'

    sections = []
    cur_title = ""
    cur_items = []

    for p in doc.paragraphs:
        raw_lines = [ln.strip() for ln in p.text.splitlines() if ln.strip()]
        if not raw_lines:
            continue
        is_h = (p.style is not None and p.style.name == 'Heading 1')
        if is_h and len(raw_lines) == 1 and not IMG_MARKER_RE.match(raw_lines[0]):
            if cur_title or cur_items:
                sections.append((cur_title, cur_items))
            cur_title = clean_toc_entry_title(raw_lines[0]) or raw_lines[0]
            cur_items = []
            continue

        for ln in raw_lines:
            m_img = IMG_MARKER_RE.match(ln)
            if m_img:
                kind, img_id = m_img.group(1), m_img.group(2)
                if kind == "COVER" and cover_xml:
                    continue
                if img_id in valid_ids:
                    ext = images_store[img_id]["ext"]
                    cur_items.append(("img", f"{img_id}.{ext}"))
            else:
                cur_items.append(("p", ln))

    if cur_title or cur_items:
        sections.append((cur_title, cur_items))

    sec_xml_list = []
    for sec_title, items in sections:
        t_block = f"<title><p>{html.escape(sec_title)}</p></title>" if sec_title else ""
        body_blocks = []
        for kind, val in items:
            if kind == "img":
                body_blocks.append(f'<image l:href="#{val}"/>')
            else:
                body_blocks.append(f"<p>{html.escape(val)}</p>")
        if t_block or body_blocks:
            sec_xml_list.append(f"<section>{t_block}{''.join(body_blocks)}</section>")

    fb2_content = (
        '<?xml version="1.0" encoding="utf-8"?>\n'
        '<FictionBook xmlns="http://gribuser.ru" xmlns:l="http://w3.org">\n'
        '<description><title-info>'
        f'{author_xml}'
        f'<book-title>{html.escape(title)}</book-title>'
        f'{cover_xml}'
        f'{year_xml}'
        f'<lang>{lang}</lang>'
        '</title-info></description>\n'
        f'<body>{"".join(sec_xml_list)}</body>\n'
        f'{"".join(binaries_xml)}\n'
        '</FictionBook>'
    )

    with open(out_fb2_path, "w", encoding="utf-8") as f:
        f.write(fb2_content)


def export_doc_to_docx_with_images(doc: Document, images_store: dict, out_docx_path: str):
    """Сохраняет очищенный Document в .docx, восстанавливая картинки из images_store на местах якорей."""
    final_doc = Document()
    final_doc.core_properties.author = doc.core_properties.author
    final_doc.core_properties.title = doc.core_properties.title

    for p in doc.paragraphs:
        raw_lines = [ln.strip() for ln in p.text.splitlines() if ln.strip()]
        if not raw_lines:
            continue
        is_h = (p.style is not None and p.style.name == 'Heading 1')
        for ln in raw_lines:
            m_img = IMG_MARKER_RE.match(ln)
            if m_img:
                img_id = m_img.group(2)
                if img_id in images_store:
                    info = images_store[img_id]
                    try:
                        run = final_doc.add_paragraph().add_run()
                        width_in = min(5.5, max(1.5, info["w"] / 96.0))
                        run.add_picture(BytesIO(info["bytes"]), width=Inches(width_in))
                    except Exception:
                        pass
            else:
                new_p = final_doc.add_paragraph(ln)
                if is_h:
                    if 'Heading 1' not in [s.name for s in final_doc.styles]:
                        final_doc.styles.add_style('Heading 1', 1)
                    new_p.style = final_doc.styles['Heading 1']

    final_doc.save(out_docx_path)


def process_docx(filepath: str, out_dir: str, orig_filename: str, opts: dict, book_label: str, is_pdf: bool = False, images_store: dict = None):
    if images_store is None:
        images_store = {}
    doc = Document(filepath)
    out_ext = opts.get('out_format', '.epub')

    meta_info = extract_meta_info(doc)

    if opts.get('meta_annotation'):
        for tbl in list(doc.tables):
            if len(tbl.rows) <= 2 and len(tbl.columns) == 1:
                cell_txt = tbl.cell(0, 0).text.strip()
                if re.match(r'^(?:annotation|аннотация)\s*:?$', cell_txt, re.IGNORECASE):
                    tbl._element.getparent().remove(tbl._element)

    chapters_found = 0
    kept_urls = []
    toc_entries = []
    first_chapter_para = None

    total_chars = 0
    current_chapter = "Начало книги"
    para_idx = 0
    last_num_chapter_idx = -10
    pending_chapter_header_idx = -1

    paragraphs_list = list(doc.paragraphs)

    for idx_in_list, p in enumerate(paragraphs_list):
        para_idx += 1

        raw_lines = [ln.strip() for ln in p.text.splitlines() if ln.strip()]
        if raw_lines and all(IMG_MARKER_RE.match(ln) for ln in raw_lines):
            continue

        img_prefix_lines = []
        text_body_lines = []
        for ln in raw_lines:
            if IMG_MARKER_RE.match(ln):
                img_prefix_lines.append(ln)
            else:
                text_body_lines.append(ln)

        if img_prefix_lines and not text_body_lines:
            p.text = "\n".join(img_prefix_lines)
            continue

        working_text = " ".join(text_body_lines) if img_prefix_lines else p.text

        hl_status = process_paragraph_hyperlinks(p, doc)
        if hl_status == "delete_para":
            p.text = "\n".join(img_prefix_lines) if img_prefix_lines else ""
            continue

        cleaned = clean_text_base(working_text, opts['fix_wraps'])
        if not cleaned:
            p.text = "\n".join(img_prefix_lines) if img_prefix_lines else ""
            continue
        if re.match(r'^(?:table of contents|contents)$', cleaned, re.IGNORECASE):
            cleaned = "Содержание"

        if PIRATE_STAMP_RE.search(cleaned) and len(cleaned) < 200:
            p.text = "\n".join(img_prefix_lines) if img_prefix_lines else ""
            continue

        if should_strip_header_meta(cleaned, para_idx, opts):
            p.text = "\n".join(img_prefix_lines) if img_prefix_lines else ""
            continue

        cleaned_probe = re.sub(r'[\u200b-\u200f\u202a-\u202e\ufeff]', '', cleaned)
        cleaned = AI_WEB_GARBAGE_RE.sub('', cleaned_probe).strip()
        cleaned = AI_WEB_INLINE_RE.sub(' ', cleaned)
        cleaned = re.sub(r'[ \t\xa0]+', ' ', cleaned).strip()
        if not cleaned:
            p.text = "\n".join(img_prefix_lines) if img_prefix_lines else ""
            continue

        if opts['fix_latin']:
            cleaned = fix_mixed_cyrillic(cleaned)

        cleaned = fix_ocr_and_tts_artifacts(cleaned)
        cleaned = fix_double_punctuation(cleaned)

        is_chapter = (
            opts['mark_chapters']
            and len(cleaned) < 120
            and (bool(CHAPTER_RE.match(cleaned)) or is_caps_heading(cleaned, para_idx))
        )

        if is_ocr_garbage_line(cleaned, is_chapter_candidate=is_chapter):
            p.text = "\n".join(img_prefix_lines) if img_prefix_lines else ""
            continue

        approx_page = max(1, (total_chars // 1800) + 1)
        cleaned = apply_url_rules(cleaned, opts, book_label, current_chapter, approx_page, kept_urls)

        if not cleaned:
            p.text = "\n".join(img_prefix_lines) if img_prefix_lines else ""
            continue

        if is_chapter and re.match(r'^\d+\.', cleaned):
            if (para_idx - last_num_chapter_idx) < 6:
                is_chapter = False
            last_num_chapter_idx = para_idx

        p.text = ("\n".join(img_prefix_lines) + "\n" + cleaned) if img_prefix_lines else cleaned
        total_chars += len(cleaned)

        if (
            pending_chapter_header_idx != -1
            and idx_in_list == pending_chapter_header_idx + 1
            and not is_chapter
            and 2 <= len(cleaned) <= 75
            and not cleaned.endswith('.')
            and toc_entries
        ):
            toc_entries[-1] = f"{toc_entries[-1].rstrip('.')} — {cleaned}"
            pending_chapter_header_idx = -1

        if is_chapter:
            if 'Heading 1' not in [s.name for s in doc.styles]:
                doc.styles.add_style('Heading 1', 1)
            p.style = doc.styles['Heading 1']
            chapters_found += 1
            current_chapter = cleaned[:45] + ("..." if len(cleaned) > 45 else "")
            if first_chapter_para is None and not re.match(r'^(?:содержание|оглавление|оглавленіе)$', cleaned, re.IGNORECASE):
                first_chapter_para = p
            if not re.match(r'^(?:содержание|оглавление|оглавленіе)$', cleaned, re.IGNORECASE):
                toc_entries.append(cleaned)
            if re.match(r'^(?:глава|часть|раздел|книга)\s+(?:\d+|[IVXLCDM]+)\.?\s*$', cleaned, re.IGNORECASE):
                pending_chapter_header_idx = idx_in_list
            else:
                pending_chapter_header_idx = -1

    if is_pdf and total_chars < 400:
        return 0, "", [], "scan_pdf"

    if opts.get('fix_wraps'):
        non_empty = [p for p in doc.paragraphs if p.text.strip()]
        for i in range(len(non_empty) - 1):
            cur_p = non_empty[i]
            nxt_p = non_empty[i + 1]
            c_txt = cur_p.text.strip()
            n_txt = nxt_p.text.strip()
            if (cur_p.style and cur_p.style.name == 'Heading 1') or (nxt_p.style and nxt_p.style.name == 'Heading 1'):
                continue
            if IMG_MARKER_RE.match(c_txt) or IMG_MARKER_RE.match(n_txt):
                continue
            if not re.search(r'[.!?:;»"]$', c_txt) and re.match(r'^[' + CYR_LOWER + r'a-z(,;—–-]', n_txt):
                nxt_p.text = f"{c_txt} {n_txt}"
                cur_p.text = ""

    if opts.get('build_toc') and len(toc_entries) >= 2 and first_chapter_para is not None:
        insert_auto_toc(doc, toc_entries, first_chapter_para)

    for txbx in doc._element.body.findall('.//' + qn('w:txbxContent')):
        for p_el in list(txbx.findall(qn('w:p'))):
            texts = [t.text for t in p_el.findall('.//' + qn('w:t')) if t.text]
            full_t = clean_text_base("".join(texts), opts['fix_wraps'])
            if full_t and URL_RE.search(full_t):
                new_t = apply_url_rules(full_t, opts, book_label, "Врезка/рамка", 1, kept_urls)
                if not new_t.strip():
                    txbx.remove(p_el)
                else:
                    t_nodes = p_el.findall('.//' + qn('w:t'))
                    if t_nodes:
                        t_nodes[0].text = new_t
                        for extra_t in t_nodes[1:]:
                            extra_t.text = ""

    if opts['fix_wraps']:
        for p in list(doc.paragraphs):
            if not p.text.strip() and not paragraph_has_image(p):
                p._element.getparent().remove(p._element)

    for section in doc.sections:
        for header in [section.header, section.first_page_header, section.even_page_header]:
            clear_header_footer_container(header)
        for footer in [section.footer, section.first_page_footer, section.even_page_footer]:
            clear_header_footer_container(footer)

    base_orig = orig_filename[:-8] if orig_filename.lower().endswith('.fb2.zip') else os.path.splitext(orig_filename)[0]
    fallback_name = base_orig + out_ext

    if opts.get('auto_rename', True):
        new_filename = build_clean_filename(doc, meta_info, fallback_name, out_ext)
    else:
        new_filename = fallback_name

    final_outpath = os.path.join(out_dir, new_filename)
    tmp_save = final_outpath + ".tmp"

    if out_ext == ".epub":
        export_doc_to_epub(doc, meta_info, images_store, tmp_save)
    elif out_ext == ".fb2":
        export_doc_to_fb2(doc, meta_info, images_store, tmp_save)
    else:
        export_doc_to_docx_with_images(doc, images_store, tmp_save)

    if os.path.exists(final_outpath):
        old_kb = os.path.getsize(final_outpath) / 1024
        new_kb = os.path.getsize(tmp_save) / 1024
        ask_cb = opts.get('ask_overwrite')
        action = ask_cb(new_filename, old_kb, new_kb) if ask_cb else "replace"

        if action == "skip":
            os.remove(tmp_save)
            return chapters_found, f"{new_filename} [ПРОПУЩЕН — оставлен старый]", kept_urls, "skipped"
        elif action == "copy":
            base, ext = os.path.splitext(new_filename)
            counter = 2
            while os.path.exists(os.path.join(out_dir, f"{base} ({counter}){ext}")):
                counter += 1
            new_filename = f"{base} ({counter}){ext}"
            final_outpath = os.path.join(out_dir, new_filename)

    os.replace(tmp_save, final_outpath)
    return chapters_found, new_filename, kept_urls, "saved"


# ==================== БЛОК 6: ГРАФИЧЕСКИЙ ИНТЕРФЕЙС КНИГОЧИСТ v6.0 ====================

class BookCleanerApp:
    def __init__(self, root):
        self.root = root
        self.root.title(f"КнигоЧист {APP_VERSION} — автономная подготовка книг (EPUB / FB2 / DOCX / TTS)")
        self.root.geometry("790x865")
        self.root.resizable(True, True)

        self.in_dir = tk.StringVar()
        self.out_dir = tk.StringVar()
        self.selected_files = []

        self.opt_out_format = tk.StringVar(value=".epub")

        # Фильтр входных форматов (все включены по умолчанию, кроме .pdf)
        self.fmt_vars = {
            "fb2": tk.BooleanVar(value=True),
            "epub": tk.BooleanVar(value=True),
            "mobi": tk.BooleanVar(value=True),
            "docx": tk.BooleanVar(value=True),
            "doc": tk.BooleanVar(value=True),
            "rtf": tk.BooleanVar(value=True),
            "odt": tk.BooleanVar(value=True),
            "txt": tk.BooleanVar(value=True),
            "html": tk.BooleanVar(value=True),
            "pdf": tk.BooleanVar(value=False),
        }

        self.opt_latin = tk.BooleanVar(value=True)
        self.opt_chapters = tk.BooleanVar(value=True)
        self.opt_build_toc = tk.BooleanVar(value=True)
        self.opt_wraps = tk.BooleanVar(value=True)
        self.opt_rename = tk.BooleanVar(value=True)
        self.opt_strip_meta = tk.BooleanVar(value=True)
        self.opt_meta_lib = tk.BooleanVar(value=True)
        self.opt_meta_copy = tk.BooleanVar(value=True)
        self.opt_meta_typo = tk.BooleanVar(value=True)
        self.opt_meta_annot = tk.BooleanVar(value=False)
        self.opt_meta_web = tk.BooleanVar(value=True)

        self.opt_delete_src = tk.BooleanVar(value=False)

        self.rules = self.load_rules()
        self.last_scan_stats = {}
        self.html_log_entries = []
        self.last_report_path = ""
        self.last_rename_map_path = ""

        self.pause_event = threading.Event()
        self.pause_event.set()
        self.stop_event = threading.Event()
        self.is_running = False

        top_frame = tk.Frame(root, bg="#e8f0fe", pady=8, padx=12)
        top_frame.pack(fill="x")
        tk.Label(
            top_frame,
            text=f"КнигоЧист {APP_VERSION}: полностью автономный движок (без Calibre и LibreOffice).\nЧитает .fb2, .epub, .mobi, .azw3, .docx, .doc, .rtf, .odt, .txt, .html, .pdf -> сохраняет в .epub / .fb2 / .docx.",
            font=("Segoe UI", 9), bg="#e8f0fe", justify="left"
        ).pack(side="left")

        btn_help = tk.Button(
            top_frame, text="? Справка", font=("Segoe UI", 9, "bold"),
            bg="#1a73e8", fg="white", command=self.show_help, cursor="hand2", padx=10
        )
        btn_help.pack(side="right", pady=2)
        ToolTip(btn_help, f"Открыть подробную инструкцию по работе с «КнигоЧист {APP_VERSION}».")

        # Блок 1: Выбор исходных книг
        lbl_src_row = tk.Frame(root)
        lbl_src_row.pack(fill="x", padx=12, pady=(6, 2))
        tk.Label(lbl_src_row, text="1. Папка или выбранные книги для очистки:", font=("Segoe UI", 10, "bold")).pack(side="left")
        self.lbl_found_info = tk.Label(lbl_src_row, text="", font=("Segoe UI", 8, "bold"), fg="#1565c0")
        self.lbl_found_info.pack(side="right")

        f1 = tk.Frame(root)
        f1.pack(fill="x", padx=12)
        entry_in = tk.Entry(f1, textvariable=self.in_dir, font=("Segoe UI", 9))
        entry_in.pack(side="left", fill="x", expand=True, ipady=4)
        ToolTip(entry_in, "Путь к папке с книгами (или отметка о количестве выбранных вручную файлов).")

        btn_b1 = tk.Button(f1, text="Обзор...", command=self.browse_in, width=10)
        btn_b1.pack(side="right", padx=(6, 0))
        ToolTip(btn_b1, "В окне проводника видны книги отмеченных форматов:\n• Выберите 1 любой файл — возьмётся ВСЯ папка целиком.\n• Выделите несколько книг (Ctrl / Shift / Ctrl+A) — возьмутся только они.")

        # Панель выбора форматов книг с галочками (PDF по умолчанию выключен)
        fmt_filter_frame = tk.LabelFrame(root, text="Какие форматы книг брать в обработку:", font=("Segoe UI", 8, "bold"), padx=8, pady=3)
        fmt_filter_frame.pack(fill="x", padx=12, pady=(6, 0))

        fmt_row = tk.Frame(fmt_filter_frame)
        fmt_row.pack(fill="x")

        fmt_items = [
            ("fb2", ".fb2/.zip", "Форматы FictionBook (.fb2 и .fb2.zip)."),
            ("epub", ".epub", "Электронные книги EPUB."),
            ("mobi", ".mobi/.azw3", "Форматы Amazon Kindle (.mobi и .azw3)."),
            ("docx", ".docx", "Современные документы Word (.docx)."),
            ("doc", ".doc", "Старые документы Word 97-2003 (.doc)."),
            ("rtf", ".rtf", "Документы Rich Text Format (.rtf)."),
            ("odt", ".odt", "Документы OpenOffice / LibreOffice (.odt)."),
            ("txt", ".txt", "Обычные текстовые файлы (.txt)."),
            ("html", ".html/.htm", "Веб-страницы и HTML-книги."),
            ("pdf", ".pdf", "Текстовые PDF (по умолчанию выключено, т.к. результат непредсказуем; сканы пропускаются автоматически)."),
        ]

        for key, label_txt, tip_txt in fmt_items:
            fg_col = "#b71c1c" if key == "pdf" else "#212121"
            cb = tk.Checkbutton(
                fmt_row, text=label_txt, variable=self.fmt_vars[key],
                command=self.update_found_info_label,
                font=("Segoe UI", 8, "bold" if key == "pdf" else "normal"),
                fg=fg_col, cursor="hand2"
            )
            cb.pack(side="left", padx=(0, 4))
            ToolTip(cb, tip_txt)

        # Блок 2: Куда сохранить и переключатель формата (.epub / .fb2 / .docx)
        lbl_dst_row = tk.Frame(root)
        lbl_dst_row.pack(fill="x", padx=12, pady=(6, 2))
        tk.Label(lbl_dst_row, text="2. Куда сохранить книги и отчёт:", font=("Segoe UI", 10, "bold")).pack(side="left")

        fmt_box = tk.Frame(lbl_dst_row, bg="#e3f2fd", padx=8, pady=2, relief="groove", borderwidth=1)
        fmt_box.pack(side="right")
        tk.Label(fmt_box, text="Формат:", font=("Segoe UI", 9, "bold"), bg="#e3f2fd", fg="#0d47a1").pack(side="left", padx=(0, 4))

        rb_epub = tk.Radiobutton(fmt_box, text=".epub", variable=self.opt_out_format, value=".epub", font=("Segoe UI", 9, "bold"), bg="#e3f2fd", cursor="hand2")
        rb_epub.pack(side="left", padx=2)
        ToolTip(rb_epub, "Сохранять в EPUB (рекомендуется):\n• Идеально для современных читалок (ReadEra, Moon+ Reader, PocketBook) и озвучки (TTS).\n• Автоматически формирует системное интерактивное оглавление.")

        rb_fb2 = tk.Radiobutton(fmt_box, text=".fb2", variable=self.opt_out_format, value=".fb2", font=("Segoe UI", 9, "bold"), bg="#e3f2fd", cursor="hand2")
        rb_fb2.pack(side="left", padx=2)
        ToolTip(rb_fb2, "Сохранять в FB2:\n• Классический формат для любых русскоязычных читалок.\n• Строит вложенные секции <section> и интерактивное оглавление по главам.")

        rb_docx = tk.Radiobutton(fmt_box, text=".docx", variable=self.opt_out_format, value=".docx", font=("Segoe UI", 9), bg="#e3f2fd", cursor="hand2")
        rb_docx.pack(side="left", padx=2)
        ToolTip(rb_docx, "Сохранять в DOCX (Word):\n• Удобно, если вы планируете вручную редактировать текст перед отправкой в читалку.")

        f2 = tk.Frame(root)
        f2.pack(fill="x", padx=12)
        tk.Entry(f2, textvariable=self.out_dir, font=("Segoe UI", 9)).pack(side="left", fill="x", expand=True, ipady=4)
        btn_b2 = tk.Button(f2, text="Обзор...", command=self.browse_out, width=10)
        btn_b2.pack(side="right", padx=(6, 0))
        ToolTip(btn_b2, "Выбрать папку, куда будут сохраняться готовые книги и HTML-отчёты.")

        opts_frame = tk.LabelFrame(root, text="Настройки очистки текста, оглавления и файлов (наведите курсор на пункт для подсказки):", font=("Segoe UI", 9, "bold"), padx=10, pady=6)
        opts_frame.pack(fill="x", padx=12, pady=(6, 4))

        cb_latin = tk.Checkbutton(opts_frame, text="Лечить английские A, B, C, E, H, K, M, O, P, T, X, y внутри русских слов (OCR)", variable=self.opt_latin, font=("Segoe UI", 9))
        cb_latin.pack(anchor="w")
        ToolTip(cb_latin, "Исправляет ошибку распознавания сканов, когда внутри русского слова стоят похожие английские буквы (например, 'Слово' с латинской 'C').\nБез этого голосовой движок (TTS) запинается или читает слово по буквам.\nДореволюционные буквы (І, Ѣ, Ѳ, Ѵ) не трогает.")

        cb_chap = tk.Checkbutton(opts_frame, text="Автоматически размечать главы (для навигации и оглавления)", variable=self.opt_chapters, font=("Segoe UI", 9))
        cb_chap.pack(anchor="w")
        ToolTip(cb_chap, "Находит заголовки глав (Глава 1, Часть II, Пролог, Эпилог, заголовки КАПСОМ) и помечает их как структурные разделы.\nНа основе этой разметки строится интерактивное оглавление в EPUB и FB2.")

        cb_toc = tk.Checkbutton(opts_frame, text="Собрать текстовое «Содержание» в начале книги (если его нет)", variable=self.opt_build_toc, font=("Segoe UI", 9))
        cb_toc.pack(anchor="w")
        ToolTip(cb_toc, "Если в начале книги нет страницы с оглавлением, программа соберёт список найденных глав и вставит страницу «Содержание» перед первой главой.\nВ EPUB и FB2 системное меню оглавления строится всегда, даже если эта галочка снята.")

        cb_wraps = tk.Checkbutton(opts_frame, text="Склеивать разорванные переносы, OCR-разрядку и удалять пустые строки", variable=self.opt_wraps, font=("Segoe UI", 9))
        cb_wraps.pack(anchor="w")
        ToolTip(cb_wraps, "Склеивает слова, разорванные переносом строки, собирает разреженные слова вроде 'а с т р а л ьное' -> 'астральное', убирает апострофы-ударения (б'ольшую -> большую) и вычищает пустые абзацы.")

        cb_rename = tk.Checkbutton(opts_frame, text="Умное переименование «Автор - Название (Год)» (без дублей и транслита)", variable=self.opt_rename, font=("Segoe UI", 9))
        cb_rename.pack(anchor="w")
        ToolTip(cb_rename, "Находит автора, название и год издания из метаданных или первых страниц текста и красиво переименовывает файл.\nУбирает дублирование автора в названии, копирайты © и игнорирует мусорный транслит.")

        cb_meta_main = tk.Checkbutton(
            opts_frame,
            text="Вычистить метаданные и библиотечную шапку в начале книги (выбор пунктов ниже):",
            variable=self.opt_strip_meta,
            command=self.on_toggle_strip_meta,
            font=("Segoe UI", 9, "bold"),
            fg="#0d47a1"
        )
        cb_meta_main.pack(anchor="w", pady=(3, 0))
        ToolTip(cb_meta_main, "Включает очистку технических выходных данных в первых 45 абзацах книги, чтобы озвучка (TTS) сразу начиналась с названия и текста, а не с библиотечных кодов.")

        self.meta_subframe = tk.Frame(opts_frame, padx=22)
        self.meta_subframe.pack(fill="x")

        r1 = tk.Frame(self.meta_subframe)
        r1.pack(fill="x")
        self.cb_meta_lib = tk.Checkbutton(r1, text="Коды УДК, ББК, ISBN, авт. знак", variable=self.opt_meta_lib, font=("Segoe UI", 8))
        self.cb_meta_lib.pack(side="left", padx=(0, 10))
        ToolTip(self.cb_meta_lib, "Удаляет библиотечные классификаторы (УДК, ББК, ISBN, ISSN, DOI, ГРНТИ и авторские знаки) в начале книги.")

        self.cb_meta_copy = tk.Checkbutton(r1, text="Знаки копирайта © и права", variable=self.opt_meta_copy, font=("Segoe UI", 8))
        self.cb_meta_copy.pack(side="left", padx=(0, 10))
        ToolTip(self.cb_meta_copy, "Удаляет строки со знаками ©, (c), «Все права защищены» и сведения о переводчике в шапке книги.")

        self.cb_meta_typo = tk.Checkbutton(r1, text="Типография, тираж, формат", variable=self.opt_meta_typo, font=("Segoe UI", 8))
        self.cb_meta_typo.pack(side="left")
        ToolTip(self.cb_meta_typo, "Удаляет типографские реквизиты: «Подписано в печать», «Тираж», «Формат 60x90», «Заказ №», адрес типографии.")

        r2 = tk.Frame(self.meta_subframe)
        r2.pack(fill="x")
        self.cb_meta_annot = tk.Checkbutton(r2, text="Плашки «Annotation / Аннотация»", variable=self.opt_meta_annot, font=("Segoe UI", 8))
        self.cb_meta_annot.pack(side="left", padx=(0, 10))
        ToolTip(self.cb_meta_annot, "Удаляет технические заголовки «Annotation» / «Аннотация» и служебные рамки вокруг них.")

        self.cb_meta_web = tk.Checkbutton(r2, text="Меню сайтов и навигация (Главная / ...)", variable=self.opt_meta_web, font=("Segoe UI", 8))
        self.cb_meta_web.pack(side="left")
        ToolTip(self.cb_meta_web, "Удаляет захваченные при сохранении с веб-страниц элементы меню («Поиск по сайту», «Главная / Библиотека / ...»).")

        cb_del_src = tk.Checkbutton(
            opts_frame,
            text="Удалять исходные файлы после успешной обработки (только на Этапе 2, оставляя сканы)",
            variable=self.opt_delete_src,
            command=self.on_toggle_delete_src,
            fg="#b71c1c",
            font=("Segoe UI", 9, "bold")
        )
        cb_del_src.pack(anchor="w", pady=(4, 0))
        ToolTip(cb_del_src, "ОСТОРОЖНО: После успешного сохранения очищенной книги исходный файл безвозвратно удаляется мимо Корзины.\nНеобработанные файлы (сканы PDF, ошибки) остаются нетронутыми.")

        actions_frame = tk.Frame(root)
        actions_frame.pack(fill="x", padx=12, pady=(4, 6))

        self.btn_scan = tk.Button(
            actions_frame, text="1. Разведка ссылок (собрать базу)",
            font=("Segoe UI", 9, "bold"), bg="#1565c0", fg="white",
            command=lambda: self.start_processing(scan_only=True), cursor="hand2", padx=10, pady=6
        )
        self.btn_scan.pack(side="left", fill="x", expand=True, padx=(0, 4))
        ToolTip(self.btn_scan, "Этап 1: Быстро просканировать книги БЕЗ изменения файлов, посчитать частоту всех ссылок и открыть «Мастер фильтров».")

        self.btn_rules = tk.Button(
            actions_frame, text="⚙ База фильтров",
            font=("Segoe UI", 9, "bold"), bg="#546e7a", fg="white",
            command=self.open_filter_master, cursor="hand2", padx=10, pady=6
        )
        self.btn_rules.pack(side="left", padx=4)
        ToolTip(self.btn_rules, "Открыть двойное окно «Мастер фильтров», чтобы посмотреть статистику ссылок и отредактировать списки удаления / белого списка.")

        self.btn_run = tk.Button(
            actions_frame, text="2. ОЧИСТИТЬ И ПОДГОТОВИТЬ КНИГИ",
            font=("Segoe UI", 10, "bold"), bg="#2e7d32", fg="white",
            command=lambda: self.start_processing(scan_only=False), cursor="hand2", padx=12, pady=6
        )
        self.btn_run.pack(side="left", fill="x", expand=True, padx=(4, 0))
        ToolTip(self.btn_run, "Этап 2: Очистить книги по вашим правилам и сохранить в выбранный формат (.epub / .fb2 / .docx).")

        self.progress = ttk.Progressbar(root, mode="determinate")
        self.progress.pack(fill="x", padx=12)

        self.log_text = scrolledtext.ScrolledText(root, height=10, font=("Consolas", 9), state="disabled", bg="#f4f4f4", wrap="word")
        self.log_text.tag_configure("warn", foreground="#c65102", font=("Consolas", 9, "bold"))
        self.log_text.tag_configure("ok", foreground="#1b5e20")
        self.log_text.tag_configure("err", foreground="#b71c1c", font=("Consolas", 9, "bold"))
        self.log_text.tag_configure("info", foreground="#0d47a1", font=("Consolas", 9, "bold"))
        self.log_text.pack(fill="both", expand=True, padx=12, pady=(6, 6))

        bottom_frame = tk.Frame(root)
        bottom_frame.pack(fill="x", padx=12, pady=(0, 10))

        self.btn_pause = tk.Button(
            bottom_frame, text="⏸ Пауза", font=("Segoe UI", 9, "bold"),
            bg="#ef6c00", fg="white", command=self.toggle_pause, state="disabled", width=15
        )
        self.btn_pause.pack(side="left", padx=(0, 6))
        ToolTip(self.btn_pause, "Приостановить обработку после текущей книги. Повторное нажатие продолжит работу с того же места.")

        self.btn_stop = tk.Button(
            bottom_frame, text="⏹ Стоп", font=("Segoe UI", 9, "bold"),
            bg="#c62828", fg="white", command=self.stop_processing, state="disabled", width=10
        )
        self.btn_stop.pack(side="left")
        ToolTip(self.btn_stop, "Прервать текущий прогон. Уже обработанные книги и лог до момента остановки сохранятся.")

        self.btn_open_folder = tk.Button(
            bottom_frame, text="📁 Папка с книгами", command=self.open_out_folder, font=("Segoe UI", 9)
        )
        self.btn_open_folder.pack(side="right")
        ToolTip(self.btn_open_folder, "Открыть папку с готовыми очищенными книгами в Проводнике.")

        self.btn_open_report = tk.Button(
            bottom_frame, text="📄 Открыть отчёт в файле", command=self.open_html_report,
            font=("Segoe UI", 9, "bold"), bg="#e3f2fd"
        )

        self.btn_open_renames = tk.Button(
            bottom_frame, text="📋 Список переименований", command=self.open_rename_map,
            font=("Segoe UI", 9), bg="#e8f5e9"
        )
        self.btn_open_renames.pack(side="right", padx=(0, 6))
        ToolTip(self.btn_open_renames, "Открыть цветной реестр «Было ===> Стало» со списком всех переименованных книг.")

        self.btn_open_report.pack(side="right", padx=(0, 6))
        ToolTip(self.btn_open_report, "Открыть цветной HTML-отчёт последнего прогона в браузере для удобной ручной доводки спорных книг.")

    def on_toggle_strip_meta(self):
        state = "normal" if self.opt_strip_meta.get() else "disabled"
        for cb in (self.cb_meta_lib, self.cb_meta_copy, self.cb_meta_typo, self.cb_meta_annot, self.cb_meta_web):
            cb.config(state=state)

    def load_rules(self) -> dict:
        default_rules = {
            "delete_sentence": set(DEFAULT_SPAM_DOMAINS),
            "delete_url": set(),
            "whitelist": {"ru.wikipedia.org", "en.wikipedia.org", "wikipedia.org"}
        }
        if os.path.exists(RULES_FILE):
            try:
                with open(RULES_FILE, "r", encoding="utf-8") as f:
                    data = json.load(f)
                return {
                    "delete_sentence": set(data.get("delete_sentence", [])),
                    "delete_url": set(data.get("delete_url", [])),
                    "whitelist": set(data.get("whitelist", [])),
                }
            except Exception:
                pass
        return default_rules

    def save_rules(self):
        try:
            data = {
                "delete_sentence": sorted(self.rules["delete_sentence"]),
                "delete_url": sorted(self.rules["delete_url"]),
                "whitelist": sorted(self.rules["whitelist"]),
            }
            with open(RULES_FILE, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
        except Exception as e:
            self.log(f"[Ошибка сохранения базы правил]: {e}", tag="err")

    def add_rule_from_worker(self, category: str, domain: str):
        for cat in ("delete_sentence", "delete_url", "whitelist"):
            self.rules[cat].discard(domain)
        self.rules[category].add(domain)
        self.save_rules()
    def toggle_pause(self):
        if not self.is_running:
            return
        if self.pause_event.is_set():
            self.pause_event.clear()
            self.btn_pause.config(text="▶ Продолжить", bg="#2e7d32")
            self.log("⏸ ПАУЗА: завершаю текущую книгу и жду нажатия «Продолжить»...", tag="info")
        else:
            self.pause_event.set()
            self.btn_pause.config(text="⏸ Пауза", bg="#ef6c00")
            self.log("▶ Работа продолжена!", tag="info")

    def stop_processing(self):
        if not self.is_running:
            return
        self.stop_event.set()
        self.pause_event.set()
        self.btn_stop.config(state="disabled")
        self.log("⏹ Запрошена остановка процесса... Завершаю текущий файл.", tag="warn")

    def log(self, msg: str, tag: str = None):
        self.html_log_entries.append((tag or "plain", msg))
        self.log_text.config(state="normal")
        if tag:
            self.log_text.insert("end", msg + "\n", tag)
        else:
            self.log_text.insert("end", msg + "\n")
        self.log_text.see("end")
        self.log_text.config(state="disabled")

    def save_html_report(self, dst: str, mode_title: str) -> str:
        os.makedirs(dst, exist_ok=True)
        stamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        report_path = os.path.join(dst, f"_КнигоЧист_Отчёт_{stamp}.html")
        rows = []
        for tag, text in self.html_log_entries:
            safe_txt = html.escape(text)
            rows.append(f'<div class="line {tag}">{safe_txt}</div>')

        lines_block = "\n".join(rows)
        title_esc = html.escape(mode_title)
        html_doc = (
            f"<!DOCTYPE html><html><head><meta charset='utf-8'>"
            f"<title>Отчёт КнигоЧист {APP_VERSION} — {stamp}</title>"
            f"<style>"
            f"body {{ font-family: Consolas, monospace; background: #1e1e1e; color: #e0e0e0; padding: 20px; }}"
            f"h2 {{ font-family: 'Segoe UI', sans-serif; color: #90caf9; }}"
            f".toolbar {{ margin-bottom: 14px; font-family: 'Segoe UI', sans-serif; }}"
            f"button {{ padding: 6px 12px; margin-right: 6px; border: none; border-radius: 4px; cursor: pointer; font-weight: bold; }}"
            f".line {{ padding: 2px 6px; border-bottom: 1px solid #2a2a2a; white-space: pre-wrap; }}"
            f".ok {{ color: #81c784; }} .warn {{ color: #ffb74d; font-weight: bold; }}"
            f".err {{ color: #e57373; font-weight: bold; }} .info {{ color: #64b5f6; font-weight: bold; }}"
            f".plain {{ color: #d4d4d4; }}"
            f"</style></head><body>"
            f"<h2>КнигоЧист {APP_VERSION} — {title_esc} ({stamp})</h2>"
            f"<div class='toolbar'>"
            f"<button onclick=\"filterLog('all')\">Показать всё</button>"
            f"<button onclick=\"filterLog('warn')\">Предупреждения и ссылки</button>"
            f"<button onclick=\"filterLog('err')\">Только ошибки</button>"
            f"</div>{lines_block}"
            f"<script>function filterLog(t){{document.querySelectorAll('.line').forEach(e=>{{e.style.display=(t==='all'||e.classList.contains(t))?'block':'none';}});}}</script>"
            f"</body></html>"
        )
        with open(report_path, "w", encoding="utf-8") as f:
            f.write(html_doc)
        self.last_report_path = report_path
        return report_path

    def open_html_report(self):
        if self.last_report_path and os.path.exists(self.last_report_path):
            os.startfile(self.last_report_path)
        else:
            messagebox.showinfo("Инфо", "Цветной отчёт появится сразу после запуска разведки или очистки книг.")

    def open_rename_map(self):
        if self.last_rename_map_path and os.path.exists(self.last_rename_map_path):
            os.startfile(self.last_rename_map_path)
        else:
            messagebox.showinfo("Инфо", "Реестр переименований «Было ===> Стало» появится сразу после завершения Этапа 2.")

    def open_filter_master(self):
        """Двойное окно: слева статистика ссылок по библиотеке, справа база правил."""
        win = tk.Toplevel(self.root)
        win.title(f"Мастер фильтров ссылок — КнигоЧист {APP_VERSION}")
        win.geometry("960x600")
        win.transient(self.root)

        paned = tk.PanedWindow(win, orient="horizontal", sashwidth=6, bg="#cfd8dc")
        paned.pack(fill="both", expand=True, padx=10, pady=10)

        left_frame = tk.LabelFrame(paned, text="1. Найденные домены (от самых частых)", font=("Segoe UI", 9, "bold"), padx=6, pady=6)
        paned.add(left_frame, width=510)

        cols = ("domain", "count", "books", "status")
        tree = ttk.Treeview(left_frame, columns=cols, show="headings", height=14)
        tree.heading("domain", text="Домен / Сайт")
        tree.heading("count", text="Раз")
        tree.heading("books", text="Книг")
        tree.heading("status", text="Правило")
        tree.column("domain", width=210)
        tree.column("count", width=55, anchor="center")
        tree.column("books", width=55, anchor="center")
        tree.column("status", width=150, anchor="center")

        sb_left = ttk.Scrollbar(left_frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb_left.set)
        tree.pack(side="top", fill="both", expand=True)
        sb_left.place(relx=1.0, rely=0.0, relheight=0.68, anchor="ne")

        ctx_lbl = tk.Label(left_frame, text="Контекст: выделите строку сверху, чтобы увидеть пример в книге", font=("Segoe UI", 8), fg="#37474f", wraplength=480, justify="left")
        ctx_lbl.pack(anchor="w", pady=(6, 4))

        btn_move_frame = tk.Frame(left_frame)
        btn_move_frame.pack(fill="x", pady=4)

        right_frame = tk.LabelFrame(paned, text="2. Ваша база правил (сохраняется автоматически)", font=("Segoe UI", 9, "bold"), padx=6, pady=6)
        paned.add(right_frame, width=420)

        nb = ttk.Notebook(right_frame)
        nb.pack(fill="both", expand=True)

        listboxes = {}
        tabs_info = [
            ("delete_sentence", "🗑 Удалять предложение"),
            ("delete_url", "✂ Только ссылку"),
            ("whitelist", "✅ Белый список"),
        ]
        for key, title in tabs_info:
            tab = tk.Frame(nb)
            nb.add(tab, text=title)
            lb = tk.Listbox(tab, font=("Consolas", 9), selectmode="extended")
            lb.pack(fill="both", expand=True, padx=4, pady=4)
            listboxes[key] = lb

        def get_domain_status(dom):
            if dom in self.rules["delete_sentence"]:
                return "🗑 Удал. предложение"
            if dom in self.rules["delete_url"]:
                return "✂ Удал. ссылку"
            if dom in self.rules["whitelist"]:
                return "✅ Оставлять"
            return "❓ Не задано"

        def refresh_all():
            tree.delete(*tree.get_children())
            sorted_items = sorted(self.last_scan_stats.items(), key=lambda x: (-x[1]["count"], -len(x[1]["books"])))
            for dom, info in sorted_items:
                tree.insert("", "end", iid=dom, values=(dom, info["count"], len(info["books"]), get_domain_status(dom)))
            for key, lb in listboxes.items():
                lb.delete(0, "end")
                for dom in sorted(self.rules[key]):
                    lb.insert("end", dom)

        def on_tree_select(_event):
            sel = tree.selection()
            if sel and sel[0] in self.last_scan_stats:
                info = self.last_scan_stats[sel[0]]
                ctx_lbl.config(text=f"Пример ({info['sample_url']}): «{info['context']}»")

        tree.bind("<<TreeviewSelect>>", on_tree_select)

        def assign_selected(target_cat):
            sel = tree.selection()
            if not sel:
                return
            for dom in sel:
                self.add_rule_from_worker(target_cat, dom)
            refresh_all()

        tk.Button(btn_move_frame, text="🗑 Удал. предложение", bg="#c62828", fg="white", font=("Segoe UI", 8, "bold"), command=lambda: assign_selected("delete_sentence")).pack(side="left", expand=True, fill="x", padx=2)
        tk.Button(btn_move_frame, text="✂ Удал. ссылку", bg="#ef6c00", fg="white", font=("Segoe UI", 8, "bold"), command=lambda: assign_selected("delete_url")).pack(side="left", expand=True, fill="x", padx=2)
        tk.Button(btn_move_frame, text="✅ В белый список", bg="#2e7d32", fg="white", font=("Segoe UI", 8, "bold"), command=lambda: assign_selected("whitelist")).pack(side="left", expand=True, fill="x", padx=2)

        def remove_from_rule():
            cur_tab_idx = nb.index(nb.select())
            cat_key = tabs_info[cur_tab_idx][0]
            lb = listboxes[cat_key]
            for idx in reversed(lb.curselection()):
                dom = lb.get(idx)
                self.rules[cat_key].discard(dom)
            self.save_rules()
            refresh_all()

        def clear_current_tab():
            cur_tab_idx = nb.index(nb.select())
            cat_key, tab_title = tabs_info[cur_tab_idx]
            if not self.rules[cat_key]:
                return
            if messagebox.askyesno("Очистка списка", f"Точно очистить весь список «{tab_title}»?", parent=win):
                self.rules[cat_key].clear()
                self.save_rules()
                refresh_all()

        r_btns = tk.Frame(right_frame)
        r_btns.pack(fill="x", pady=(4, 0))
        tk.Button(r_btns, text="Убрать выбранное", command=remove_from_rule, font=("Segoe UI", 8)).pack(side="left", expand=True, fill="x", padx=(0, 2))
        tk.Button(r_btns, text="🧹 Очистить вкладку", command=clear_current_tab, font=("Segoe UI", 8), fg="#b71c1c").pack(side="right", expand=True, fill="x", padx=(2, 0))
        refresh_all()
    def ask_unknown_url_dialog(self, book_name, chapter, page_num, url, domain, context_text):
        """Всплывающее окно на Этапе 2, когда встретилась ссылка вне базы правил."""
        res = {"action": "keep", "remember": False}
        ev = threading.Event()

        def show_dlg():
            dlg = tk.Toplevel(self.root)
            dlg.title(f"Неизвестная ссылка в книге — КнигоЧист {APP_VERSION}")
            dlg.geometry("560x340")
            dlg.transient(self.root)
            dlg.grab_set()

            clean_url = url.rstrip('.,;:!?)]}»"\'')
            open_url = clean_url if clean_url.lower().startswith(('http://', 'https://')) else 'http://' + clean_url

            info_txt = f"Книга: {book_name}\nМесто: {chapter} (стр. ~{page_num})\nДомен: {domain}"
            tk.Label(dlg, text=info_txt, font=("Segoe UI", 9, "bold"), justify="left", fg="#0d47a1", wraplength=530).pack(anchor="w", padx=14, pady=(10, 2))

            link_row = tk.Frame(dlg)
            link_row.pack(anchor="w", padx=14, pady=(0, 6))
            tk.Label(link_row, text="Ссылка (клик — открыть в браузере): ", font=("Segoe UI", 9, "bold"), fg="#37474f").pack(side="left")
            link_lbl = tk.Label(link_row, text=clean_url, font=("Segoe UI", 9, "underline"), fg="#1565c0", cursor="hand2")
            link_lbl.pack(side="left")
            link_lbl.bind("<Button-1>", lambda _e: webbrowser.open(open_url))

            box = scrolledtext.ScrolledText(dlg, height=7, font=("Segoe UI", 9), wrap="word", bg="#fafafa")
            box.insert("1.0", context_text)

            box.tag_configure("sent_hl", background="#fff59d", foreground="#111111")
            box.tag_configure("url_hl", foreground="#0d47a1", font=("Segoe UI", 9, "bold", "underline"))

            pos_url = context_text.find(url)
            if pos_url != -1:
                end_url = pos_url + len(url)
                protected = list(context_text)
                for m in URL_RE.finditer(context_text):
                    for i in range(m.start(), m.end()):
                        if protected[i] in '.!?':
                            protected[i] = '_'
                for m in re.finditer(r'\S+@\S+', context_text):
                    for i in range(m.start(), m.end()):
                        if protected[i] == '.':
                            protected[i] = '_'
                for m in ABBR_RE.finditer(context_text):
                    for i in range(m.start(), m.end()):
                        if protected[i] == '.':
                            protected[i] = '_'
                masked = "".join(protected)

                left = 0
                for i in range(pos_url - 1, -1, -1):
                    if masked[i] in '.!?…\n':
                        left = i + 1
                        break
                right = len(context_text)
                for i in range(end_url, len(context_text)):
                    if masked[i] in '.!?…\n':
                        right = i + 1
                        while right < len(context_text) and context_text[right] in '»"”\')}]':
                            right += 1
                        break



                box.tag_add("sent_hl", f"1.0 + {left} chars", f"1.0 + {right} chars")
                box.tag_add("url_hl", f"1.0 + {pos_url} chars", f"1.0 + {end_url} chars")
                box.see(f"1.0 + {pos_url} chars")

            box.config(state="disabled")
            box.pack(fill="both", expand=True, padx=14, pady=4)

            def copy_to_clip(val):
                dlg.clipboard_clear()
                dlg.clipboard_append(val)

            ctx_menu = tk.Menu(dlg, tearoff=0)
            ctx_menu.add_command(label=f"📋 Скопировать ссылку ({clean_url})", command=lambda: copy_to_clip(clean_url))
            ctx_menu.add_command(label="🌐 Открыть ссылку в браузере", command=lambda: webbrowser.open(open_url))
            ctx_menu.add_separator()
            ctx_menu.add_command(label="📄 Скопировать выделенный текст", command=lambda: copy_to_clip(box.get("sel.first", "sel.last")) if box.tag_ranges("sel") else None)

            def show_ctx(event):
                ctx_menu.tk_popup(event.x_root, event.y_root)

            box.bind("<Button-3>", show_ctx)
            link_lbl.bind("<Button-3>", show_ctx)

            rem_var = tk.BooleanVar(value=False)
            tk.Checkbutton(dlg, text=f"Запомнить это правило для домена «{domain}» навсегда", variable=rem_var, font=("Segoe UI", 9, "bold")).pack(anchor="w", padx=14, pady=4)

            def pick(act):
                res["action"] = act
                res["remember"] = rem_var.get()
                dlg.destroy()
                ev.set()

            dlg.protocol("WM_DELETE_WINDOW", lambda: pick("keep"))

            bf = tk.Frame(dlg)
            bf.pack(fill="x", padx=14, pady=(4, 12))
            tk.Button(bf, text="🗑 Удалить предложение (жёлтое)", bg="#fbc02d", fg="#111111", font=("Segoe UI", 9, "bold"), command=lambda: pick("delete_sentence")).pack(side="left", expand=True, fill="x", padx=2)
            tk.Button(bf, text="✂ Только ссылку (синее)", bg="#1565c0", fg="white", font=("Segoe UI", 9, "bold"), command=lambda: pick("delete_url")).pack(side="left", expand=True, fill="x", padx=2)
            tk.Button(bf, text="✅ Оставить как есть", bg="#2e7d32", fg="white", font=("Segoe UI", 9, "bold"), command=lambda: pick("keep")).pack(side="left", expand=True, fill="x", padx=2)

        self.root.after(0, show_dlg)
        ev.wait()
        return res["action"], res["remember"]

    def on_toggle_delete_src(self):
        if self.opt_delete_src.get():
            ans = messagebox.askyesno(
                "Подтверждение удаления исходников",
                "Внимание! При включении этой опции исходные файлы книг будут БЕЗВОЗВРАТНО удаляться из исходной папки (мимо Корзины) сразу после успешного сохранения очищенной книги на Этапе 2.\n\n"
                "Файлы, которые не удалось обработать (сканы PDF, картинки, пропущенные книги), останутся нетронутыми.\n\n"
                "Вы уверены, что хотите включить удаление исходных файлов?"
            )
            if not ans:
                self.opt_delete_src.set(False)

    def show_help(self):
        win = tk.Toplevel(self.root)
        win.title(f"Справка — КнигоЧист {APP_VERSION}")
        win.geometry("680x660")
        txt = scrolledtext.ScrolledText(win, wrap="word", font=("Segoe UI", 9), padx=14, pady=14, bg="#fafafa", spacing2=2)
        txt.insert("1.0", HELP_TEXT)
        txt.config(state="disabled")
        txt.pack(fill="both", expand=True)
        tk.Button(win, text="Понятно, закрыть", command=win.destroy, width=18).pack(pady=8)

    def get_enabled_formats(self) -> set:
        return {k for k, var in self.fmt_vars.items() if var.get()}

    def get_dialog_filetypes(self) -> list:
        enabled = self.get_enabled_formats()
        patterns = []
        ext_map = {
            "fb2": "*.fb2 *.zip",
            "epub": "*.epub",
            "mobi": "*.mobi *.azw3",
            "docx": "*.docx",
            "doc": "*.doc",
            "rtf": "*.rtf",
            "odt": "*.odt",
            "txt": "*.txt",
            "html": "*.html *.htm",
            "pdf": "*.pdf",
        }
        for key, pat in ext_map.items():
            if key in enabled:
                patterns.append(pat)
        joined = " ".join(patterns) if patterns else "*.*"
        return [("Выбранные форматы книг", joined), ("Все файлы", "*.*")]

    def update_found_info_label(self):
        folder = self.in_dir.get().strip()
        if not folder or not os.path.isdir(folder):
            return
        enabled = self.get_enabled_formats()
        if self.selected_files:
            valid_sel = [f for f in self.selected_files if self.is_supported_book(os.path.basename(f), enabled)]
            if not valid_sel:
                self.selected_files = []
                self.update_found_info_label()
                return
            self.lbl_found_info.config(text=f"Выбрано вручную файлов: {len(valid_sel)}")
        else:

            all_books = [
                f for f in os.listdir(folder)
                if os.path.isfile(os.path.join(folder, f)) and self.is_supported_book(f, enabled)
            ]
            self.lbl_found_info.config(text=f"Вся папка (найдено книг: {len(all_books)})")

    def browse_in(self):
        cur = self.in_dir.get().strip()
        start_dir = cur if (cur and os.path.isdir(cur)) else os.path.expanduser("~")
        files = filedialog.askopenfilenames(
            title="Выберите 1 любой файл (чтобы взять ВСЮ папку) или выделите нужные книги",
            initialdir=start_dir,
            filetypes=self.get_dialog_filetypes()
        )
        if not files:
            return

        folder = os.path.dirname(files[0])
        self.in_dir.set(folder)

        if len(files) == 1:
            self.selected_files = []
        else:
            self.selected_files = list(files)

        self.update_found_info_label()

        if not self.out_dir.get():
            self.out_dir.set(os.path.join(folder, "Готовые_книги"))
    def browse_out(self):
        cur_out = self.out_dir.get().strip()
        cur_in = self.in_dir.get().strip()
        if cur_out and os.path.isdir(cur_out):
            start_dir = cur_out
        elif cur_in and os.path.isdir(cur_in):
            start_dir = cur_in
        else:
            start_dir = os.path.expanduser("~")
        path = filedialog.askdirectory(title="Куда сохранить готовые книги и отчёт", initialdir=start_dir)
        if path:
            self.out_dir.set(path)

    def open_out_folder(self):
        dst = self.out_dir.get().strip()
        if dst and os.path.isdir(dst):
            os.startfile(dst)
        else:
            messagebox.showinfo("Инфо", "Папка с результатами еще не создана или не выбрана.")

# ==================== БЛОК 7: ОБРАБОТЧИК ПОТОКОВ И ЗАПУСК ПРИЛОЖЕНИЯ ====================

    def confirm_overwrite(self, filename, old_kb, new_kb):
        is_duplicate_in_batch = filename in getattr(self, 'created_this_run', set())
        if not is_duplicate_in_batch and getattr(self, 'overwrite_all_action', None):
            return self.overwrite_all_action

        result = {"action": "skip"}
        done_event = threading.Event()

        def open_dialog():
            dlg = tk.Toplevel(self.root)
            dlg.title("Файл уже существует")
            dlg.resizable(False, False)
            dlg.transient(self.root)
            dlg.grab_set()

            msg = (
                f"Файл «{filename}» уже есть в конечной папке!\n\n"
                f"• Существующий файл:  {old_kb:.1f} КБ\n"
                f"• Новый файл:                {new_kb:.1f} КБ\n\n"
                f"Что сделать с новым файлом?"
            )
            tk.Label(dlg, text=msg, font=("Segoe UI", 9), justify="left", wraplength=480, padx=18, pady=14).pack(anchor="w")

            apply_all_var = tk.BooleanVar(value=False)
            tk.Checkbutton(dlg, text="Применить это действие ко всем остальным совпадениям", variable=apply_all_var, font=("Segoe UI", 9)).pack(anchor="w", padx=15, pady=(0, 10))

            def choose(act):
                result["action"] = act
                if apply_all_var.get() and not is_duplicate_in_batch:
                    self.overwrite_all_action = act
                dlg.destroy()
                done_event.set()

            dlg.protocol("WM_DELETE_WINDOW", lambda: choose("skip"))

            btn_frame = tk.Frame(dlg)
            btn_frame.pack(fill="x", padx=15, pady=(5, 16))
            tk.Button(btn_frame, text="Заменить", width=13, bg="#d32f2f", fg="white", font=("Segoe UI", 9, "bold"), command=lambda: choose("replace")).pack(side="left", padx=(0, 6))
            tk.Button(btn_frame, text="Сохранить копию", width=16, bg="#1976d2", fg="white", font=("Segoe UI", 9, "bold"), command=lambda: choose("copy")).pack(side="left", padx=(0, 6))
            tk.Button(btn_frame, text="Пропустить", width=12, font=("Segoe UI", 9), command=lambda: choose("skip")).pack(side="right")

        self.root.after(0, open_dialog)
        done_event.wait()
        return result["action"]

    def is_supported_book(self, filename: str, enabled_formats: set) -> str:
        low = filename.lower()
        if low.startswith('~$'):
            return ""
        if low.endswith('.fb2.zip') or low.endswith('.fb2'):
            return "fb2" if "fb2" in enabled_formats else ""
        ext = os.path.splitext(low)[1]
        if ext == '.docx':
            return "docx" if "docx" in enabled_formats else ""
        if ext == '.epub':
            return "epub" if "epub" in enabled_formats else ""
        if ext in ('.mobi', '.azw3'):
            return "mobi" if "mobi" in enabled_formats else ""
        if ext == '.rtf':
            return "rtf" if "rtf" in enabled_formats else ""
        if ext == '.odt':
            return "odt" if "odt" in enabled_formats else ""
        if ext == '.txt':
            return "txt" if "txt" in enabled_formats else ""
        if ext in ('.html', '.htm'):
            return "html" if "html" in enabled_formats else ""
        if ext == '.doc':
            return "doc" if "doc" in enabled_formats else ""
        if ext == '.pdf':
            return "pdf" if "pdf" in enabled_formats else ""
        return ""

    def start_processing(self, scan_only: bool = False):
        src = self.in_dir.get().strip()
        dst = self.out_dir.get().strip()
        if not src or not os.path.isdir(src):
            messagebox.showwarning("Внимание", "Укажите правильную папку с исходными книгами!")
            return
        if not dst:
            messagebox.showwarning("Внимание", "Укажите папку для сохранения результатов и отчёта!")
            return
        enabled_formats = self.get_enabled_formats()
        if not enabled_formats:
            messagebox.showwarning("Внимание", "Отметьте галочками хотя бы один формат книг для обработки!")
            return
        if not scan_only and os.path.normpath(src) == os.path.normpath(dst) and self.opt_delete_src.get():
            messagebox.showwarning("Осторожно!", "Нельзя включать удаление исходников, если исходная и конечная папки совпадают!")
            return

        self.overwrite_all_action = None
        self.created_this_run = set()
        self.html_log_entries = []
        self.pause_event.set()
        self.stop_event.clear()
        self.is_running = True

        if scan_only:
            self.last_scan_stats = {}

        strip_meta_on = self.opt_strip_meta.get()

        opts = {
            'scan_only': scan_only,
            'out_format': self.opt_out_format.get(),
            'fix_latin': self.opt_latin.get(),
            'mark_chapters': self.opt_chapters.get(),
            'build_toc': self.opt_build_toc.get(),
            'fix_wraps': self.opt_wraps.get(),
            'auto_rename': self.opt_rename.get(),
            'enabled_formats': enabled_formats,
            'delete_src': self.opt_delete_src.get() and not scan_only,
            'meta_lib_codes': strip_meta_on and self.opt_meta_lib.get(),
            'meta_copyright': strip_meta_on and self.opt_meta_copy.get(),
            'meta_typo': strip_meta_on and self.opt_meta_typo.get(),
            'meta_annotation': strip_meta_on and self.opt_meta_annot.get(),
            'meta_webmenu': strip_meta_on and self.opt_meta_web.get(),
            'rules': self.rules,
            'ask_overwrite': self.confirm_overwrite,
            'ask_unknown_url': self.ask_unknown_url_dialog,
            'save_rule_cb': self.add_rule_from_worker,
            'stop_event': self.stop_event,
        }

        self.btn_run.config(state="disabled")
        self.btn_scan.config(state="disabled")
        self.btn_pause.config(state="normal", text="⏸ Пауза", bg="#ef6c00")
        self.btn_stop.config(state="normal")

        self.log_text.config(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.config(state="disabled")

        threading.Thread(target=self.worker, args=(src, dst, opts), daemon=True).start()

    def worker(self, src, dst, opts):
        scan_only = opts['scan_only']
        out_fmt = opts['out_format']
        enabled_formats = opts['enabled_formats']
        mode_name = "ЭТАП 1: Разведка ссылок" if scan_only else f"ЭТАП 2: Очистка и сохранение в {out_fmt.upper()}"
        self.log(f"=== ЗАПУСК: {mode_name} ===", tag="info")
        t_start = time.perf_counter()
        

        os.makedirs(dst, exist_ok=True)

        if self.selected_files and os.path.dirname(self.selected_files[0]) == src:
            candidate_paths = self.selected_files
        else:
            candidate_paths = [os.path.join(src, f) for f in os.listdir(src) if os.path.isfile(os.path.join(src, f))]

        files_paths = []
        skipped_other = 0
        for p in candidate_paths:
            if self.is_supported_book(os.path.basename(p), enabled_formats):
                files_paths.append(p)
            else:
                skipped_other += 1

        if not files_paths:
            self.log(f"Подходящих книг не найдено (пропущено прочих/неотмеченных файлов: {skipped_other}).", tag="warn")
            self.finish_worker(dst, mode_name, scan_only, stopped=False)
            return

        self.progress["maximum"] = len(files_paths)
        self.progress["value"] = 0
        total_kept_urls = 0
        deleted_count = 0
        rename_records = []

        if skipped_other > 0:
            self.log(f"Найдено книг для проверки: {len(files_paths)} (обойдено стороной прочих/неотмеченных файлов: {skipped_other}).\n")
        with tempfile.TemporaryDirectory() as tmp_dir:
            for idx, full_in in enumerate(files_paths, 1):
                self.pause_event.wait()
                if self.stop_event.is_set():
                    self.log("\n⏹ ПРОЦЕСС ОСТАНОВЛЕН ПОЛЬЗОВАТЕЛЕМ.", tag="err")
                    break

                filename = os.path.basename(full_in)
                if os.path.getsize(full_in) == 0:
                    self.log(f"[{idx}/{len(files_paths)}] [Пропуск] {filename} — пустой файл (0 байт)", tag="warn")
                    self.progress["value"] = idx
                    continue

                t_book = time.perf_counter()
                mode = self.is_supported_book(filename, enabled_formats)
                base_name = filename[:-8] if filename.lower().endswith('.fb2.zip') else os.path.splitext(filename)[0]
                working_docx = os.path.join(tmp_dir, f"work_{idx}.docx")

                images_store = {}
                try:
                    if mode == "fb2":
                        self.log(f"[{idx}/{len(files_paths)}] Разбор FB2: {filename}")
                        fb2_to_docx_fast(full_in, working_docx, images_store)
                    elif mode == "epub":
                        self.log(f"[{idx}/{len(files_paths)}] Разбор EPUB: {filename}")
                        epub_to_docx_fast(full_in, working_docx, images_store)
                    elif mode == "mobi":
                        self.log(f"[{idx}/{len(files_paths)}] Разбор MOBI/AZW3: {filename}")
                        mobi_to_docx_fast(full_in, working_docx, images_store)
                    elif mode == "rtf":
                        self.log(f"[{idx}/{len(files_paths)}] Разбор RTF: {filename}")
                        rtf_to_docx_fast(full_in, working_docx)
                    elif mode == "odt":
                        self.log(f"[{idx}/{len(files_paths)}] Разбор ODT: {filename}")
                        odt_to_docx_fast(full_in, working_docx)
                    elif mode == "txt":
                        self.log(f"[{idx}/{len(files_paths)}] Разбор TXT: {filename}")
                        txt_to_docx_fast(full_in, working_docx)
                    elif mode == "html":
                        self.log(f"[{idx}/{len(files_paths)}] Разбор HTML: {filename}")
                        html_file_to_docx_fast(full_in, working_docx)
                    elif mode == "doc":
                        self.log(f"[{idx}/{len(files_paths)}] Разбор DOC: {filename}")
                        legacy_doc_to_docx_fast(full_in, working_docx)
                    elif mode == "pdf":
                        self.log(f"[{idx}/{len(files_paths)}] Быстрый разбор PDF: {filename}")
                        if not pdf_to_docx_fast(full_in, working_docx, images_store):
                            self.log(f"[{idx}/{len(files_paths)}] [Пропуск PDF] {filename} — скан или битый шрифт", tag="warn")
                            rename_records.append(("skip", filename, "Пропущен (скан или битый шрифт)", "PDF не содержит текстового слоя или имеет битую кодировку."))
                            self.progress["value"] = idx
                            continue
                    else:
                        extract_docx_images(full_in, working_docx, images_store)

                    if scan_only:
                        scan_docx_links(working_docx, filename, self.last_scan_stats)
                        book_sec = time.perf_counter() - t_book
                        disp_fn = filename if len(filename) <= 48 else filename[:45] + "..."
                        left_part = f"[{idx}/{len(files_paths)}] Просканировано: {disp_fn}"
                        self.log(f"{left_part:<86} [{book_sec:5.2f} сек]", tag="ok")

                    else:
                        chapters, saved_name, kept_urls, status = process_docx(
                            working_docx, dst, filename, opts, filename,
                            is_pdf=(mode == "pdf"), images_store=images_store
                        )

                        if status == "scan_pdf":
                            self.log(f"[{idx}/{len(files_paths)}] [Пропуск PDF] {filename} — скан без текста", tag="warn")
                            rename_records.append(("skip", filename, "Пропущен (скан без текста)", "PDF не содержит текстового слоя."))
                            self.progress["value"] = idx
                            continue

                        book_sec = time.perf_counter() - t_book
                        disp_saved = saved_name if len(saved_name) <= 46 else saved_name[:43] + "..."
                        left_part = f"[{idx}/{len(files_paths)}] Готово: {disp_saved} (глав: {chapters})"
                        self.log(f"{left_part:<86} [{book_sec:5.2f} сек]", tag="ok")



                        old_stem = os.path.splitext(base_name)[0].lower()
                        new_stem = os.path.splitext(saved_name)[0].lower()
                        warn_tip = evaluate_filename_warning(filename, saved_name)
                        if old_stem == new_stem and not warn_tip:
                            warn_tip = "Имя файла не изменилось (метаданные или заголовок в тексте не найдены)."
                        rec_state = "warn" if (old_stem == new_stem or warn_tip) else "ok"
                        rename_records.append((rec_state, filename, saved_name, warn_tip))

                        if status == "saved":
                            self.created_this_run.add(saved_name)

                        if status == "saved" and opts.get('delete_src'):
                            try:
                                os.remove(full_in)
                                deleted_count += 1
                            except Exception as del_err:
                                self.log(f"   [Не удалось удалить {filename}]: {del_err}", tag="warn")

                        for page_num, chap_name, url in kept_urls:
                            total_kept_urls += 1
                            self.log(f"   ! ССЫЛКА [{saved_name}]: стр. ~{page_num} ({chap_name}) -> {url}", tag="warn")

                except Exception as e:
                    self.log(f"[Ошибка] {filename}: {e}", tag="err")

                self.progress["value"] = idx

        if not self.stop_event.is_set():
            elapsed = time.perf_counter() - t_start
            self.log(f"\n=== {mode_name} ЗАВЕРШЁН за {elapsed:.1f} сек! ===", tag="info")
            if scan_only:
                self.log(f"Найдено доменов: {len(self.last_scan_stats)}. Открываю Мастер фильтров...", tag="ok")
            else:
                if deleted_count:
                    self.log(f"Удалено исходников после обработки: {deleted_count}")
                if total_kept_urls:
                    self.log(f"! Оставлено ссылок в тексте: {total_kept_urls} (оранжевым выше).", tag="warn")

            if not scan_only and rename_records:
                stamp_map = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
                map_path = os.path.join(dst, f"_КнигоЧист_Переименования_{stamp_map}.html")
                cards = []
                # Циклический сдвиг лесенкой: 0px -> 36px -> 72px -> 108px -> сброс на 0px
                ladder_steps = (0, 36, 72, 108)
                for idx_rec, (state, src_name, dst_name, warn_tip) in enumerate(rename_records):
                    s_esc = html.escape(src_name)
                    d_esc = html.escape(dst_name)
                    cls = "ok" if state == "ok" else "warn"
                    shift_px = ladder_steps[idx_rec % len(ladder_steps)]
                    warn_badge = ""
                    if warn_tip:
                        tip_esc = html.escape(warn_tip, quote=True)
                        warn_badge = f' <span class="warn-icon" title="{tip_esc}">⚠️</span>'
                    cards.append(
                        f'<div class="item {cls}" style="margin-left: {shift_px}px;">'
                        f'<div class="src">📥 {s_esc}</div>'
                        f'<div class="dst">📤 {d_esc}{warn_badge}</div>'
                        f'</div>'
                    )
                cards_html = "\n".join(cards)
                map_html = (
                    f"<!DOCTYPE html><html><head><meta charset='utf-8'>"
                    f"<title>Реестр переименований — КнигоЧист {APP_VERSION}</title>"
                    f"<style>"
                    f"body {{ font-family: Consolas, monospace; background: #1e1e1e; color: #e0e0e0; padding: 20px; }}"
                    f"h2 {{ font-family: 'Segoe UI', sans-serif; color: #90caf9; margin-bottom: 6px; }}"
                    f".hint {{ font-family: 'Segoe UI', sans-serif; color: #b0bec5; font-size: 13px; margin-bottom: 14px; }}"
                    f".toolbar {{ margin-bottom: 14px; font-family: 'Segoe UI', sans-serif; }}"
                    f"button {{ padding: 6px 12px; margin-right: 6px; border: none; border-radius: 4px; cursor: pointer; font-weight: bold; }}"
                    f".item {{ padding: 8px 12px; border-bottom: 1px solid #2e2e2e; border-left: 3px solid #37474f; }}"
                    f".src {{ color: #9e9e9e; font-size: 13px; }}"
                    f".ok .dst {{ color: #81c784; font-weight: bold; font-size: 14px; margin-top: 3px; }}"
                    f".warn .dst {{ color: #ffb74d; font-weight: bold; font-size: 14px; margin-top: 3px; }}"
                    f".warn-icon {{ cursor: help; font-size: 15px; margin-left: 4px; }}"
                    f"</style></head><body>"
                    f"<h2>Реестр переименований (КнигоЧист {APP_VERSION} — {stamp_map})</h2>"
                    f"<div class='hint'>Наведите курсор на значок ⚠️ рядом с названием, чтобы увидеть причину для ручной проверки.</div>"
                    f"<div class='toolbar'>"
                    f"<button onclick=\"filterItems('all')\">Показать всё ({len(rename_records)})</button>"
                    f"<button onclick=\"filterItems('warn')\">Только требующие проверки / пропущенные</button>"
                    f"</div>{cards_html}"
                    f"<script>function filterItems(t){{document.querySelectorAll('.item').forEach(e=>{{e.style.display=(t==='all'||e.classList.contains(t))?'block':'none';}});}}</script>"
                    f"</body></html>"
                )
                with open(map_path, "w", encoding="utf-8") as mf:
                    mf.write(map_html)
                self.log(f"Цветной реестр «Было -> Стало» сохранён: {map_path}", tag="info")
                self.last_rename_map_path = map_path

        self.finish_worker(dst, mode_name, scan_only, stopped=self.stop_event.is_set())

    def finish_worker(self, dst: str, mode_name: str, scan_only: bool, stopped: bool):
        report_file = self.save_html_report(dst, mode_name)
        self.log(f"Цветной отчёт сохранён: {report_file}", tag="info")

        def reset_ui():
            self.is_running = False
            self.btn_run.config(state="normal")
            self.btn_scan.config(state="normal")
            self.btn_pause.config(state="disabled", text="⏸ Пауза", bg="#ef6c00")
            self.btn_stop.config(state="disabled")
            if scan_only:
                self.open_filter_master()
            elif not stopped:
                messagebox.showinfo("Готово!", f"Обработка завершена!\nКниги и отчёт сохранены в:\n{dst}")

        self.root.after(0, reset_ui)


if __name__ == "__main__":
    root = tk.Tk()
    ico_path = os.path.join(APP_DIR, "knigochist.ico")
    if os.path.exists(ico_path):
        try:
            root.iconbitmap(ico_path)
        except Exception:
            pass
    app = BookCleanerApp(root)
    root.mainloop()
