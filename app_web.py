import os, io, sys, json, base64
import urllib.request
import tempfile
import subprocess
import logging
from pathlib import Path
import webview
from pdf2docx import Converter
from docx import Document
from pypdf import PdfReader, PdfWriter
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.units import mm
from PIL import Image
try:
    import pymupdf as fitz
except ImportError:
    import fitz

# --- НАСТРОЙКА ЛОГИРОВАНИЯ ---
log_file = Path(os.getenv('LOCALAPPDATA', tempfile.gettempdir())) / 'PDF_Converter' / 'app.log'
log_file.parent.mkdir(parents=True, exist_ok=True)
logging.basicConfig(
    filename=log_file, level=logging.ERROR,
    format='%(asctime)s - %(levelname)s - %(message)s'
)

APP_VERSION = "3.2.0"
UPDATE_URL = "https://raw.githubusercontent.com/ekadvladsheglov-tech/PDF-Converter-App/main/update/version.json"

def res(p):
    return os.path.join(getattr(sys, '_MEIPASS', os.path.abspath('.')), p)

_font_done = False
def pdf_font():
    global _font_done
    if not _font_done:
        fp = res('DejaVuSans.ttf')
        if os.path.exists(fp):
            try:
                pdfmetrics.registerFont(TTFont('DejaVu', fp))
            except Exception as e:
                logging.error(f"Font registration failed: {e}")
        _font_done = True
    return 'DejaVu' if 'DejaVu' in pdfmetrics.getRegisteredFontNames() else 'Helvetica'

def parse_range(text, total):
    out = set()
    for part in text.replace(' ', '').split(','):
        if not part: continue
        try:
            if '-' in part:
                a, b = part.split('-', 1)
                a, b = int(a), int(b)
                if a > b: a, b = b, a
                out |= {p - 1 for p in range(a, b + 1) if 1 <= p <= total}
            else:
                p = int(part)
                if 1 <= p <= total: out.add(p - 1)
        except ValueError:
            continue
    return sorted(out)

WIN = None
def js(code):
    try:
        WIN.evaluate_js(code)
    except Exception:
        pass

class Api:
    def browse(self, kind):
        try:
            FD = getattr(webview, 'FileDialog', None)
            if kind == 'folder':
                r = WIN.create_file_dialog(FD.FOLDER) if FD else WIN.create_file_dialog(webview.FOLDER_DIALOG)
                return r[0] if r else None
            
            ft_map = {
                'pdf': ('PDF файлы', '*.pdf'),
                'docx': ('Word файлы', '*.docx'),
                'img': ('Изображения', '*.jpg;*.png;*.bmp;*.gif;*.tiff'),
                'multipdf': ('PDF файлы', '*.pdf'),
                'multiimg': ('Изображения', '*.jpg;*.png;*.bmp;*.gif;*.tiff'),
            }
            name, mask = ft_map.get(kind, ('Все файлы', '*.*'))
            multi = kind.startswith('multi')
            
            if FD:
                try:
                    r = WIN.create_file_dialog(FD.OPEN, file_types=(f'{name} ({mask})',), allow_multiple=multi)
                except TypeError:
                    r = WIN.create_file_dialog(FD.OPEN, file_types=(f'{name} ({mask})',))
            else:
                r = WIN.create_file_dialog(webview.OPEN_DIALOG, allow_multiple=multi, file_types=(f'{name} ({mask})',))
            
            if not r: 
                return None
            return list(r) if multi else r[0]
        except Exception as e:
            logging.error(f"Ошибка в методе browse: {e}")
            return f"ERROR: {e}"

    def _save(self, name, ext):
        FD = getattr(webview, 'FileDialog', None)
        if FD:
            r = WIN.create_file_dialog(FD.SAVE, save_filename=name + ext)
        else:
            r = WIN.create_file_dialog(webview.SAVE_DIALOG, save_filename=name + ext)
        if not r: return None
        p = r if isinstance(r, str) else r[0]
        return str(Path(p).with_suffix(ext)) if not p.lower().endswith(ext) else p

    def open_folder(self, filepath):
        try:
            folder = str(Path(filepath).parent)
            os.startfile(folder)
            return True
        except Exception as e:
            logging.error(f"Open folder failed: {e}")
            return False

    def get_version(self):
        return APP_VERSION

    def check_update(self):
        try:
            req = urllib.request.Request(UPDATE_URL, headers={'User-Agent': 'PDFConverter'})
            with urllib.request.urlopen(req, timeout=6) as r:
                data = json.loads(r.read().decode('utf-8'))
            if data.get('version') and data['version'] != APP_VERSION:
                return {'ok': True, 'new': data['version'], 'url': data['url'], 'notes': data.get('notes', '')}
            return {'ok': True, 'new': None}
        except Exception:
            return {'ok': False}

    def do_update(self, url):
        try:
            tmp_exe = os.path.join(tempfile.gettempdir(), 'PDF_Converter_Update.exe')
            req = urllib.request.Request(url, headers={'User-Agent': 'PDFConverter'})
            with urllib.request.urlopen(req, timeout=20) as r, open(tmp_exe, 'wb') as f:
                total = int(r.headers.get('Content-Length') or 0)
                done = 0
                while True:
                    chunk = r.read(256 * 1024)
                    if not chunk: break
                    f.write(chunk)
                    done += len(chunk)
                    if total: js(f'UI.prog({done/total}, "Загрузка… {done//1048576} МБ")')
            
            js('UI.prog(1, "Подготовка к установке…")')
            bat_path = os.path.join(tempfile.gettempdir(), 'run_update.bat')
            with open(bat_path, 'w', encoding='utf-8') as b:
                b.write('@echo off\n')
                b.write('timeout /t 2 /nobreak > NUL\n')
                b.write(f'start "" "{tmp_exe}"\n')
                b.write('del "%~f0"\n')
            
            subprocess.Popen(['cmd.exe', '/c', bat_path], creationflags=subprocess.CREATE_NO_WINDOW)
            WIN.destroy()
            return {'ok': True}
        except Exception as e:
            logging.error(f"Update failed: {e}")
            return {'ok': False, 'msg': str(e)}

    # === НОВЫЕ МЕТОДЫ ДЛЯ ОБРЕЗКИ ===
    
    def get_preview(self, d):
        try:
            path = d.get('path')
            if not path or not os.path.exists(path):
                return {'ok': False, 'msg': 'Файл не найден'}
            
            doc = fitz.open(path)
            page = doc[0]
            
            # Рендерим с увеличением x2 для четкости
            mat = fitz.Matrix(2, 2)
            pix = page.get_pixmap(matrix=mat)
            
            img_data = pix.tobytes("png")
            import base64
            b64 = base64.b64encode(img_data).decode('utf-8')
            
            # БЕЗОПАСНОЕ ПОЛУЧЕНИЕ РАЗМЕРОВ (работает во всех версиях fitz)
            rect = page.rect
            if hasattr(rect, 'width'):
                w_pt = rect.width
                h_pt = rect.height
            else:
                # Для старых версий rect - это кортеж (x0, y0, x1, y1)
                w_pt = rect[2] - rect[0]
                h_pt = rect[3] - rect[1]
                
            doc.close()
            
            return {
                'ok': True, 
                'img': f'data:image/png;base64,{b64}',
                'w': w_pt, 
                'h': h_pt
            }
        except Exception as e:
            logging.error(f"Preview error: {e}")
            return {'ok': False, 'msg': str(e)}
        
    def run_crop(self, d):
        try:
            out = self._save('cropped', '.pdf')
            if not out: return {'ok': False, 'silent': True}
            
            mm_to_pt = 2.8346
            t = d.get('cropT', 0) * mm_to_pt
            b = d.get('cropB', 0) * mm_to_pt
            l = d.get('cropL', 0) * mm_to_pt
            r_val = d.get('cropR', 0) * mm_to_pt

            js('UI.prog(0.2, "Чтение документа…")')
            doc = fitz.open(d['path'])
            total = len(doc)
            
            for i, page in enumerate(doc):
                rect = page.rect
                
                # БЕЗОПАСНАЯ РАБОТА С КООРДИНАТАМИ
                if hasattr(rect, 'x0'):
                    x0, y0, x1, y1 = rect.x0, rect.y0, rect.x1, rect.y1
                else:
                    x0, y0, x1, y1 = rect[0], rect[1], rect[2], rect[3]
                
                new_rect = fitz.Rect(x0 + l, y0 + t, x1 - r_val, y1 - b)
                page.set_cropbox(new_rect)
                
                if i % 10 == 0 or i == total - 1:
                    js(f'UI.prog({(i+1)/total*0.8 + 0.2:.2f}, "Обработка страницы {i+1}/{total}")')

            js('UI.prog(0.9, "Сохранение…")')
            doc.save(out, garbage=4, deflate=True)
            doc.close()
            js('UI.prog(1, "")')
            
            return {'ok': True, 'msg': 'Документ успешно обрезан', 'file': out}
        except Exception as e:
            logging.error(f"run_crop error: {e}")
            return {'ok': False, 'msg': str(e)}

    def get_text_blocks(self, d):
        try:
            path = d.get('path')
            if not path or not os.path.exists(path):
                return {'ok': False, 'msg': 'Файл не найден'}
            doc = fitz.open(path)
            page = doc[0]
            mat = fitz.Matrix(2, 2)
            pix = page.get_pixmap(matrix=mat)
            img_data = pix.tobytes("png")
            b64 = base64.b64encode(img_data).decode('utf-8')
            blocks = page.get_text("blocks")
            lines = []
            for block in blocks:
                x0, y0, x1, y1, text, block_no, block_type = block
                if text and text.strip():
                    lines.append({
                        'x0': x0, 'y0': y0, 'x1': x1, 'y1': y1,
                        'text': text.strip(), 'height': y1 - y0
                    })
            lines.sort(key=lambda l: l['y0'])
            enhanced = []
            for i, line in enumerate(lines):
                enhanced.append({**line, 'is_empty': False})
                if i < len(lines) - 1:
                    nxt = lines[i + 1]
                    gap = nxt['y0'] - line['y1']
                    if gap > line['height'] * 1.5:
                        enhanced.append({
                            'x0': line['x0'], 'y0': line['y1'],
                            'x1': line['x1'], 'y1': line['y1'] + line['height'],
                            'text': '', 'height': line['height'], 'is_empty': True
                        })
            rect = page.rect
            if hasattr(rect, 'width'):
                w_pt, h_pt = rect.width, rect.height
            else:
                w_pt, h_pt = rect[2] - rect[0], rect[3] - rect[1]
            doc.close()
            return {'ok': True, 'img': f'data:image/png;base64,{b64}', 'w': w_pt, 'h': h_pt, 'lines': enhanced}
        except Exception as e:
            logging.error(f"get_text_blocks error: {e}")
            return {'ok': False, 'msg': str(e)}

    def run_addtext(self, d):
        try:
            edits = d.get('edits') or []
            if not edits:
                return {'ok': False, 'msg': 'Нет текста для вставки'}
            out = self._save('text_added', '.pdf')
            if not out: return {'ok': False, 'silent': True}
            js('UI.prog(0.3, "Добавление текста…")')
            doc = fitz.open(d['path'])
            page = doc[0]

            # Пытаемся зарегистрировать DejaVu для кириллицы
            font_path = res('DejaVuSans.ttf')
            use_dejavu = os.path.exists(font_path)
            if use_dejavu:
                try:
                    page.insert_font(fontname="DejaVu", fontfile=font_path)
                except Exception as e:
                    logging.error(f"insert_font failed: {e}")
                    use_dejavu = False

            for ed in edits:
                fs = float(ed.get('fontSize', 12))
                x = float(ed.get('x', 0))
                y = float(ed.get('y', 0)) + fs * 0.85
                text = str(ed.get('text', ''))
                font_name = ed.get('font', 'Helvetica')
                bold = ed.get('bold', False)
                italic = ed.get('italic', False)
                color_hex = str(ed.get('color', '#000000')).lstrip('#')
                color = tuple(int(color_hex[i:i+2], 16) / 255 for i in (0, 2, 4))

                if use_dejavu:
                    fname = "DejaVu"
                else:
                    # ПРАВИЛЬНЫЕ имена базовых шрифтов PDF
                    base = {'Helvetica': 'helv', 'Times-Roman': 'tiro', 'Courier': 'cour'}.get(font_name, 'helv')
                    if bold and italic:
                        fname = {'helv': 'helvbi', 'tiro': 'tirbi', 'cour': 'courbi'}[base]
                    elif bold:
                        fname = {'helv': 'helvb', 'tiro': 'tirb', 'cour': 'courb'}[base]
                    elif italic:
                        fname = {'helv': 'helvi', 'tiro': 'tiri', 'cour': 'curi'}[base]
                    else:
                        fname = base

                try:
                    page.insert_text(fitz.Point(x, y), text, fontname=fname, fontsize=fs, color=color)
                except Exception as e:
                    logging.error(f"insert_text failed for '{text}': {e}")
                    page.insert_text(fitz.Point(x, y), text, fontname="helv", fontsize=fs, color=color)

            js('UI.prog(0.9, "Сохранение…")')
            doc.save(out, garbage=4, deflate=True)
            doc.close()
            js('UI.prog(1, "")')
            return {'ok': True, 'msg': f'Добавлено вставок: {len(edits)}', 'file': out}
        except Exception as e:
            logging.error(f"run_addtext error: {e}")
            return {'ok': False, 'msg': str(e)}
        

def run_p2w(self, d):
        try:
            if d.get('mode') == 1:
                FD = getattr(webview, 'FileDialog', None)
                out_dir = WIN.create_file_dialog(FD.FOLDER) if FD else WIN.create_file_dialog(webview.FOLDER_DIALOG)
                if not out_dir: return {'ok': False, 'silent': True}
                out_dir = out_dir[0]
                files = [f for f in os.listdir(d['path']) if f.lower().endswith('.pdf')]
                n = len(files)
                ok = 0
                for i, f in enumerate(files):
                    try:
                        cv = Converter(os.path.join(d['path'], f))
                        cv.convert(os.path.join(out_dir, os.path.splitext(f)[0] + '.docx'))
                        cv.close()
                        ok += 1
                    except Exception as e:
                        logging.error(f"Batch p2w error {f}: {e}")
                    js(f'UI.prog({(i+1)/n}, "Файл {i+1}/{n}: {f}")')
                return {'ok': True, 'msg': f'Готово: {ok}/{n}', 'file': out_dir, 'is_dir': True}
            out = self._save('converted', '.docx')
            if not out: return {'ok': False, 'silent': True}
            js('UI.prog(0.4, "Конвертация…")')
            cv = Converter(d['path'])
            cv.convert(out)
            cv.close()
            js('UI.prog(1, "")')
            return {'ok': True, 'msg': 'Сохранено', 'file': out}
        except Exception as e:
            logging.error(f"run_p2w error: {e}")
            return {'ok': False, 'msg': str(e)}

def run_w2p(self, d):
        try:
            if d.get('mode') == 1:
                FD = getattr(webview, 'FileDialog', None)
                out_dir = WIN.create_file_dialog(FD.FOLDER) if FD else WIN.create_file_dialog(webview.FOLDER_DIALOG)
                if not out_dir: return {'ok': False, 'silent': True}
                out_dir = out_dir[0]
                files = [f for f in os.listdir(d['path']) if f.lower().endswith('.docx')]
                n = len(files)
                ok = 0
                for i, f in enumerate(files):
                    try:
                        self._w2p(os.path.join(d['path'], f), os.path.join(out_dir, os.path.splitext(f)[0] + '.pdf'))
                        ok += 1
                    except Exception as e:
                        logging.error(f"Batch w2p error {f}: {e}")
                    js(f'UI.prog({(i+1)/n}, "Файл {i+1}/{n}: {f}")')
                return {'ok': True, 'msg': f'Готово: {ok}/{n}', 'file': out_dir, 'is_dir': True}
            out = self._save('converted', '.pdf')
            if not out: return {'ok': False, 'silent': True}
            js('UI.prog(0.4, "Конвертация…")')
            self._w2p(d['path'], out)
            js('UI.prog(1, "")')
            return {'ok': True, 'msg': 'Сохранено', 'file': out}
        except Exception as e:
            logging.error(f"run_w2p error: {e}")
            return {'ok': False, 'msg': str(e)}

def _w2p(self, word_path, pdf_path):
        doc = Document(word_path)
        c = canvas.Canvas(pdf_path, pagesize=A4)
        w, h = A4
        fn = pdf_font()
        fs = 12
        x, y = 20 * mm, h - 20 * mm
        lh, mw, bm = 6 * mm, w - 40 * mm, 20 * mm
        c.setFont(fn, fs)
        for para in doc.paragraphs:
            t = para.text
            if not t.strip():
                y -= lh
                if y < bm:
                    c.showPage(); c.setFont(fn, fs); y = h - 20 * mm
                continue
            words = []
            for word in t.split(' '):
                if not word: continue
                while word and c.stringWidth(word, fn, fs) > mw:
                    lo, hi = 1, len(word)
                    while lo < hi:
                        mid = (lo + hi + 1) // 2
                        if c.stringWidth(word[:mid], fn, fs) <= mw: lo = mid
                        else: hi = mid - 1
                    words.append(word[:lo])
                    word = word[lo:]
                words.append(word)
            line = ''
            for word in words:
                test = line + ' ' + word if line else word
                if c.stringWidth(test, fn, fs) <= mw:
                    line = test
                else:
                    c.drawString(x, y, line)
                    y -= lh
                    if y < bm:
                        c.showPage(); c.setFont(fn, fs); y = h - 20 * mm
                    line = word
            if line:
                c.drawString(x, y, line)
                y -= lh
            if y < bm:
                c.showPage(); c.setFont(fn, fs); y = h - 20 * mm
        c.save()

def run_img(self, d):
        try:
            out = self._save('images', '.pdf')
            if not out: return {'ok': False, 'silent': True}
            imgs = []
            for p in d['files']:
                im = Image.open(p)
                imgs.append(im.convert('RGB') if im.mode != 'RGB' else im)
            imgs[0].save(out, 'PDF', save_all=True, append_images=imgs[1:], resolution=150)
            return {'ok': True, 'msg': f'PDF из {len(imgs)} изображений', 'file': out}
        except Exception as e:
            logging.error(f"run_img error: {e}")
            return {'ok': False, 'msg': str(e)}

def run_split(self, d):
        try:
            FD = getattr(webview, 'FileDialog', None)
            out_dir = WIN.create_file_dialog(FD.FOLDER) if FD else WIN.create_file_dialog(webview.FOLDER_DIALOG)
            if not out_dir: return {'ok': False, 'silent': True}
            out_dir = out_dir[0]
            rd = PdfReader(d['path'])
            base = Path(d['path']).stem
            for i, pg in enumerate(rd.pages):
                wr = PdfWriter()
                wr.add_page(pg)
                with open(os.path.join(out_dir, f'{base}_page_{i+1}.pdf'), 'wb') as f:
                    wr.write(f)
            return {'ok': True, 'msg': f'Страниц: {len(rd.pages)}', 'file': out_dir, 'is_dir': True}
        except Exception as e:
            logging.error(f"run_split error: {e}")
            return {'ok': False, 'msg': str(e)}

def run_merge(self, d):
        try:
            out = self._save('merged', '.pdf')
            if not out: return {'ok': False, 'silent': True}
            wr = PdfWriter()
            for p in d['files']:
                for pg in PdfReader(p).pages:
                    wr.add_page(pg)
            with open(out, 'wb') as f:
                wr.write(f)
            return {'ok': True, 'msg': f'Объединено: {len(d["files"])}', 'file': out}
        except Exception as e:
            logging.error(f"run_merge error: {e}")
            return {'ok': False, 'msg': str(e)}

def run_compress(self, d):
        try:
            if d.get('mode') == 1:
                FD = getattr(webview, 'FileDialog', None)
                out_dir = WIN.create_file_dialog(FD.FOLDER) if FD else WIN.create_file_dialog(webview.FOLDER_DIALOG)
                if not out_dir: return {'ok': False, 'silent': True}
                out_dir = out_dir[0]
                files = [f for f in os.listdir(d['path']) if f.lower().endswith('.pdf')]
                n = len(files)
                ok = 0
                for i, f in enumerate(files):
                    try:
                        doc = fitz.open(os.path.join(d['path'], f))
                        doc.save(os.path.join(out_dir, f), garbage=4, deflate=True, clean=True)
                        doc.close()
                        ok += 1
                    except Exception as e:
                        logging.error(f"Batch compress error {f}: {e}")
                    js(f'UI.prog({(i+1)/n}, "Файл {i+1}/{n}: {f}")')
                return {'ok': True, 'msg': f'Готово: {ok}/{n}', 'file': out_dir, 'is_dir': True}
            out = self._save('compressed', '.pdf')
            if not out: return {'ok': False, 'silent': True}
            js('UI.prog(0.4, "Сжатие…")')
            doc = fitz.open(d['path'])
            doc.save(out, garbage=4, deflate=True, clean=True)
            doc.close()
            o, c2 = os.path.getsize(d['path']) / 1024, os.path.getsize(out) / 1024
            pct = (1 - c2 / o) * 100 if o else 0
            js('UI.prog(1, "")')
            return {'ok': True, 'msg': f'Экономия {pct:.1f}% ({o:.0f}→{c2:.0f} КБ)', 'file': out}
        except Exception as e:
            logging.error(f"run_compress error: {e}")
            return {'ok': False, 'msg': str(e)}

def run_protect(self, d):
        try:
            if not d.get('pwd'): return {'ok': False, 'msg': 'Введите пароль'}
            out = self._save('protected', '.pdf')
            if not out: return {'ok': False, 'silent': True}
            wr = PdfWriter()
            for pg in PdfReader(d['path']).pages:
                wr.add_page(pg)
            wr.encrypt(user_password=d['pwd'], owner_password=d['pwd'], use_128bit=True)
            with open(out, 'wb') as f:
                wr.write(f)
            return {'ok': True, 'msg': 'Защищено паролем', 'file': out}
        except Exception as e:
            logging.error(f"run_protect error: {e}")
            return {'ok': False, 'msg': str(e)}

def run_extract(self, d):
        try:
            rd = PdfReader(d['path'])
            total = len(rd.pages)
            idx = parse_range(d.get('range', ''), total) or list(range(total))
            out = self._save('extracted', '.pdf')
            if not out: return {'ok': False, 'silent': True}
            wr = PdfWriter()
            for i in idx: wr.add_page(rd.pages[i])
            with open(out, 'wb') as f: wr.write(f)
            return {'ok': True, 'msg': f'Извлечено: {len(idx)}', 'file': out}
        except Exception as e:
            logging.error(f"run_extract error: {e}")
            return {'ok': False, 'msg': str(e)}

def run_rotate(self, d):
        try:
            rd = PdfReader(d['path'])
            total = len(rd.pages)
            idx = parse_range(d.get('range', ''), total) or list(range(total))
            out = self._save('rotated', '.pdf')
            if not out: return {'ok': False, 'silent': True}
            wr = PdfWriter()
            for i, pg in enumerate(rd.pages):
                if i in idx: pg.rotate(int(d.get('angle', 90)))
                wr.add_page(pg)
            with open(out, 'wb') as f: wr.write(f)
            return {'ok': True, 'msg': f'Повернуто: {len(idx)}', 'file': out}
        except Exception as e:
            logging.error(f"run_rotate error: {e}")
            return {'ok': False, 'msg': str(e)}

def run_delete(self, d):
        try:
            rd = PdfReader(d['path'])
            total = len(rd.pages)
            idx = parse_range(d.get('range', ''), total)
            if not idx: return {'ok': False, 'msg': 'Укажите страницы'}
            out = self._save('cleaned', '.pdf')
            if not out: return {'ok': False, 'silent': True}
            wr = PdfWriter()
            deln = 0
            for i, pg in enumerate(rd.pages):
                if i in idx: deln += 1
                else: wr.add_page(pg)
            if len(wr.pages) == 0: return {'ok': False, 'msg': 'Нельзя удалить все страницы'}
            with open(out, 'wb') as f: wr.write(f)
            return {'ok': True, 'msg': f'Удалено: {deln}, осталось: {len(wr.pages)}', 'file': out}
        except Exception as e:
            logging.error(f"run_delete error: {e}")
            return {'ok': False, 'msg': str(e)}

def run_numbers(self, d):
        try:
            out = self._save('numbered', '.pdf')
            if not out: return {'ok': False, 'silent': True}
            rd = PdfReader(d['path'])
            wr = PdfWriter()
            for i, pg in enumerate(rd.pages):
                w, h = float(pg.mediabox.width), float(pg.mediabox.height)
                pkt = io.BytesIO()
                cn = canvas.Canvas(pkt, pagesize=(w, h))
                cn.setFont('Helvetica', 10)
                cn.drawCentredString(w / 2, 20, str(i + 1))
                cn.save()
                pkt.seek(0)
                pg.merge_page(PdfReader(pkt).pages[0])
                wr.add_page(pg)
            with open(out, 'wb') as f: wr.write(f)
            return {'ok': True, 'msg': 'Нумерация добавлена', 'file': out}
        except Exception as e:
            logging.error(f"run_numbers error: {e}")
            return {'ok': False, 'msg': str(e)}


# === ИСПРАВЛЕННЫЙ БЛОК ЗАПУСКА (ПРАВИЛЬНЫЕ ОТСТУПЫ) ===
if __name__ == '__main__':
    try:
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID('ekadvladsheglov.pdfconverter.3.2')
    except Exception:
        pass
    
    try:
        api = Api()
        WIN = webview.create_window(
            'PDF Конвертер & Инструменты v3.2.0',
            url=res('web/index.html'),
            js_api=api,
            width=1200,
            height=780,
            min_size=(1000, 660),
            background_color='#F2F1EE'
        )
        webview.start(debug=True)
    except Exception as e:
        import traceback
        print("\n" + "="*50)
        print("КРИТИЧЕСКАЯ ОШИБКА ПРИ ЗАПУСКЕ:")
        traceback.print_exc()
        print("="*50 + "\n")
        input("Нажмите Enter, чтобы закрыть окно...")