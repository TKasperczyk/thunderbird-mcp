"""Offline PDF renderer. Read RFC 5322 bytes from stdin; emit only a PDF."""
import io
import re
import sys
from email import policy
from email.parser import BytesParser
from html.parser import HTMLParser
from pathlib import Path

import reportlab
from pypdf import PdfWriter
from reportlab.lib.pagesizes import A4
from reportlab.lib.utils import simpleSplit
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen.canvas import Canvas


class TextOnly(HTMLParser):
    """Only extract text. Never send sender-controlled markup to a PDF engine."""
    def __init__(self):
        super().__init__()
        self.parts = []
        self.hidden = 0

    def handle_starttag(self, tag, attrs):
        if tag in ('style', 'script', 'head'):
            self.hidden += 1
        elif tag in ('p', 'div', 'br', 'tr', 'li', 'h1', 'h2', 'td'):
            self.parts.append('\n')

    def handle_endtag(self, tag):
        if tag in ('style', 'script', 'head') and self.hidden:
            self.hidden -= 1

    def handle_data(self, data):
        if not self.hidden:
            self.parts.append(data)


def readable_body(message):
    body = message.get_body(preferencelist=('plain', 'html'))
    if not body:
        return '[No readable text body]'
    try:
        text = body.get_content()
    except LookupError:
        text = body.get_payload(decode=True).decode('utf-8', 'replace')
    if body.get_content_type() == 'text/html':
        parser = TextOnly()
        parser.feed(text)
        parser.close()
        text = ''.join(parser.parts)
    return text.strip()


def attachments(message):
    # Do not descend into attached messages or list alternative bodies as files.
    if message.get_content_maintype() != 'multipart':
        return
    for part in message.iter_parts():
        if part.is_attachment() or part.get_filename():
            yield part
        else:
            yield from attachments(part)


def clean(text):
    return re.sub(r'[\x00-\x1f\x7f\u202a-\u202e\u2066-\u2069]', ' ', str(text))


def header_items(message, full):
    for name, value in message.items():
        key = name.lower()
        if not full and key not in ('from', 'to', 'cc', 'date'):
            continue
        text = clean(value)
        if key in ('dkim-signature', 'domainkey-signature', 'arc-message-signature', 'arc-seal'):
            text = re.sub(r'(?i)(^|;)(\s*b[h]?\s*=)[^;]*', r'\1\2[omitted]', text)
        if key in ('authentication-results', 'arc-authentication-results'):
            text = re.sub(r'(?i)(header\.b\s*=)[^;\s]+', r'\1[omitted]', text)
        yield name, text


class Page:
    def __init__(self, stream, full):
        fonts = Path(reportlab.__file__).parent / 'fonts'
        for name, filename in [('Regular', 'Vera.ttf'), ('Bold', 'VeraBd.ttf')]:
            pdfmetrics.registerFont(TTFont(name, str(fonts / filename)))
        self.canvas = Canvas(stream, pagesize=A4, pageCompression=1)
        self.mode = 'FULL HEADERS' if full else 'DEFAULT'
        self.start()

    def start(self):
        c = self.canvas
        c.setFillColor('#134e56')
        c.rect(0, 779, A4[0], 64, fill=1, stroke=0)
        c.setFillColor('white')
        c.setFont('Bold', 11)
        c.drawString(44, 804, 'MAIL  /  EXPORT')
        c.setFont('Regular', 9)
        c.drawRightString(551, 804, self.mode)
        c.setFillColor('#526879')
        c.drawString(44, 29, 'Thunderbird MCP    /    Message copy')
        c.drawRightString(551, 29, str(c.getPageNumber()))
        self.y = 747

    def text(self, value, size=10, bold=False, color='#1b3246'):
        font = 'Bold' if bold else 'Regular'
        for line in str(value).splitlines() or ['']:
            # Bound line lengths even for unbroken URLs or MIME parameters.
            line = re.sub(r'(\S{'+str(int(440 / size))+r'})(?=\S)', r'\1 ', clean(line))
            for row in simpleSplit(line, font, size, 505) or ['']:
                if self.y < 58:
                    self.canvas.showPage()
                    self.start()
                self.canvas.setFont(font, size)
                self.canvas.setFillColor(color)
                self.canvas.drawString(44, self.y, row)
                self.y -= size * 1.5

    def section(self, title):
        self.y -= 14
        self.text(title, 10, True, '#08756b')
        self.y -= 5


def render(raw, full=False, embed=False):
    msg = BytesParser(policy=policy.default).parsebytes(raw)
    stream = io.BytesIO()
    page = Page(stream, full)
    page.text(clean(msg.get('Subject') or '(No subject)'), 17, True)
    page.y -= 8
    for key, value in header_items(msg, False):
        page.text(f'{key}:  {value}', 9, color='#526879')
    page.section('MESSAGE')
    page.text(readable_body(msg))
    files = {}
    for index, part in enumerate(attachments(msg), 1):
        filename = clean(part.get_filename() or f'attachment-{index}').replace('\\', '/').split('/')[-1]
        name = filename if filename not in ('', '.', '..') else f'attachment-{index}'
        counter = 1
        while name in files:
            counter += 1
            name = f'{counter}-{filename}'
        data = part.get_payload(decode=True)
        if data is None:
            if part.get_content_type() != 'message/rfc822' or not part.is_multipart():
                raise ValueError('Unsupported compound attachment')
            data = part.get_payload(0).as_bytes(policy=policy.SMTP)
        if embed and part.defects:
            raise ValueError('Malformed attachment')
        files[name] = data
    if files:
        label = 'EMBEDDED' if embed else 'LIST ONLY'
        page.section(f'ATTACHMENTS  /  {len(files)}  /  {label}')
        for name, data in files.items():
            page.text(f'{name}   ·   {len(data):,} bytes', 9)
        if embed:
            page.text('Open the Attachments panel in a compatible PDF reader to extract files.', 8, color='#526879')
    if full:
        page.section('ALL HEADERS  /  SIGNATURE VALUES OMITTED')
        for key, value in header_items(msg, True):
            page.text(f'{key}:  {value}', 8)
    page.canvas.save()
    if not embed or not files:
        return stream.getvalue()
    stream.seek(0)
    writer = PdfWriter(clone_from=stream)
    for name, data in files.items():
        writer.add_attachment(name, data)
    output = io.BytesIO()
    writer.write(output)
    return output.getvalue()


if __name__ == '__main__':
    sys.stdout.buffer.write(render(sys.stdin.buffer.read(), sys.argv[1] == 'full', '--embed' in sys.argv))
