"""Run with the optional PDF venv: python test/message_pdf_test.py."""
import io
import subprocess
import sys
import unittest
from email.message import EmailMessage
from pathlib import Path

from pypdf import PdfReader

SCRIPT = Path(__file__).resolve().parents[1] / 'scripts' / 'message_pdf.py'


class PdfTest(unittest.TestCase):
    def test_independent_options(self):
        message = EmailMessage()
        message['Subject'] = 'Überblick'
        message['Received'] = 'first.example'
        message['Received'] = 'second.example'
        message['DKIM-Signature'] = 'v=1; d=example.org; bh=secretHash; b=secretSignature'
        message['ARC-Seal'] = 'i=1; b=secretSeal'
        message['Authentication-Results'] = 'mx.example; dkim=pass header.b=secretPrefix'
        message.set_content('<p>Hello</p><script>hidden</script><img src="file:///secret">', subtype='html')
        for data in (b'\x00\xff', b'\x88\x10'):
            message.add_attachment(data, maintype='application', subtype='octet-stream', filename='../file.bin')
        for mode in ('default', 'full'):
            for embed in (False, True):
                with self.subTest(mode=mode, embed=embed):
                    cmd = [sys.executable, '-I', str(SCRIPT), mode]
                    if embed:
                        cmd.append('--embed')
                    pdf = subprocess.check_output(cmd, input=message.as_bytes())
                    doc = PdfReader(io.BytesIO(pdf))
                    text = ''.join(page.extract_text() for page in doc.pages)
                    self.assertIn('Überblick', text)
                    self.assertIn('Hello', text)
                    self.assertIn('file.bin', text)
                    self.assertNotIn('secret', text)
                    self.assertNotIn('hidden', text)
                    self.assertEqual(text.count('Received:'), 2 if mode == 'full' else 0)
                    self.assertEqual('dkim=pass' in text, mode == 'full')
                    self.assertEqual(len(doc.attachments), 2 if embed else 0)
                    if embed:
                        self.assertEqual(doc.attachments['file.bin'], [b'\x00\xff'])
                        self.assertEqual(doc.attachments['2-file.bin'], [b'\x88\x10'])


if __name__ == '__main__':
    unittest.main()
