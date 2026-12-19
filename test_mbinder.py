import unittest
from email.message import Message

from mbinder import decode_filename


class FilenameTests(unittest.TestCase):
    def test_filename_parts(self):
        cases = [
            ('report.pdf', 'report.pdf'),
            ('=?utf-8?b?5pel5pys6Kqe?=.pdf', '日本語.pdf'),
            ('invoice-=?utf-8?b?5pel5pys6Kqe?=.pdf', 'invoice-日本語.pdf'),
            ('=?iso-8859-1?q?caf=E9?= =?utf-8?b?5pel5pys6Kqe?=.txt', 'café日本語.txt'),
            ('=?unknown-charset?q?abc?=', 'fallback'),
        ]
        for filename, expected in cases:
            with self.subTest(filename=filename):
                part = Message()
                part['Content-Disposition'] = 'attachment; filename="%s"' % filename
                self.assertEqual(decode_filename(part, 'fallback', 0), expected)
