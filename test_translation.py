import json
import sqlite3
import tempfile
import unittest
from contextlib import closing
from pathlib import Path

import openpyxl

import luna_tool as tool


class TranslationTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.folder = Path(tmp.name)
        self.cfg = {'out_dir': str(self.folder), 'rules': tool.load_rules_file(None)}
        self.logs = []

    def translated(self):
        with closing(sqlite3.connect(self.folder / 'scene.sqlite')) as db:
            rows = db.execute('SELECT source, origin, machineTrans FROM artificialtrans ORDER BY id')
            return [(source, origin, json.loads(mt)) for source, origin, mt in rows]

    def from_txt(self, original, translation):
        a, b = self.folder / 'a.txt', self.folder / 'b.txt'
        a.write_text(original, encoding='utf-8')
        b.write_text(translation, encoding='utf-8')
        return tool.process_translation_txt(a, b, 'scene.txt', self.cfg, self.logs.append)

    def test_trailing_and_interior_blanks(self):
        stats = self.from_txt('甲\n乙\n丙\n丁\n戊\n', '妳好\n\n到了\n\n \n')
        self.assertEqual(self.translated(), [
            (s, s, {'Flamecho': t}) for s, t in zip('甲乙丙丁戊', ['你好', '乙', '到了', '丁', '戊'])
        ])
        self.assertEqual(stats, {'rows': 5, 'filled': 3, 'diff_a': 0})

    def test_empty_file(self):
        stats = self.from_txt('甲\n乙', '')
        self.assertEqual(self.translated(), [(s, s, {'Flamecho': s}) for s in '甲乙'])
        self.assertEqual(stats['filled'], 2)

    def test_extra_lines_do_not_create_rows(self):
        stats = self.from_txt('甲', '一\n二')
        self.assertEqual(self.translated(), [('甲', '甲', {'Flamecho': '一'})])
        self.assertEqual(stats['rows'], 1)

    def test_xlsx_preserves_special_characters_and_zero(self):
        original = '他说 "A\\B"\n下一行'
        path = self.folder / 'scene.xlsx'
        book = openpyxl.Workbook()
        book.active.append([original, None])
        book.active.append([0, None])
        book.active.append(['分数', 0])
        book.save(path)
        book.close()
        stats = tool.process_translation(path, path.name, self.cfg, self.logs.append)
        self.assertEqual(self.translated(), [
            (original, original, {'Flamecho': original}),
            ('0', '0', {'Flamecho': '0'}),
            ('分数', '分数', {'Flamecho': '0'}),
        ])
        self.assertEqual(stats['filled'], 2)


if __name__ == '__main__':
    unittest.main()
