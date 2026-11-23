import base64
import json
from pathlib import Path
import sys
import tempfile
import unittest
from zipfile import ZipFile

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from resolve_portrait import resolve


class PortraitLookup(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.image = self.root / "image A.png"
        # A single transparent pixel, used exclusively to exercise local path resolution.
        self.image.write_bytes(base64.b64decode(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk"
            "+A8AAQUBAScY42YAAAAASUVORK5CYII="))
        self.index = self.root / "index.json"
        self.workbook = self.root / "library" / "club.xlsx"
        self.workbook.parent.mkdir()

    def write_index(self, *items):
        self.index.write_text(json.dumps({"people": items}), encoding="utf-8")

    def test_index_prefers_registered_nickname(self):
        self.write_index({"name": "sample-A", "memberNickname": "member-A",
                          "output": "image A.png", "imageReviewStatus": "已通过"})
        self.assertEqual(resolve(self.index, "member-A", False), self.image.resolve())
        with self.assertRaisesRegex(ValueError, "没有匹配"):
            resolve(self.index, "sample-A", False)

    def test_ambiguous_or_unapproved(self):
        member = {"name": "member-A", "output": "image A.png", "imageReviewStatus": "待审"}
        self.write_index(member)
        with self.assertRaisesRegex(ValueError, "尚无"):
            resolve(self.index, "member-A", False)
        self.write_index(member, dict(member, imageReviewStatus="已通过"))
        with self.assertRaisesRegex(ValueError, "多条"):
            resolve(self.index, "member-A", False)

    def test_offline_and_local_only(self):
        member = {"name": "member-A", "imageReviewStatus": "已通过", "output": "missing.png"}
        self.write_index(member)
        with self.assertRaises(FileNotFoundError):
            resolve(self.index, "member-A", False)
        for target in ["https://example.invalid/a.png", "//host/share/image.png"]:
            self.write_index(dict(member, output=target))
            with self.assertRaisesRegex(ValueError, "相对路径"):
                resolve(self.index, "member-A", False)

    def test_workbook_shared_and_inline_strings_relative_hyperlink(self):
        ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
        rel = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
        with ZipFile(self.workbook, "w") as book:
            book.writestr("xl/workbook.xml", f'<workbook {ns} {rel}><sheets>'
                          '<sheet name="会员奖状形象" r:id="s1"/></sheets></workbook>')
            book.writestr("xl/_rels/workbook.xml.rels",
                          '<Relationships><Relationship Id="s1" Type="x/worksheet" '
                          'Target="/xl/worksheets/sheet8.xml"/></Relationships>')
            book.writestr("xl/sharedStrings.xml", f'<sst {ns}><si><t>member-A</t></si></sst>')
            book.writestr("xl/worksheets/sheet8.xml", f'<worksheet {ns} {rel}><sheetData>'
                          '<row><c r="A1" t="str"><v>会员昵称</v></c>'
                          '<c r="B1" t="str"><v>奖状形象</v></c>'
                          '<c r="C1" t="str"><v>使用状态</v></c></row>'
                          '<row><c r="A2" t="s"><v>0</v></c><c r="B2"/>'
                          '<c r="C2" t="inlineStr"><is><t>已通过</t></is></c></row>'
                          '</sheetData><hyperlinks><hyperlink ref="B2" r:id="p1"/>'
                          '</hyperlinks></worksheet>')
            book.writestr("xl/worksheets/_rels/sheet8.xml.rels",
                          '<Relationships><Relationship Id="p1" TargetMode="External" '
                          'Type="x/hyperlink" Target="../image%20A.png"/></Relationships>')
        self.assertEqual(resolve(self.workbook, "member-A", True), self.image.resolve())


if __name__ == "__main__":
    unittest.main()
