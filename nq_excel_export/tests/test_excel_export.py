import io
import re
import zipfile
from xml.etree import ElementTree as ET

from odoo import release
from odoo.exceptions import AccessError
from odoo.tests import TransactionCase, tagged

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
LIST_TAG = "list" if release.version_info[0] >= 18 else "tree"
HIDE = "column_invisible" if release.version_info[0] >= 17 else "invisible"  # attribute that hides a column


def raw_bytes(attachment):
    raw = attachment.raw
    return getattr(raw, "content", raw)  # Odoo 20 returns a BinaryValue


class XlsxReader:
    """Minimal reader of the first worksheet of an XLSX file (zip + xml)."""

    def __init__(self, content):
        self.zip = zipfile.ZipFile(io.BytesIO(content))
        self.sheet = ET.fromstring(self.zip.read("xl/worksheets/sheet1.xml"))
        self.styles = ET.fromstring(self.zip.read("xl/styles.xml"))
        self.strings = []
        if "xl/sharedStrings.xml" in self.zip.namelist():
            sst = ET.fromstring(self.zip.read("xl/sharedStrings.xml"))
            self.strings = ["".join(t.text or "" for t in si.iter("{%s}t" % NS["m"])) for si in sst]
        self.workbook = ET.fromstring(self.zip.read("xl/workbook.xml"))
        self.numfmts = {
            int(n.get("numFmtId")): n.get("formatCode")
            for n in self.styles.findall("m:numFmts/m:numFmt", NS)
        }
        self.xfs = self.styles.findall("m:cellXfs/m:xf", NS)
        self.fonts = self.styles.findall("m:fonts/m:font", NS)
        self.cells = {}
        for c in self.sheet.iter("{%s}c" % NS["m"]):
            f, v = c.find("m:f", NS), c.find("m:v", NS)
            value = v.text if v is not None else None
            if c.get("t") == "s":
                value = self.strings[int(value)]
            self.cells[c.get("r")] = {
                "value": value, "formula": f.text if f is not None else None, "style": int(c.get("s", 0)),
            }

    def value(self, ref):
        return self.cells[ref]["value"]

    def bold(self, ref):
        font = self.fonts[int(self.xfs[self.cells[ref]["style"]].get("fontId"))]
        return font.find("m:b", NS) is not None

    def numfmt(self, ref):
        fid = int(self.xfs[self.cells[ref]["style"]].get("numFmtId"))
        return self.numfmts.get(fid, "builtin-%d" % fid)

    @property
    def sheet_name(self):
        return self.workbook.find("m:sheets/m:sheet", NS).get("name")


@tagged("post_install", "-at_install", "nq_excel_export")
class TestExcelExport(TransactionCase):
    def setUp(self):
        super().setUp()
        self.env["ir.ui.view"].create({
            "name": "nq excel export test list",
            "model": "res.partner",
            "type": LIST_TAG,
            "priority": 1,
            "arch": (
                "<%(t)s><field name='name'/><field name='create_date'/><field name='color'/>"
                "<field name='partner_latitude'/><field name='parent_id'/><field name='employee'/>"
                "<field name='type'/><field name='comment'/><field name='category_id'/>"
                "<field name='email' %(h)s='1'/><field name='phone' optional='hide'/>"
                "<field name='ref' string='Our Ref'/></%(t)s>" % {"t": LIST_TAG, "h": HIDE}
            ),
        })
        self.parent = self.env["res.partner"].create({"name": "Parent Co"})
        self.tag = self.env["res.partner.category"].create({"name": "VIP"})
        P = self.env["res.partner"]
        self.p1 = P.create({
            "name": "Alpha NQ", "color": 3, "partner_latitude": 1.25,
            "parent_id": self.parent.id, "employee": True, "type": "invoice", "comment": "<p>Hello <b>X</b></p>",
            "category_id": [(6, 0, self.tag.ids)], "email": "secret@example.com", "ref": "R1",
        })
        self.p2 = P.create({"name": "Beta NQ", "color": 4, "partner_latitude": 2.5, "ref": "R2"})
        self.p3 = P.create({"name": "Hidden NQ", "color": 5, "partner_latitude": 0.25})
        self.user = self.env["res.users"].create({
            "name": "NQ Export User", "login": "nq_export_user",
            "email": "nq_export_user@example.com",
            "group_ids" if "group_ids" in self.env["res.users"]._fields else "groups_id":
                [(6, 0, [self.env.ref("base.group_user").id])],
        })

    def _export(self, records, user=None):
        env = self.env if not user else self.env(user=user)
        content, _model = env["nq.excel.export"]._export_records("res.partner", records.ids)
        return XlsxReader(content)

    # -- columns ----------------------------------------------------
    def test_columns_follow_list_view(self):
        cols = self.env["nq.excel.export"]._get_columns(self.env["res.partner"])
        self.assertEqual(
            [c["name"] for c in cols],
            ["name", "create_date", "color", "partner_latitude", "parent_id", "employee", "type", "comment",
             "category_id", "ref"],
        )
        self.assertEqual(cols[-1]["label"], "Our Ref")  # string attribute of the view wins

    # -- file content -----------------------------------------------
    def test_workbook_layout_and_types(self):
        x = self._export(self.p1 | self.p2 | self.p3)
        self.assertEqual(x.value("A1"), "Name")
        self.assertEqual(x.value("J1"), "Our Ref")
        self.assertTrue(x.bold("A1"), "header must be bold")
        # real datetime: serial number with a date format, not text
        order = {x.value("A%d" % r): r for r in (2, 3, 4)}
        r1 = order["Alpha NQ"]
        self.assertEqual(x.numfmt("B%d" % r1), "yyyy-mm-dd hh:mm")
        self.assertGreater(float(x.value("B%d" % r1)), 46000)
        self.assertEqual(x.value("E%d" % r1), "Parent Co")  # many2one -> display name
        self.assertEqual(x.value("F%d" % r1), "Yes")
        label = dict(self.env["res.partner"].fields_get(["type"])["type"]["selection"])["invoice"]
        self.assertEqual(x.value("G%d" % r1), label)  # selection label, not the key
        if self.env["res.partner"]._fields["comment"].type == "html":  # Text field before 16
            self.assertEqual(x.value("H%d" % r1), "Hello X")  # html as text
        self.assertEqual(x.value("I%d" % r1), "VIP")  # many2many names
        self.assertEqual(float(x.value("C%d" % r1)), 3.0)
        self.assertEqual(x.numfmt("C%d" % r1), "#,##0")
        digits = self.env["res.partner"].fields_get(["partner_latitude"])["partner_latitude"]["digits"][1]
        self.assertEqual(x.numfmt("D%d" % r1), "#,##0." + "0" * digits)
        self.assertNotIn("secret@example.com", [c["value"] for c in x.cells.values()])
        # frozen header row + autofilter + widths
        pane = x.sheet.find("m:sheetViews/m:sheetView/m:pane", NS)
        self.assertEqual((pane.get("state"), pane.get("ySplit")), ("frozen", "1"))
        self.assertEqual(x.sheet.find("m:autoFilter", NS).get("ref"), "A1:J4")
        self.assertTrue(float(x.sheet.find("m:cols/m:col", NS).get("width")) >= 10)
        self.assertEqual(x.sheet_name, "Contact")

    def test_totals_row(self):
        x = self._export(self.p1 | self.p2 | self.p3)
        self.assertEqual(x.value("A6"), "Total")
        self.assertTrue(x.bold("A6"))
        self.assertEqual(x.cells["C6"]["formula"], "SUBTOTAL(109,C2:C4)")
        self.assertEqual(float(x.value("C6")), 12.0)
        self.assertEqual(float(x.value("D6")), 4.0)
        self.assertNotIn("B6", x.cells)  # dates are not summed
        self.assertNotIn("J6", x.cells)

    def test_date_columns_are_real_dates(self):
        cur = self.env.ref("base.EUR")
        self.env["ir.ui.view"].create({
            "name": "nq excel export rate list", "model": "res.currency.rate", "type": LIST_TAG, "priority": 1,
            "arch": "<%(t)s><field name='name'/><field name='currency_id'/></%(t)s>" % {"t": LIST_TAG},
        })
        rate = self.env["res.currency.rate"].create({"name": "2026-03-05", "currency_id": cur.id})
        content, _model = self.env["nq.excel.export"]._export_records("res.currency.rate", rate.ids)
        x = XlsxReader(content)
        self.assertEqual(x.numfmt("A2"), "yyyy-mm-dd")
        self.assertEqual(int(x.value("A2")), 46086)  # 2026-03-05
        self.assertEqual(x.value("B2"), "EUR")

    def test_monetary_columns_use_currency_format(self):
        Export = self.env["nq.excel.export"]
        cols = [
            {"name": "name", "label": "Name", "type": "char"},
            {"name": "amount", "label": "Amount", "type": "monetary"},
            {"name": "amount2", "label": "Amount 2", "type": "monetary"},
        ]
        usd = {"symbol": "$", "position": "before", "places": 2}
        eur = {"symbol": "€", "position": "after", "places": 2}
        rows = [
            {"name": "a", "amount": (10.5, usd), "amount2": (1.0, usd)},
            {"name": "b", "amount": (20.25, usd), "amount2": (2.0, eur)},
        ]
        x = XlsxReader(Export._build_xlsx("Money", cols, rows))
        self.assertEqual(x.numfmt("B2"), '"$"#,##0.00')
        self.assertEqual(x.numfmt("C3"), '#,##0.00 "€"')
        self.assertEqual(x.numfmt("B5"), '"$"#,##0.00')  # single currency keeps the symbol
        self.assertEqual(float(x.value("B5")), 30.75)
        self.assertEqual(x.numfmt("C5"), "#,##0.00")  # mixed currencies: plain total
        self.assertEqual(float(x.value("C5")), 3.0)

    def test_empty_selection_has_header_only(self):
        x = self._export(self.env["res.partner"].browse())
        self.assertEqual(x.value("A1"), "Name")
        self.assertNotIn("A2", x.cells)

    # -- Action menu binding ----------------------------------------
    def _toolbar(self, env, model):
        Model = env[model]
        if hasattr(Model, "get_views"):  # 17+: the web client asks for "list"
            return Model.get_views([(False, "list")], {"toolbar": True})["views"]["list"]["toolbar"]
        return Model.fields_view_get(view_type="tree", toolbar=True)["toolbar"]

    def test_action_menu_has_export_on_any_model(self):
        action = self.env.ref("nq_excel_export.action_export_xlsx")
        for model in ("res.partner", "res.country", "res.currency"):
            ids = [a["id"] for a in self._toolbar(self.env(user=self.user), model).get("action", [])]
            self.assertIn(action.id, ids, model)

    def test_action_menu_hidden_without_read_access_or_for_transient(self):
        action = self.env.ref("nq_excel_export.action_export_xlsx")
        env = self.env(user=self.user)
        self.assertFalse(env["ir.actions.actions"].get_bindings("ir.config_parameter").get("action"))
        self.assertFalse(env["nq.excel.export"]._binding_entry("ir.config_parameter"))
        self.assertFalse(env["nq.excel.export"]._binding_entry("base.language.install"))
        self.assertTrue(env["nq.excel.export"]._binding_entry("res.partner"))
        self.assertNotIn(action.id, [a["id"] for a in
                                     env["ir.actions.actions"].get_bindings("ir.config_parameter").get("action", [])])

    # -- access rights ------------------------------------------------
    def test_record_rules_are_respected(self):
        model = self.env.ref("base.model_res_partner")
        if "ir.access" in self.env:  # Odoo 20+
            self.env["ir.access"].create({
                "name": "nq export test: hide Hidden partners", "model_id": model.id, "operation": "crud",
                "domain": "[('name', 'not like', 'Hidden')]"})
        else:
            self.env["ir.rule"].create({
                "name": "nq export test: hide Hidden partners", "model_id": model.id,
                "domain_force": "[('name', 'not like', 'Hidden')]"})
        x = self._export(self.p1 | self.p2 | self.p3, user=self.user)
        names = {x.value("A%d" % r) for r in (2, 3, 4) if "A%d" % r in x.cells}
        self.assertIn("Alpha NQ", names)
        self.assertNotIn("Hidden NQ", names)
        self.assertNotIn("A4", x.cells)
        self.assertEqual(float(x.value("C5")), 7.0)  # total only counts the readable records

    def test_model_without_read_access_is_refused(self):
        param = self.env["ir.config_parameter"].sudo().search([], limit=1)
        with self.assertRaises(AccessError):
            self.env["nq.excel.export"].with_user(self.user)._export_records("ir.config_parameter", param.ids)

    # -- the server action itself ------------------------------------
    def test_server_action_returns_download_and_keeps_one_file(self):
        action = self.env.ref("nq_excel_export.action_export_xlsx")
        env = self.env(user=self.user)
        ctx = {"active_model": "res.partner", "active_ids": (self.p1 | self.p2).ids}
        result = action.with_user(self.user).with_context(**ctx).run()
        self.assertEqual(result["type"], "ir.actions.act_url")
        att_id = int(re.search(r"/web/content/(\d+)/", result["url"]).group(1))
        att = env["ir.attachment"].browse(att_id)
        self.assertTrue(att.name.endswith(".xlsx"))
        self.assertEqual(raw_bytes(att)[:2], b"PK")
        action.with_user(self.user).with_context(**ctx).run()
        left = env["ir.attachment"].search([("description", "=", "nq_excel_export"), ("create_uid", "=", self.user.id)])
        self.assertEqual(len(left), 1)
        self.assertFalse(att.exists())

    def test_active_domain_exports_every_match(self):
        result = self.env["nq.excel.export"].export_action(
            "res.partner", [self.p1.id], [("name", "like", " NQ")])
        att_id = int(re.search(r"/web/content/(\d+)/", result["url"]).group(1))
        x = XlsxReader(raw_bytes(self.env["ir.attachment"].browse(att_id)))
        self.assertEqual(float(x.value("C6")), 12.0)
