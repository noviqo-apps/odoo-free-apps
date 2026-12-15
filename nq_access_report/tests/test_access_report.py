import io
import re
import zipfile
from xml.etree import ElementTree as ET

from odoo.exceptions import AccessError
from odoo.tests import TransactionCase, tagged

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def has_access(user, model_name, operation):
    """Reference implementation: Odoo's own check, independent from the module code."""
    Model = user.env[model_name].with_user(user)
    if hasattr(Model, "has_access"):  # 18+
        return Model.has_access(operation)
    return Model.check_access_rights(operation, raise_exception=False)


def read_xlsx(content):
    """{sheet name: [[cell values per row]]} from the raw bytes of an XLSX file."""
    z = zipfile.ZipFile(io.BytesIO(content))
    strings = []
    if "xl/sharedStrings.xml" in z.namelist():
        sst = ET.fromstring(z.read("xl/sharedStrings.xml"))
        strings = ["".join(t.text or "" for t in si.iter("{%s}t" % NS["m"])) for si in sst]
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    result = {}
    for index, sheet in enumerate(wb.findall("m:sheets/m:sheet", NS), start=1):
        root = ET.fromstring(z.read("xl/worksheets/sheet%d.xml" % index))
        rows = []
        for row in root.iter("{%s}row" % NS["m"]):
            values = {}
            for c in row.findall("m:c", NS):
                col = re.match(r"[A-Z]+", c.get("r")).group(0)
                v = c.find("m:v", NS)
                if c.get("t") == "inlineStr":
                    value = "".join(t.text or "" for t in c.iter("{%s}t" % NS["m"]))
                elif v is None:
                    value = None
                elif c.get("t") == "s":
                    value = strings[int(v.text)]
                else:
                    value = v.text
                values[col] = value
            rows.append(values)
        result[sheet.get("name")] = rows
    return result


@tagged("post_install", "-at_install", "nq_access_report")
class TestAccessReport(TransactionCase):
    def setUp(self):
        super().setUp()
        gfield = "group_ids" if "group_ids" in self.env["res.users"]._fields else "groups_id"
        self.group_user = self.env.ref("base.group_user")
        self.group_pm = self.env.ref("base.group_partner_manager")
        Users = self.env["res.users"]
        self.basic = Users.create({
            "name": "NQ Basic", "login": "nq_basic", "email": "nq_basic@example.com",
            gfield: [(6, 0, self.group_user.ids)]})
        self.manager = Users.create({
            "name": "NQ Manager", "login": "nq_manager", "email": "nq_manager@example.com",
            gfield: [(6, 0, (self.group_user | self.group_pm).ids)]})
        self.admin = self.env.ref("base.user_admin")
        self.partner_model = self.env["ir.model"]._get("res.partner")

    def _rule(self, name, domain="[(1, '=', 1)]", groups=None, no=""):
        """Create a record rule. ``no`` lists the operations it does not apply to (r, w, c, d)."""
        model = self.partner_model
        groups = groups or self.env["res.groups"]
        if "ir.access" in self.env:  # Odoo 20+
            operation = "".join(a for a, b in (("c", "c"), ("r", "r"), ("u", "w"), ("d", "d")) if b not in no)
            return self.env["ir.access"].create({
                "name": name, "model_id": model.id, "group_id": groups[:1].id, "operation": operation,
                "domain": domain})
        return self.env["ir.rule"].create({
            "name": name, "model_id": model.id, "domain_force": domain, "groups": [(6, 0, groups.ids)],
            "perm_read": "r" not in no, "perm_write": "w" not in no,
            "perm_create": "c" not in no, "perm_unlink": "d" not in no})

    def _download(self, result):
        """Bytes of the file the download action points to."""
        self.assertEqual(result["type"], "ir.actions.act_url")
        att_id = int(re.search(r"/web/content/(\d+)/", result["url"]).group(1))
        raw = self.env["ir.attachment"].browse(att_id).raw
        return getattr(raw, "content", raw)  # Odoo 20 returns a BinaryValue

    def _report(self, **vals):
        vals.setdefault("only_accessible", False)
        report = self.env["nq.access.report"].create(vals)
        report.action_generate()
        return report

    # -- by user ----------------------------------------------------------
    def test_user_report_matches_odoo_access_check(self):
        for user in (self.basic, self.manager, self.admin):
            report = self._report(mode="user", user_id=user.id)
            self.assertTrue(report.model_line_ids)
            for line in report.model_line_ids:
                for op, flag in (("read", line.can_read), ("write", line.can_write),
                                 ("create", line.can_create), ("unlink", line.can_unlink)):
                    self.assertEqual(
                        bool(flag), bool(has_access(user, line.model_name, op)),
                        "%s %s for %s" % (op, line.model_name, user.login))

    def test_known_access_values(self):
        by_model = {l.model_name: l for l in self._report(mode="user", user_id=self.basic.id).model_line_ids}
        partner = by_model["res.partner"]
        self.assertTrue(partner.can_read)
        self.assertFalse(partner.can_create)
        self.assertFalse(by_model["ir.config_parameter"].can_read)
        manager = {l.model_name: l for l in self._report(mode="user", user_id=self.manager.id).model_line_ids}
        self.assertTrue(manager["res.partner"].can_create)
        self.assertTrue(manager["res.partner"].can_write)
        self.assertIn("Contact", manager["res.partner"].granted_by)

    def test_only_accessible_hides_models_without_access(self):
        full = self._report(mode="user", user_id=self.basic.id)
        short = self._report(mode="user", user_id=self.basic.id, only_accessible=True)
        self.assertLess(len(short.model_line_ids), len(full.model_line_ids))
        for line in short.model_line_ids:
            self.assertTrue(line.can_read or line.can_write or line.can_create or line.can_unlink)
        self.assertNotIn("ir.config_parameter", short.model_line_ids.mapped("model_name"))

    def test_record_rules_are_listed_for_the_right_users(self):
        glob = self._rule("NQ global rule", "[('id', '>', 0)]")
        self._rule("NQ system only rule", groups=self.env.ref("base.group_system"), no="w")
        mine = self._rule("NQ manager rule", groups=self.group_pm, no="d")
        basic = {l.model_name: l for l in self._report(mode="user", user_id=self.basic.id).model_line_ids}
        manager = {l.model_name: l for l in self._report(mode="user", user_id=self.manager.id).model_line_ids}
        self.assertIn(glob.name, basic["res.partner"].rule_names)
        self.assertNotIn("NQ system only rule", basic["res.partner"].rule_names)
        self.assertNotIn(mine.name, basic["res.partner"].rule_names)
        self.assertIn(mine.name + " (RWC)", manager["res.partner"].rule_names)
        self.assertEqual(manager["res.partner"].rule_count, basic["res.partner"].rule_count + 1)
        # archived rules do not apply
        glob.active = False
        again = {l.model_name: l for l in self._report(mode="user", user_id=self.basic.id).model_line_ids}
        self.assertNotIn(glob.name, again["res.partner"].rule_names)

    def test_menus_match_what_the_user_sees(self):
        Menu = self.env["ir.ui.menu"]
        gfield = "group_ids" if "group_ids" in Menu._fields else "groups_id"
        hidden = Menu.create({
            "name": "NQ Admin Only", "action": "ir.actions.act_window,%d" % self.env.ref("base.action_res_users").id,
            gfield: [(6, 0, self.env.ref("base.group_system").ids)]})
        basic = self._report(mode="user", user_id=self.basic.id)
        expected = Menu.with_user(self.basic)._visible_menu_ids()
        self.assertEqual(set(basic.menu_ids.mapped("menu_id").ids), set(expected))
        self.assertTrue(basic.menu_ids)
        self.assertNotIn(hidden.id, basic.menu_ids.mapped("menu_id").ids)
        admin = self._report(mode="user", user_id=self.admin.id)
        self.assertIn(hidden.id, admin.menu_ids.mapped("menu_id").ids)
        self.assertIn("NQ Admin Only", admin.menu_ids.mapped("path"))

    def test_groups_are_listed(self):
        report = self._report(mode="user", user_id=self.manager.id)
        self.assertIn(self.group_pm.display_name, report.group_names.split("\n"))

    # -- by model -------------------------------------------------------------
    def test_model_report_matches_odoo_access_check(self):
        report = self._report(mode="model", model_id=self.partner_model.id)
        users = {l.user_id: l for l in report.user_line_ids}
        self.assertIn(self.basic, users)
        self.assertIn(self.manager, users)
        for user, line in users.items():
            for op, flag in (("read", line.can_read), ("write", line.can_write),
                             ("create", line.can_create), ("unlink", line.can_unlink)):
                self.assertEqual(bool(flag), bool(has_access(user, "res.partner", op)), (user.login, op))
        self.assertFalse(users[self.basic].can_create)
        self.assertTrue(users[self.manager].can_create)
        self.assertEqual(users[self.basic].user_type, "Internal")

    def test_model_report_lists_access_lines_and_rules(self):
        self._rule("NQ detail rule", "[('id', '>', 0)]")
        report = self._report(mode="model", model_id=self.partner_model.id)
        acls = report.detail_ids.filtered(lambda d: d.kind == "acl")
        if "ir.access" in self.env:
            expected = self.env["ir.access"].search(
                [("model_id", "=", self.partner_model.id), ("active", "=", True), ("domain", "in", [False, ""])])
        else:
            expected = self.env["ir.model.access"].search(
                [("model_id", "=", self.partner_model.id), ("active", "=", True)])
        self.assertEqual(len(acls), len(expected))
        self.assertTrue(acls)
        rule = report.detail_ids.filtered(lambda d: d.kind == "rule" and d.name == "NQ detail rule")
        self.assertEqual(len(rule), 1)
        self.assertEqual(rule.groups_text, "Everyone (global rule)")
        self.assertEqual(rule.domain, "[('id', '>', 0)]")

    def test_inactive_users_are_not_listed(self):
        self.basic.active = False
        report = self._report(mode="model", model_id=self.partner_model.id)
        self.assertNotIn(self.basic, report.user_line_ids.mapped("user_id"))

    # -- read-only guarantee -----------------------------------------------------
    def test_report_changes_no_security_data(self):
        def snapshot():
            return (
                self.env["ir.access" if "ir.access" in self.env else "ir.model.access"].search_count([]),
                self.env["ir.rule"].search_count([]) if "ir.rule" in self.env else 0,
                self.env["res.groups"].search_count([]),
                sorted(self.basic.read(["group_ids" if "group_ids" in self.basic._fields else "groups_id"])[0].items()),
            )
        before = snapshot()
        self._report(mode="user", user_id=self.manager.id).action_export_xlsx()
        self._report(mode="model", model_id=self.partner_model.id).action_export_xlsx()
        self.assertEqual(before, snapshot())

    # -- XLSX ----------------------------------------------------------------------
    def test_xlsx_user_report(self):
        report = self._report(mode="user", user_id=self.manager.id)
        result = report.action_export_xlsx()
        self.assertIn("/access_report_nq_manager.xlsx", result["url"])
        sheets = read_xlsx(self._download(result))
        self.assertEqual(list(sheets), ["Summary", "Models", "Menus"])
        models = sheets["Models"]
        self.assertEqual(models[0]["A"], "Model")
        self.assertEqual(len(models) - 1, len(report.model_line_ids))
        partner = next(r for r in models[1:] if r.get("B") == "res.partner")
        line = report.model_line_ids.filtered(lambda l: l.model_name == "res.partner")
        self.assertEqual(partner["C"], "Yes" if line.can_read else "-")
        self.assertEqual(partner["E"], "Yes" if line.can_create else "-")
        self.assertEqual(int(partner["G"]), line.rule_count)
        self.assertEqual(len(sheets["Menus"]) - 1, len(report.menu_ids))
        summary = " ".join(str(v) for row in sheets["Summary"] for v in row.values())
        self.assertIn("nq_manager", summary)

    def test_xlsx_model_report(self):
        report = self._report(mode="model", model_id=self.partner_model.id)
        sheets = read_xlsx(self._download(report.action_export_xlsx()))
        self.assertEqual(list(sheets), ["Summary", "Users", "Access lines and rules"])
        self.assertEqual(len(sheets["Users"]) - 1, len(report.user_line_ids))
        self.assertEqual(len(sheets["Access lines and rules"]) - 1, len(report.detail_ids))

    def test_export_generates_when_needed(self):
        report = self.env["nq.access.report"].create({"mode": "user", "user_id": self.basic.id})
        result = report.action_export_xlsx()
        self.assertTrue(report.generated)
        self.assertEqual(self._download(result)[:2], b"PK")
        again = report.action_export_xlsx()  # only the latest file is kept
        left = self.env["ir.attachment"].search([("description", "=", "nq_access_report")])
        self.assertEqual(len(left), 1)
        self.assertEqual(self._download(again)[:2], b"PK")

    # -- who can use the report ----------------------------------------------------------
    def test_only_administrators_can_use_the_report(self):
        with self.assertRaises(AccessError):
            self.env["nq.access.report"].with_user(self.manager).create({"mode": "user", "user_id": self.basic.id})
        report = self._report(mode="user", user_id=self.basic.id)
        with self.assertRaises(AccessError):
            report.with_user(self.manager).read(["summary"])
        with self.assertRaises(AccessError):
            report.model_line_ids[:1].with_user(self.manager).read(["model_name"])
        with self.assertRaises(AccessError):
            report.with_user(self.manager).action_export_xlsx()

    def test_errors_without_target(self):
        from odoo.exceptions import UserError
        with self.assertRaises(UserError):
            self.env["nq.access.report"].create({"mode": "user"}).action_generate()
        with self.assertRaises(UserError):
            self.env["nq.access.report"].create({"mode": "model"}).action_generate()
