import io
import logging
import re
import time
import zipfile
from collections import Counter
from unittest.mock import patch
from xml.etree import ElementTree as ET

from odoo import models
from odoo.exceptions import AccessError, UserError
from odoo.tests import TransactionCase, tagged

from ..models.product_check import PROBLEMS, barcode_digit_problem, check_digit

_logger = logging.getLogger(__name__)
NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
PNG = ("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==")
CODES = [code for code, _label in PROBLEMS]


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


def ean13(body12):
    return body12 + str(check_digit(body12))


@tagged("post_install", "-at_install", "nq_product_check")
class TestProductCheck(TransactionCase):
    def setUp(self):
        super().setUp()
        env = self.env
        self.Product = env["product.product"]
        self.Template = env["product.template"]
        Users = env["res.users"]
        gfield = "group_ids" if "group_ids" in Users._fields else "groups_id"
        group_user = env.ref("base.group_user")
        writer_group = env.ref("product.group_product_manager", raise_if_not_found=False) or env.ref(
            "base.group_system")
        self.basic = Users.create({
            "name": "NQ Basic", "login": "nq_pc_basic", "email": "nq_pc_basic@example.com",
            gfield: [(6, 0, group_user.ids)]})
        self.writer = Users.create({
            "name": "NQ Writer", "login": "nq_pc_writer", "email": "nq_pc_writer@example.com",
            gfield: [(6, 0, (group_user | writer_group).ids)]})
        self.categ = env["product.category"].create({"name": "NQ Check Root"})
        self.sub = env["product.category"].create({"name": "NQ Check Sub", "parent_id": self.categ.id})
        self.other_categ = env["product.category"].create({"name": "NQ Check Other"})
        self.seq = 0
        self._build_fixture()

    # ------------------------------------------------------------------
    # Fixture: every product has exactly one problem (the clean one has none)
    # ------------------------------------------------------------------
    def _mk(self, key, categ=None, **over):
        self.seq += 1
        vals = {
            "name": "NQ %s" % key, "categ_id": (categ or self.categ).id, "sale_ok": True,
            "default_code": "NQ-%s" % key.upper(), "barcode": ean13("40063813%04d" % self.seq),
            "image_1920": PNG, "list_price": 10.0, "standard_price": 5.0, "weight": 1.0,
            "description_sale": "A description",
        }
        vals.update(over)
        vals = {k: v for k, v in vals.items() if v is not None}
        for key_, value in list(over.items()):
            if value is None:
                vals[key_] = False
        if vals.get("type") == "service" and "detailed_type" in self.Template._fields:
            vals["detailed_type"] = "service"
        return self.Template.create(vals).product_variant_id

    def _sql(self, product, column, value):
        self.env.flush_all()
        self.env.cr.execute("UPDATE product_product SET %s = %%s WHERE id = %%s" % column, (value, product.id))
        self.env.invalidate_all()

    def _build_fixture(self):
        mk = self._mk
        self.p_ok = mk("ok")
        self.p_nosku = mk("nosku", default_code=None)
        self.p_blank = mk("blank", default_code="   ")
        self.p_dup1 = mk("dup", default_code="NQ-DUP")
        self.p_dup2 = mk("dup2", default_code=" nq-dup ")
        self.p_spaces = mk("spaces", default_code=" NQ-SPACE")
        self.p_nobar = mk("nobar", barcode=None)
        self.p_bar1 = mk("bar1")
        self.p_bar2 = mk("bar2")
        self._sql(self.p_bar2, "barcode", self.p_bar1.barcode + " ")  # same barcode but for a trailing space
        self.p_bad13 = mk("bad13", barcode="4006381333932")
        self.p_bad12 = mk("bad12", barcode="036000291453")
        self.p_upc_ok = mk("upcok", barcode="036000291452")
        self.p_text_bar = mk("textbar", barcode="ABC-123")
        self.p_noimg = mk("noimg", image_1920=None, default_code="=1+1")
        self.p_zero = mk("zero", list_price=0.0)
        self.p_cost = mk("cost", standard_price=20.0)
        self.p_noweight = mk("noweight", weight=0.0)
        self.p_service = mk("service", type="service", weight=0.0)
        self.p_nodesc = mk("nodesc", description_sale=None)
        # in scope through the parent category, outside of scope through another category
        self.p_sub = mk("sub", categ=self.sub, default_code=None)
        self.p_other = mk("other", categ=self.other_categ, default_code=None)
        self.p_archived = mk("archived", default_code=None)
        self.p_archived.active = False
        self.p_nosale = mk("nosale", default_code=None, sale_ok=False)
        self.in_scope = (self.p_ok | self.p_nosku | self.p_blank | self.p_dup1 | self.p_dup2 | self.p_spaces
                         | self.p_nobar | self.p_bar1 | self.p_bar2 | self.p_bad13 | self.p_bad12
                         | self.p_upc_ok | self.p_text_bar | self.p_noimg | self.p_zero | self.p_cost
                         | self.p_noweight | self.p_service | self.p_nodesc | self.p_sub)

    def _check(self, user=None, **vals):
        vals.setdefault("category_id", self.categ.id)
        for code in CODES:
            vals.setdefault("do_" + code, True)
        check = self.env["nq.product.check"].with_user(user).create(vals) if user else \
            self.env["nq.product.check"].create(vals)
        check.action_check()
        return check

    def _by_problem(self, check):
        result = {}
        for line in check.line_ids:
            result[line.problem] = result.get(line.problem, self.Product) | line.product_id
        return result

    # ------------------------------------------------------------------
    # Every check: positive and negative
    # ------------------------------------------------------------------
    def test_every_check_finds_exactly_its_products(self):
        found = self._by_problem(self._check())
        expected = {
            "sku_missing": self.p_nosku | self.p_blank | self.p_sub,
            "sku_duplicate": self.p_dup1 | self.p_dup2,
            "sku_spaces": self.p_dup2 | self.p_spaces,
            "barcode_missing": self.p_nobar,
            "barcode_duplicate": self.p_bar1 | self.p_bar2,
            "barcode_digit": self.p_bad13 | self.p_bad12,
            "image_missing": self.p_noimg,
            "price_zero": self.p_zero,
            "cost_above_price": self.p_cost,
            "weight_missing": self.p_noweight,
            "description_missing": self.p_nodesc,
        }
        for code in CODES:
            self.assertEqual(sorted(found.get(code, self.Product).ids), sorted(expected[code].ids),
                             "problem %s" % code)

    def test_missing_sku_and_whitespace_only_sku(self):
        found = self._by_problem(self._check(do_sku_duplicate=False, do_sku_spaces=False))
        self.assertIn(self.p_nosku, found["sku_missing"])
        self.assertIn(self.p_blank, found["sku_missing"])  # "   " is the same as empty
        self.assertNotIn(self.p_ok, found["sku_missing"])
        self.assertNotIn(self.p_spaces, found["sku_missing"])  # has a SKU, only with a space

    def test_duplicate_sku_is_trimmed_and_case_insensitive(self):
        line = self._check().line_ids.filtered(lambda ln: ln.problem == "sku_duplicate" and ln.product_id == self.p_dup2)
        self.assertEqual(len(line), 1)
        self.assertEqual(line.value, " nq-dup ")
        # a clean product is not reported as duplicate
        self.assertNotIn(self.p_ok, self._by_problem(self._check())["sku_duplicate"])

    def test_duplicate_is_looked_for_in_the_whole_catalogue_not_only_the_scope(self):
        outside = self._mk("outside", categ=self.other_categ, default_code="nq-ok ")
        check = self._check()
        dup = check.line_ids.filtered(lambda ln: ln.problem == "sku_duplicate")
        self.assertEqual(dup.product_id, self.p_dup1 | self.p_dup2 | self.p_ok)
        self.assertNotIn(outside, check.line_ids.product_id)  # reported only for products in scope

    def test_sku_with_spaces_value_shows_the_spaces(self):
        line = self._check().line_ids.filtered(lambda ln: ln.problem == "sku_spaces" and ln.product_id == self.p_spaces)
        self.assertEqual(line.value, '" NQ-SPACE"')
        self.assertIn("NQ-SPACE", line.detail)

    def test_barcode_check_digit(self):
        lines = self._check().line_ids.filtered(lambda ln: ln.problem == "barcode_digit")
        by_product = {ln.product_id: ln for ln in lines}
        self.assertEqual(set(by_product), {self.p_bad13, self.p_bad12})
        self.assertIn("EAN-13", by_product[self.p_bad13].detail)
        self.assertIn("UPC-A", by_product[self.p_bad12].detail)
        self.assertEqual(by_product[self.p_bad13].detail, "EAN-13: the last digit should be 1")  # ...3931 is valid
        self.assertEqual(by_product[self.p_bad12].detail, "UPC-A: the last digit should be 2")
        self.assertNotIn(self.p_upc_ok, lines.product_id)  # valid UPC-A
        self.assertNotIn(self.p_text_bar, lines.product_id)  # not a numeric 12/13 digit code

    def test_check_digit_helper(self):
        self.assertEqual(check_digit("400638133393"), 1)
        self.assertFalse(barcode_digit_problem("4006381333931"))
        self.assertTrue(barcode_digit_problem("4006381333930"))
        self.assertFalse(barcode_digit_problem("036000291452"))
        self.assertTrue(barcode_digit_problem("036000291451"))
        self.assertFalse(barcode_digit_problem("12345678"))  # other lengths are not validated
        self.assertFalse(barcode_digit_problem("ABCDEFGHIJKLM"))
        self.assertFalse(barcode_digit_problem(False))
        self.assertFalse(barcode_digit_problem(" 4006381333931 "))  # spaces are trimmed first

    def test_duplicate_barcode_ignores_spaces(self):
        lines = self._check().line_ids.filtered(lambda ln: ln.problem == "barcode_duplicate")
        self.assertEqual(lines.product_id, self.p_bar1 | self.p_bar2)
        self.assertEqual(set(lines.mapped("detail")), {"Used by 2 variants"})
        self.assertNotIn("barcode_digit", {ln.problem for ln in self._check().line_ids
                                           if ln.product_id == self.p_bar2})  # trimmed before the digit test

    def test_price_cost_weight_description_image_negatives(self):
        found = self._by_problem(self._check())
        self.assertNotIn(self.p_zero, found.get("cost_above_price", self.Product))  # zero price is reported once
        self.assertNotIn(self.p_service, found.get("weight_missing", self.Product))  # goods only
        self.assertNotIn(self.p_ok, sum(found.values(), self.Product))
        cost_line = self._check().line_ids.filtered(lambda ln: ln.problem == "cost_above_price")
        self.assertEqual(cost_line.value, "20.00")
        self.assertEqual(cost_line.detail, "Sale price: 10.00")

    def test_variant_image_counts_as_image(self):
        # a product without template image whose variant has an image is not "missing image"
        self.p_noimg.image_variant_1920 = PNG
        found = self._by_problem(self._check())
        self.assertNotIn(self.p_noimg, found.get("image_missing", self.Product))

    def test_only_selected_checks_run(self):
        check = self._check(**{"do_" + code: code == "sku_missing" for code in CODES})
        self.assertEqual({ln.problem for ln in check.line_ids}, {"sku_missing"})
        self.assertEqual(check.summary_ids.mapped("problem"), ["sku_missing"])
        none = {"do_" + code: False for code in CODES}
        with self.assertRaises(UserError):
            self.env["nq.product.check"].create(dict(none, category_id=self.categ.id)).action_check()

    # ------------------------------------------------------------------
    # Scope
    # ------------------------------------------------------------------
    def test_scope_category_archived_and_sellable(self):
        check = self._check()
        self.assertEqual(check.total_count, len(self.in_scope))
        self.assertNotIn(self.p_other, check.line_ids.product_id)  # other category
        self.assertIn(self.p_sub, check.line_ids.product_id)  # sub-category
        self.assertNotIn(self.p_archived, check.line_ids.product_id)  # archived
        self.assertNotIn(self.p_nosale, check.line_ids.product_id)  # not sellable
        with_archived = self._check(include_archived=True)
        self.assertIn(self.p_archived, with_archived.line_ids.product_id)
        self.assertEqual(with_archived.total_count, len(self.in_scope) + 1)
        everything = self._check(only_sellable=False)
        self.assertIn(self.p_nosale, everything.line_ids.product_id)
        no_categ = self.env["nq.product.check"].create({"only_sellable": True})
        no_categ.action_check()
        self.assertIn(self.p_other, no_categ.line_ids.product_id)  # no category: every category

    def test_summary_and_ready_percentage(self):
        check = self._check()
        counts = Counter(check.line_ids.mapped("problem"))
        self.assertEqual({s.problem: s.count for s in check.summary_ids}, {c: counts.get(c, 0) for c in CODES})
        with_problem = len(check.line_ids.product_id)
        self.assertEqual(check.problem_count, with_problem)
        self.assertEqual(check.ready_count, check.total_count - with_problem)
        self.assertAlmostEqual(check.ready_percent, round(100.0 * check.ready_count / check.total_count, 1), 1)
        # clean: ok, valid UPC-A, free-text barcode (not validated), service without weight
        self.assertEqual(check.ready_count, 4)
        self.assertEqual(set(check.line_ids.product_id.ids),
                         set((self.in_scope - (self.p_ok | self.p_upc_ok | self.p_text_bar | self.p_service)).ids))
        self.assertIn("ready to sync", check.summary)
        self.assertIn("none of the checks you ran found a problem", check.ready_rule)
        percent = {s.problem: s.percent for s in check.summary_ids}
        self.assertAlmostEqual(percent["price_zero"], round(100.0 / check.total_count, 1), 1)

    def test_empty_scope_has_no_division_by_zero(self):
        empty = self.env["product.category"].create({"name": "NQ Empty"})
        check = self._check(category_id=empty.id)
        self.assertEqual((check.total_count, check.ready_percent, len(check.line_ids)), (0, 0.0, 0))

    def test_check_again_replaces_lines(self):
        check = self._check()
        first = len(check.line_ids)
        check.action_check()
        self.assertEqual(len(check.line_ids), first)
        self.assertEqual(self.env["nq.product.check.line"].search_count([("check_id", "=", check.id)]), first)

    # ------------------------------------------------------------------
    # Screens / actions
    # ------------------------------------------------------------------
    def test_full_list_action_and_open_product(self):
        check = self._check()
        action = check.action_open_lines()
        self.assertEqual(action["res_model"], "nq.product.check.line")
        lines = self.env["nq.product.check.line"].search(action["domain"])
        self.assertEqual(lines, check.line_ids)
        # searchable by SKU and product, filter by problem, group by problem
        Line = self.env["nq.product.check.line"]
        self.assertEqual(Line.search(action["domain"] + [("sku", "ilike", "NQ-NOBAR")]).product_id, self.p_nobar)
        self.assertEqual(Line.search(action["domain"] + [("product_name", "ilike", "NQ zero")]).problem, "price_zero")
        if hasattr(Line, "formatted_read_group"):  # 19+
            groups = Line.formatted_read_group(action["domain"], ["problem"], ["__count"])
        else:
            groups = Line.read_group(action["domain"], ["problem"], ["problem"])
        self.assertEqual({g["problem"][0] if isinstance(g["problem"], tuple) else g["problem"] for g in groups},
                         {ln.problem for ln in check.line_ids})
        line = check.line_ids.filtered(lambda ln: ln.product_id == self.p_zero)
        opened = line.action_open_product()
        self.assertEqual((opened["res_model"], opened["res_id"]), ("product.product", self.p_zero.id))
        for xmlid in ("view_nq_product_check_line_full", "view_nq_product_check_line_search"):
            self.assertTrue(self.env.ref("nq_product_check." + xmlid))

    def test_form_view_renders_for_a_normal_user(self):
        check = self._check(user=self.basic)
        view = check.with_user(self.basic).get_view(view_type="form") if hasattr(check, "get_view") else \
            check.with_user(self.basic).fields_view_get(view_type="form")
        self.assertIn("nq-more-apps", view["arch"])
        self.assertIn("nq_shopify", view["arch"])
        for app in ("nq_amazon", "nq_woocommerce", "nq_prestashop"):
            self.assertIn(app, view["arch"])

    # ------------------------------------------------------------------
    # XLSX
    # ------------------------------------------------------------------
    def _download(self, result):
        self.assertEqual(result["type"], "ir.actions.act_url")
        att_id = int(re.search(r"/web/content/(\d+)/", result["url"]).group(1))
        raw = self.env["ir.attachment"].browse(att_id).raw
        return getattr(raw, "content", raw)  # Odoo 20 returns a BinaryValue

    def test_xlsx_content(self):
        check = self._check()
        result = check.action_export_xlsx()
        self.assertIn("/product_data_check.xlsx", result["url"])
        sheets = read_xlsx(self._download(result))
        self.assertEqual(list(sheets), ["Summary", "Problems"])
        summary = {row.get("A"): row for row in sheets["Summary"]}
        self.assertEqual(summary["Variants checked"]["B"], str(check.total_count))
        self.assertEqual(float(summary["Ready to sync (%)"]["B"]), check.ready_percent)
        self.assertIn("none of the checks you ran found a problem", summary["Rule"]["B"])
        self.assertEqual(summary["Missing SKU"]["B"], "3")
        self.assertEqual(summary["Sale price is zero"]["B"], "1")
        rows = sheets["Problems"]
        self.assertEqual([rows[0][c] for c in "ABCDEF"],
                         ["Product", "SKU", "Category", "Problem", "Current value", "Detail"])
        self.assertEqual(len(rows) - 1, len(check.line_ids))
        zero = [r for r in rows if r.get("A") == self.p_zero.display_name]
        self.assertEqual(len(zero), 1)
        self.assertEqual((zero[0]["B"], zero[0]["D"], zero[0]["E"]), ("NQ-ZERO", "Sale price is zero", "0.00"))
        self.assertEqual(zero[0]["C"], "NQ Check Root")
        # a SKU that looks like a formula stays text
        formula = [r for r in rows if r.get("D") == "Missing image"]
        self.assertEqual(formula[0]["B"], "=1+1")

    def test_xlsx_keeps_only_the_latest_file_and_basic_user_can_export(self):
        check = self._check(user=self.basic)
        check.with_user(self.basic).action_export_xlsx()
        check.with_user(self.basic).action_export_xlsx()
        files = self.env["ir.attachment"].search([("description", "=", "nq_product_check"),
                                                  ("create_uid", "=", self.basic.id)])
        self.assertEqual(len(files), 1)

    # ------------------------------------------------------------------
    # Access rights, record rules, companies
    # ------------------------------------------------------------------
    def _rule(self, name, domain, no=""):
        """Global record rule on products. ``no`` lists the operations it does not apply to (r, w, c, d)."""
        model = self.env["ir.model"]._get("product.product")
        if "ir.access" in self.env:  # Odoo 20+
            operation = "".join(a for a, b in (("c", "c"), ("r", "r"), ("u", "w"), ("d", "d")) if b not in no)
            return self.env["ir.access"].create({
                "name": name, "model_id": model.id, "operation": operation, "domain": domain})
        return self.env["ir.rule"].create({
            "name": name, "model_id": model.id, "domain_force": domain,
            "perm_read": "r" not in no, "perm_write": "w" not in no,
            "perm_create": "c" not in no, "perm_unlink": "d" not in no})

    def test_record_rules_are_respected(self):
        self._rule("NQ hide category", "[('categ_id', '!=', %d)]" % self.sub.id)
        check = self._check(user=self.writer)
        self.assertNotIn(self.p_sub, check.line_ids.product_id)
        self.assertEqual(check.total_count, len(self.in_scope) - 1)
        # a user without the rule restriction would see it (admin runs with the rule too, but as sudo-less user)
        self.assertEqual(self._check(user=self.basic).total_count, len(self.in_scope) - 1)

    def test_duplicates_only_among_visible_products(self):
        hidden = self._mk("hidden", categ=self.other_categ, default_code="NQ-OK")
        self._rule("NQ hide other", "[('categ_id', '!=', %d)]" % self.other_categ.id)
        self.assertEqual(hidden.sudo().default_code, "NQ-OK")
        check = self._check(user=self.basic)
        self.assertNotIn(self.p_ok, check.line_ids.filtered(lambda ln: ln.problem == "sku_duplicate").product_id)

    def test_companies(self):
        company_b = self.env["res.company"].create({"name": "NQ Other Company"})
        user = self.env["res.users"].create({
            "name": "NQ Multi", "login": "nq_pc_multi", "email": "nq_pc_multi@example.com",
            "company_id": self.env.company.id, "company_ids": [(6, 0, (self.env.company | company_b).ids)],
            "group_ids" if "group_ids" in self.env["res.users"]._fields else "groups_id":
                [(6, 0, self.env.ref("base.group_user").ids)]})
        product_b = self._mk("compb", company_id=company_b.id, default_code=None)
        Check = self.env["nq.product.check"].with_user(user)
        only_a = Check.with_context(allowed_company_ids=[self.env.company.id]).create({"category_id": self.categ.id})
        only_a.action_check()
        self.assertNotIn(product_b, only_a.line_ids.product_id)
        both = Check.with_context(allowed_company_ids=[self.env.company.id, company_b.id]).create(
            {"category_id": self.categ.id})
        both.action_check()
        self.assertIn(product_b, both.line_ids.product_id)
        self.assertIn(company_b.name, both.scope_text)
        self.assertEqual(both.total_count, only_a.total_count + 1)

    def test_basic_user_can_check_but_not_fill(self):
        check = self._check(user=self.basic)
        self.assertTrue(check.line_ids)
        self.assertFalse(check.with_user(self.basic).can_fill)
        fill = self.env["nq.product.check.fill"].with_user(self.basic).create({"category_id": self.categ.id})
        self.assertFalse(fill.can_write)
        with self.assertRaises(AccessError):
            fill.action_preview()
        self.assertTrue(self._check(user=self.writer).with_user(self.writer).can_fill)

    # ------------------------------------------------------------------
    # Fill missing SKUs
    # ------------------------------------------------------------------
    def _fill(self, user=None, **vals):
        vals.setdefault("category_id", self.categ.id)
        vals.setdefault("prefix", "FILL-")
        Fill = self.env["nq.product.check.fill"]
        return (Fill.with_user(user) if user else Fill).create(vals)

    def test_fill_preview_writes_nothing(self):
        fill = self._fill(user=self.writer)
        before = {p.id: p.default_code for p in self.in_scope}
        fill.action_preview()
        self.assertEqual(fill.state, "preview")
        self.assertEqual({p.id: p.default_code for p in self.in_scope}, before)
        self.assertEqual(fill.planned_count, 3)
        self.assertEqual(set(fill.line_ids.product_id.ids), set((self.p_nosku | self.p_blank | self.p_sub).ids))
        self.assertEqual(sorted(fill.line_ids.mapped("new_sku")), ["FILL-00001", "FILL-00002", "FILL-00003"])
        self.assertEqual(set(fill.line_ids.mapped("status")), {"planned"})

    def test_fill_touches_only_empty_skus(self):
        before = {p.id: p.default_code for p in self.in_scope}
        fill = self._fill(user=self.writer)
        fill.action_preview()
        fill.action_apply()
        self.assertEqual((fill.state, fill.done_count, fill.skipped_count), ("done", 3, 0))
        for product in self.in_scope - (self.p_nosku | self.p_blank | self.p_sub):
            self.assertEqual(product.default_code, before[product.id])
        self.assertEqual(self.p_ok.default_code, "NQ-OK")
        self.assertEqual(self.p_dup2.default_code, " nq-dup ")  # duplicates and spaces are not "empty"
        self.assertEqual(self.p_spaces.default_code, " NQ-SPACE")
        for product in (self.p_nosku, self.p_blank, self.p_sub):
            self.assertTrue(product.default_code.startswith("FILL-"))
        self.assertEqual(self.p_other.default_code, False)  # outside the scope
        self.assertEqual(self.p_nosale.default_code, False)
        self.assertEqual(self.p_archived.default_code, False)
        self.assertEqual(set(fill.line_ids.mapped("status")), {"done"})
        again = self._check()
        self.assertEqual(len(again.line_ids.filtered(lambda ln: ln.problem == "sku_missing")), 0)

    def test_fill_avoids_existing_skus_including_archived_and_other_scope(self):
        self._mk("taken1", categ=self.other_categ, default_code="FILL-00001")
        archived = self._mk("taken2", default_code=" fill-00002 ")
        archived.active = False
        fill = self._fill(user=self.writer, padding=5)
        fill.action_preview()
        self.assertEqual(sorted(fill.line_ids.mapped("new_sku")), ["FILL-00003", "FILL-00004", "FILL-00005"])
        # start number, padding and prefix
        fill2 = self._fill(user=self.writer, prefix=" ABC ", start_number=10, padding=3)
        fill2.action_preview()
        self.assertEqual(sorted(fill2.line_ids.mapped("new_sku")), ["ABC010", "ABC011", "ABC012"])
        self.assertEqual(fill2.example, "ABC010")

    def test_fill_include_archived_and_sellable_scope(self):
        fill = self._fill(user=self.writer, include_archived=True, only_sellable=False)
        fill.action_preview()
        self.assertEqual(set(fill.line_ids.product_id.ids), set(
            (self.p_nosku | self.p_blank | self.p_sub | self.p_archived | self.p_nosale).ids))

    def test_fill_refused_without_write_access(self):
        fill = self._fill(user=self.basic)
        with self.assertRaises(AccessError):
            fill.action_preview()
        with self.assertRaises(AccessError):
            fill.action_apply()
        self.assertFalse(self.p_nosku.default_code)
        # the preview made by a manager cannot be applied by a user without write access either
        manager_fill = self._fill(user=self.writer)
        manager_fill.action_preview()
        with self.assertRaises(AccessError):
            manager_fill.with_user(self.basic).action_apply()
        self.assertFalse(self.p_nosku.default_code)

    def test_fill_respects_write_record_rules(self):
        self._rule("NQ no write in sub", "[('categ_id', '!=', %d)]" % self.sub.id, no="r")
        fill = self._fill(user=self.writer)
        fill.action_preview()
        self.assertNotIn(self.p_sub, fill.line_ids.product_id)
        self.assertEqual(fill.planned_count, 2)

    def test_fill_needs_a_fresh_preview(self):
        fill = self._fill(user=self.writer)
        with self.assertRaises(UserError):
            fill.action_apply()  # no preview yet
        fill.action_preview()
        fill.prefix = "CHANGED-"
        with self.assertRaises(UserError):
            fill.action_apply()  # settings changed after the preview
        fill.action_preview()
        fill.action_apply()
        self.assertTrue(self.p_nosku.default_code.startswith("CHANGED-"))

    def test_fill_skips_what_changed_after_the_preview(self):
        fill = self._fill(user=self.writer)
        fill.action_preview()
        planned = {ln.product_id: ln.new_sku for ln in fill.line_ids}
        self.p_nosku.default_code = "NQ-MANUAL"  # somebody filled it meanwhile
        self._mk("late", categ=self.other_categ, default_code=planned[self.p_blank])  # number taken meanwhile
        fill.action_apply()
        self.assertEqual((fill.done_count, fill.skipped_count), (1, 2))
        self.assertEqual(self.p_nosku.default_code, "NQ-MANUAL")
        self.assertEqual(self.p_blank.default_code, "   ")
        statuses = {ln.product_id: ln.status for ln in fill.line_ids}
        self.assertEqual(statuses[self.p_nosku], "skipped")
        self.assertEqual(statuses[self.p_blank], "skipped")

    def test_fill_bad_settings(self):
        with self.assertRaises(UserError):
            self._fill(user=self.writer, padding=40).action_preview()
        with self.assertRaises(UserError):
            self._fill(user=self.writer, start_number=-1).action_preview()

    def test_open_fill_from_the_check_keeps_the_scope(self):
        check = self._check(user=self.writer, include_archived=True, only_sellable=False)
        action = check.with_user(self.writer).action_open_fill()
        fill = self.env["nq.product.check.fill"].browse(action["res_id"])  # a saved record, not a new one
        self.assertEqual(action["res_model"], "nq.product.check.fill")
        self.assertEqual((fill.category_id, fill.include_archived, fill.only_sellable, fill.check_id),
                         (self.categ, True, False, check))
        self.assertTrue(fill.with_user(self.writer).can_write)

    def test_fill_check_again_opens_the_check(self):
        fill = self._fill(user=self.writer)
        fill.action_preview()
        fill.action_apply()
        action = fill.action_check_again()
        check = self.env["nq.product.check"].browse(action["res_id"])
        self.assertEqual((check.state, check.category_id), ("done", self.categ))

    def test_check_only_reads(self):
        """Running a check (and exporting it) never changes a product."""
        before = {p.id: (p.default_code, p.barcode, p.write_date) for p in self.in_scope}
        check = self._check(user=self.writer)
        check.with_user(self.writer).action_export_xlsx()
        self.assertEqual({p.id: (p.default_code, p.barcode, p.write_date) for p in self.in_scope}, before)

    # ------------------------------------------------------------------
    # Speed
    # ------------------------------------------------------------------
    def test_speed_with_thousands_of_variants(self):
        total = 3000
        categ = self.env["product.category"].create({"name": "NQ Speed"})
        vals = []
        for i in range(total):
            vals.append({
                "name": "NQ speed %d" % i, "categ_id": categ.id, "sale_ok": True,
                # per ten variants: one without SKU, two sharing a SKU, one without barcode, one without price, ...
                "default_code": False if i % 10 == 0 else (
                    "DUP-%d" % (i // 10) if i % 10 in (1, 6) else "SPD-%d" % i),
                "barcode": ean13("55%010d" % i) if i % 10 != 2 else False,
                "list_price": 0.0 if i % 10 == 3 else 10.0, "standard_price": 12.0 if i % 10 == 4 else 5.0,
                "weight": 0.0 if i % 10 == 5 else 1.0,
            })
        started = time.time()
        self.Template.create(vals)
        _logger.info("nq_product_check speed: created %s variants in %.1fs", total, time.time() - started)

        searches = Counter()
        original = models.BaseModel.search

        def counting(this, *args, **kwargs):
            searches[this._name] += 1
            return original(this, *args, **kwargs)

        with patch.object(models.BaseModel, "search", counting):
            started = time.time()
            check = self.env["nq.product.check"].create({"category_id": categ.id})
            check.action_check()
            elapsed = time.time() - started
        _logger.info("nq_product_check speed: checked %s variants in %.1fs (%s lines, %s searches)",
                     total, elapsed, len(check.line_ids), sum(searches.values()))
        self.assertEqual(check.total_count, total)
        self.assertLess(sum(searches.values()), 25, "no search per variant: %s" % searches)
        self.assertLess(elapsed, 60.0)
        self.assertEqual(len(check.line_ids.filtered(lambda ln: ln.problem == "sku_missing")), total // 10)
        self.assertEqual(len(check.line_ids.filtered(lambda ln: ln.problem == "price_zero")), total // 10)
        self.assertEqual(len(check.line_ids.filtered(lambda ln: ln.problem == "barcode_missing")), total // 10)
        self.assertEqual(len(check.line_ids.filtered(lambda ln: ln.problem == "weight_missing")), total // 10)
        self.assertEqual(len(check.line_ids.filtered(lambda ln: ln.problem == "cost_above_price")), total // 10)
        dups = check.line_ids.filtered(lambda ln: ln.problem == "sku_duplicate")
        self.assertEqual(len(dups), total // 5)  # two per ten variants share a SKU
        started = time.time()
        check.action_export_xlsx()
        _logger.info("nq_product_check speed: XLSX of %s lines in %.1fs", len(check.line_ids), time.time() - started)

        fill = self.env["nq.product.check.fill"].create({"category_id": categ.id, "prefix": "FILLSPD-"})
        started = time.time()
        fill.action_preview()
        self.assertEqual(fill.planned_count, total // 10)
        fill.action_apply()
        _logger.info("nq_product_check speed: filled %s SKUs in %.1fs", fill.done_count, time.time() - started)
        self.assertEqual(fill.done_count, total // 10)
