import io
import re
from collections import Counter
from urllib.parse import quote

import xlsxwriter

from odoo import _, api, fields, models, release
from odoo.exceptions import UserError
from odoo.tools import float_compare, float_is_zero

LIST_TYPE = "list" if release.version_info[0] >= 18 else "tree"
CHUNK = 5000

# (code, label). The order is the order of the checks on screen, in the summary and in the file.
PROBLEMS = [
    ("sku_missing", "Missing SKU"),
    ("sku_duplicate", "Duplicate SKU"),
    ("sku_spaces", "SKU with leading or trailing spaces"),
    ("barcode_missing", "Missing barcode"),
    ("barcode_duplicate", "Duplicate barcode"),
    ("barcode_digit", "Barcode with a wrong check digit"),
    ("image_missing", "Missing image"),
    ("price_zero", "Sale price is zero"),
    ("cost_above_price", "Cost is higher than the sale price"),
    ("weight_missing", "Missing weight"),
    ("description_missing", "Missing sales description"),
]
ORDER = {code: index for index, (code, _label) in enumerate(PROBLEMS)}


def norm(value):
    """Key used to compare SKUs and barcodes: trimmed and case-insensitive."""
    return (value or "").strip().lower()


def check_digit(body):
    """GS1 check digit of a string of digits (EAN-13 and UPC-A share the same algorithm)."""
    total = sum(int(d) * (3 if i % 2 == 0 else 1) for i, d in enumerate(reversed(body)))
    return (10 - total % 10) % 10


def barcode_digit_problem(barcode):
    """(kind, expected digit) when a 12 (UPC-A) or 13 (EAN-13) digit barcode has a wrong check digit."""
    code = (barcode or "").strip()
    if len(code) in (12, 13) and re.fullmatch(r"[0-9]+", code):
        expected = check_digit(code[:-1])
        if int(code[-1]) != expected:
            return ("EAN-13" if len(code) == 13 else "UPC-A"), expected
    return False


def can_write_products(env):
    """True when the current user may write products (access line; record rules apply per record)."""
    Product = env["product.product"]
    if hasattr(Product, "has_access"):
        return Product.has_access("write")
    return Product.check_access_rights("write", raise_exception=False)


def writable_products(products):
    """The records the current user may write (record rules), without sudo."""
    if hasattr(products, "_filtered_access"):
        return products._filtered_access("write")
    return products._filter_access_rules("write")


class ProductCheckScope(models.AbstractModel):
    _name = "nq.product.check.scope"
    _description = "Product Check Scope"

    only_sellable = fields.Boolean(
        string="Sellable products only", default=True,
        help="Only products that have 'Can be Sold' ticked.")
    category_id = fields.Many2one(
        "product.category", string="Product category",
        help="Leave empty for every category. Sub-categories are included.")
    include_archived = fields.Boolean(
        string="Include archived products",
        help="Also check archived variants (and compare duplicates with them).")

    def _scope_domain(self):
        self.ensure_one()
        domain = []
        if self.only_sellable:
            domain.append(("sale_ok", "=", True))
        if self.category_id:
            domain.append(("categ_id", "child_of", self.category_id.id))
        return domain

    def _products(self, archived=None):
        """Variants as the current user sees them (access rights, record rules and allowed companies)."""
        archived = self.include_archived if archived is None else archived
        return self.env["product.product"].with_context(active_test=not archived)


class ProductCheck(models.TransientModel):
    _name = "nq.product.check"
    _inherit = ["nq.product.check.scope"]
    _description = "Product Data Check"

    name = fields.Char(default=lambda self: _("Product Data Check"), readonly=True)
    do_sku_missing = fields.Boolean(string="Missing SKU (internal reference)", default=True)
    do_sku_duplicate = fields.Boolean(string="Duplicate SKU", default=True)
    do_sku_spaces = fields.Boolean(string="SKU with leading or trailing spaces", default=True)
    do_barcode_missing = fields.Boolean(string="Missing barcode", default=True)
    do_barcode_duplicate = fields.Boolean(string="Duplicate barcode", default=True)
    do_barcode_digit = fields.Boolean(string="Barcode with a wrong check digit (EAN-13, UPC-A)", default=True)
    do_image_missing = fields.Boolean(string="Missing image", default=True)
    do_price_zero = fields.Boolean(string="Sale price is zero", default=True)
    do_cost_above_price = fields.Boolean(string="Cost is higher than the sale price", default=True)
    do_weight_missing = fields.Boolean(string="Missing weight (goods only)", default=True)
    do_description_missing = fields.Boolean(string="Missing sales description", default=True)

    state = fields.Selection([("draft", "Draft"), ("done", "Done")], default="draft", readonly=True)
    total_count = fields.Integer(string="Variants checked", readonly=True)
    problem_count = fields.Integer(string="Variants with a problem", readonly=True)
    ready_count = fields.Integer(string="Ready to sync", readonly=True)
    ready_percent = fields.Float(string="Ready to sync (%)", digits=(16, 1), readonly=True)
    missing_sku_count = fields.Integer(readonly=True)
    summary = fields.Char(string="Result", readonly=True)
    scope_text = fields.Char(string="Checked", readonly=True)
    ready_rule = fields.Text(compute="_compute_ready_rule")
    can_fill = fields.Boolean(compute="_compute_can_fill")
    summary_ids = fields.One2many("nq.product.check.summary", "check_id", string="Problem summary")
    line_ids = fields.One2many("nq.product.check.line", "check_id", string="Problems")

    # ------------------------------------------------------------------
    @api.model
    def _ready_rule_text(self):
        return _("A variant is ready to sync when none of the checks you ran found a problem with it. "
                 "Each variant is counted once, however many problems it has. "
                 "Ready to sync (%) = variants without any problem / variants checked x 100.")

    def _compute_ready_rule(self):
        text = self._ready_rule_text()
        for check in self:
            check.ready_rule = text

    def _compute_can_fill(self):
        allowed = can_write_products(self.env)
        for check in self:
            check.can_fill = allowed

    def _selected(self):
        self.ensure_one()
        return [code for code, _label in PROBLEMS if self["do_" + code]]

    # ------------------------------------------------------------------
    # The checks
    # ------------------------------------------------------------------
    def _compute_lines(self, selected):
        """Run the checks. Returns (variants checked, [line values], {problem: line count},
        variants with a problem, variants without a SKU).

        One search for the variants in scope, one for the catalogue (duplicates are looked for among every
        product the user can see, not only the scope), one search for the images. Everything else is Python
        on those rows: no query per variant."""
        self.ensure_one()
        want = set(selected)
        Product = self._products()
        domain = self._scope_domain()
        read = ["display_name", "categ_id", "default_code", "barcode"]
        if want & {"price_zero", "cost_above_price"}:
            read.append("lst_price")
        if "cost_above_price" in want:
            read.append("standard_price")
        if "weight_missing" in want:
            read += ["weight", "type"]
        if "description_missing" in want:
            read.append("description_sale")
        rows = Product.search_read(domain, read, order="id")

        catalog = rows
        if want & {"sku_duplicate", "barcode_duplicate"} and domain:
            catalog = Product.search_read([], ["default_code", "barcode"])
        sku_used = Counter(norm(r["default_code"]) for r in catalog) if "sku_duplicate" in want else {}
        barcode_used = Counter(norm(r["barcode"]) for r in catalog) if "barcode_duplicate" in want else {}
        no_image = set()
        if "image_missing" in want:
            no_image = set(Product.search(
                domain + [("image_variant_1920", "=", False), ("product_tmpl_id.image_1920", "=", False)]).ids)

        digits = self.env["decimal.precision"].precision_get("Product Price")
        lines = []

        def add(row, code, value="", detail=""):
            lines.append({
                "check_id": self.id, "product_id": row["id"], "product_name": row["display_name"],
                "categ_id": row["categ_id"][0] if row.get("categ_id") else False,
                "sku": row["default_code"] or "", "problem": code, "sequence": ORDER[code],
                "value": value, "detail": detail,
            })

        for row in rows:
            sku, barcode = row["default_code"] or "", row["barcode"] or ""
            sku_key, barcode_key = norm(sku), norm(barcode)
            if "sku_missing" in want and not sku_key:
                add(row, "sku_missing", sku and '"%s"' % sku)
            if "sku_duplicate" in want and sku_key and sku_used[sku_key] > 1:
                add(row, "sku_duplicate", sku, _("Used by %s variants") % sku_used[sku_key])
            if "sku_spaces" in want and sku_key and sku != sku.strip():
                add(row, "sku_spaces", '"%s"' % sku, _("Should be: %s") % sku.strip())
            if "barcode_missing" in want and not barcode_key:
                add(row, "barcode_missing", barcode and '"%s"' % barcode)
            if "barcode_duplicate" in want and barcode_key and barcode_used[barcode_key] > 1:
                add(row, "barcode_duplicate", barcode, _("Used by %s variants") % barcode_used[barcode_key])
            if "barcode_digit" in want and barcode_key:
                bad = barcode_digit_problem(barcode)
                if bad:
                    add(row, "barcode_digit", barcode,
                        _("%(kind)s: the last digit should be %(digit)s") % {"kind": bad[0], "digit": bad[1]})
            if "image_missing" in want and row["id"] in no_image:
                add(row, "image_missing")
            price = row.get("lst_price") or 0.0
            if "price_zero" in want and float_is_zero(price, precision_digits=digits):
                add(row, "price_zero", "%.*f" % (digits, price))
            if "cost_above_price" in want and not float_is_zero(price, precision_digits=digits):
                cost = row.get("standard_price") or 0.0
                if float_compare(cost, price, precision_digits=digits) > 0:
                    add(row, "cost_above_price", "%.*f" % (digits, cost),
                        _("Sale price: %s") % ("%.*f" % (digits, price)))
            if "weight_missing" in want and row.get("type") in ("consu", "product") and not row.get("weight"):
                add(row, "weight_missing", "%s" % (row.get("weight") or 0))
            if "description_missing" in want and not (row.get("description_sale") or "").strip():
                add(row, "description_missing")

        counts = Counter(line["problem"] for line in lines)
        with_problem = len({line["product_id"] for line in lines})
        return len(rows), lines, counts, with_problem, sum(1 for r in rows if not norm(r["default_code"]))

    def action_check(self):
        self.ensure_one()
        selected = self._selected()
        if not selected:
            raise UserError(_("Tick at least one check."))
        self.line_ids.unlink()
        self.summary_ids.unlink()
        total, lines, counts, with_problem, missing_sku = self._compute_lines(selected)
        Line = self.env["nq.product.check.line"]
        for start in range(0, len(lines), CHUNK):
            Line.create(lines[start:start + CHUNK])
        self.env["nq.product.check.summary"].create([{
            "check_id": self.id, "problem": code, "sequence": ORDER[code],
            "count": counts.get(code, 0),
            "percent": round(100.0 * counts.get(code, 0) / total, 1) if total else 0.0,
        } for code in selected])
        ready = total - with_problem
        percent = round(100.0 * ready / total, 1) if total else 0.0
        companies = ", ".join(self.env.companies.mapped("name"))
        self.write({
            "state": "done", "total_count": total, "problem_count": with_problem,
            "ready_count": ready, "ready_percent": percent, "missing_sku_count": missing_sku,
            "scope_text": _("Companies: %s") % companies,
            "summary": _("%(total)s variants checked - %(percent)s%% ready to sync (%(ready)s without any problem)") % {
                "total": total, "percent": percent, "ready": ready},
        })
        return self._reopen()

    def _reopen(self):
        self.ensure_one()
        return {
            "type": "ir.actions.act_window", "name": _("Product Data Check"),
            "res_model": self._name, "res_id": self.id, "view_mode": "form",
            "views": [(False, "form")], "target": "current",
            "context": {"form_view_initial_mode": "edit"},  # Odoo 14-16: open editable, not read-only
        }

    def action_open_lines(self):
        self.ensure_one()
        return {
            "type": "ir.actions.act_window", "name": _("Product problems"),
            "res_model": "nq.product.check.line", "view_mode": LIST_TYPE + ",form",
            "views": [(self.env.ref("nq_product_check.view_nq_product_check_line_full").id, LIST_TYPE),
                      (False, "form")],
            "search_view_id": self.env.ref("nq_product_check.view_nq_product_check_line_search").id,
            "domain": [("check_id", "=", self.id)],
            "context": {"create": False, "edit": False, "delete": False, "search_default_group_problem": 1},
            "target": "current",
        }

    def action_open_fill(self):
        """Open the "Fill missing SKUs" wizard on a saved record: on Odoo 14 to 16 a computed field such as
        ``can_write`` is not computed for a record that is not saved yet, which would hide the buttons."""
        self.ensure_one()
        fill = self.env["nq.product.check.fill"].create({
            "only_sellable": self.only_sellable, "category_id": self.category_id.id,
            "include_archived": self.include_archived, "check_id": self.id,
        })
        return fill._reopen()

    # ------------------------------------------------------------------
    # XLSX
    # ------------------------------------------------------------------
    def _build_xlsx(self):
        self.ensure_one()
        labels = dict(self.env["nq.product.check.line"].fields_get(["problem"])["problem"]["selection"])
        buf = io.BytesIO()
        wb = xlsxwriter.Workbook(buf, {"in_memory": True})
        head = wb.add_format({"bold": True, "bg_color": "#E8EEF7", "bottom": 1, "valign": "vcenter"})
        text = wb.add_format({"valign": "top"})
        bold = wb.add_format({"bold": True})
        wrap = wb.add_format({"text_wrap": True, "valign": "top"})

        info = wb.add_worksheet(_("Summary"))
        info.set_column(0, 0, 38)
        info.set_column(1, 1, 18)
        info.set_column(2, 2, 70)
        info.write_string(0, 0, _("Product Data Check"), bold)
        info.write_string(1, 0, _("Generated"))
        info.write_string(1, 1, str(fields.Datetime.context_timestamp(self, fields.Datetime.now()))[:16])
        info.write_string(2, 0, _("Scope"))
        scope = [_("Sellable products only") if self.only_sellable else _("All products")]
        if self.category_id:
            scope.append(_("Category: %s") % self.category_id.display_name)
        scope.append(_("Archived included") if self.include_archived else _("Archived not included"))
        info.write_string(2, 1, ", ".join(scope))
        info.write_string(3, 0, _("Variants checked"))
        info.write_number(3, 1, self.total_count)
        info.write_string(4, 0, _("Ready to sync (%)"))
        info.write_number(4, 1, self.ready_percent)
        info.write_string(5, 0, _("Rule"))
        info.merge_range(5, 1, 5, 2, self._ready_rule_text(), wrap)
        info.set_row(5, 48)
        info.write_string(7, 0, _("Problem"), head)
        info.write_string(7, 1, _("Variants"), head)
        info.write_string(7, 2, _("% of variants checked"), head)
        for i, summary in enumerate(self.summary_ids.sorted("sequence"), start=8):
            info.write_string(i, 0, labels.get(summary.problem, summary.problem))
            info.write_number(i, 1, summary.count)
            info.write_number(i, 2, summary.percent)

        ws = wb.add_worksheet(_("Problems"))
        headers = [_("Product"), _("SKU"), _("Category"), _("Problem"), _("Current value"), _("Detail")]
        for ci, (h, width) in enumerate(zip(headers, (48, 24, 28, 38, 26, 40))):
            ws.write_string(0, ci, h, head)
            ws.set_column(ci, ci, width)
        ws.set_row(0, 22)
        lines = self.line_ids.sorted(lambda ln: (ln.sequence, ln.id))
        categories = {c.id: c.complete_name or c.name for c in lines.mapped("categ_id")}
        for ri, line in enumerate(lines, start=1):
            for ci, value in enumerate((
                    line.product_name, line.sku, categories.get(line.categ_id.id, ""),
                    labels.get(line.problem, line.problem), line.value, line.detail)):
                ws.write_string(ri, ci, value or "", text)
        ws.freeze_panes(1, 0)
        ws.autofilter(0, 0, max(len(lines), 1), len(headers) - 1)
        wb.close()
        return buf.getvalue()

    def action_export_xlsx(self):
        self.ensure_one()
        if self.state != "done":
            self.action_check()
        filename = "product_data_check.xlsx"
        Attachment = self.env["ir.attachment"]
        # keep only the latest file of this user
        Attachment.search([("description", "=", "nq_product_check"), ("create_uid", "=", self.env.uid)]).unlink()
        attachment = Attachment.create({
            "name": filename, "raw": self._build_xlsx(), "description": "nq_product_check",
            "mimetype": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        })
        return {
            "type": "ir.actions.act_url", "target": "self",
            "url": "/web/content/%s/%s?download=true" % (attachment.id, quote(filename)),
        }


class ProductCheckSummary(models.TransientModel):
    _name = "nq.product.check.summary"
    _description = "Product Data Check Summary"
    _order = "sequence, id"

    check_id = fields.Many2one("nq.product.check", required=True, ondelete="cascade")
    sequence = fields.Integer()
    problem = fields.Selection(PROBLEMS, string="Problem", required=True)
    count = fields.Integer(string="Variants")
    percent = fields.Float(string="% of variants checked", digits=(16, 1))


class ProductCheckLine(models.TransientModel):
    _name = "nq.product.check.line"
    _description = "Product Data Check Line"
    _order = "sequence, id"

    check_id = fields.Many2one("nq.product.check", required=True, ondelete="cascade", index=True)
    sequence = fields.Integer()
    product_id = fields.Many2one("product.product", string="Product", ondelete="cascade")
    product_name = fields.Char(string="Product name")
    sku = fields.Char(string="SKU")
    categ_id = fields.Many2one("product.category", string="Category", ondelete="set null")
    problem = fields.Selection(PROBLEMS, string="Problem", required=True)
    value = fields.Char(string="Current value")
    detail = fields.Char(string="Detail")

    def action_open_product(self):
        self.ensure_one()
        if not self.product_id:
            raise UserError(_("This product no longer exists."))
        return {
            "type": "ir.actions.act_window", "name": self.product_id.display_name,
            "res_model": "product.product", "res_id": self.product_id.id,
            "view_mode": "form", "views": [(False, "form")], "target": "current",
        }
