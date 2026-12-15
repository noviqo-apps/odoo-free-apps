from odoo import _, api, fields, models
from odoo.exceptions import AccessError, UserError

from .product_check import can_write_products, norm, writable_products

CHUNK = 5000


class ProductCheckFill(models.TransientModel):
    """The only thing in this app that changes data: give an empty SKU to variants that have none."""
    _name = "nq.product.check.fill"
    _inherit = ["nq.product.check.scope"]
    _description = "Fill Missing SKUs"

    name = fields.Char(default=lambda self: _("Fill missing SKUs"), readonly=True)
    check_id = fields.Many2one("nq.product.check", ondelete="set null")
    prefix = fields.Char(string="Prefix", default="SKU-", help="Put in front of every new SKU, for example SKU-.")
    start_number = fields.Integer(
        string="First number", default=1,
        help="Numbers that would give a SKU already in use (any product you can see, archived too) are skipped.")
    padding = fields.Integer(string="Digits", default=5, help="Numbers are padded with zeros: 5 digits give 00001.")
    state = fields.Selection(
        [("draft", "Settings"), ("preview", "Preview"), ("done", "Done")], default="draft", readonly=True)
    signature = fields.Char(readonly=True)
    planned_count = fields.Integer(string="SKUs to fill", readonly=True)
    done_count = fields.Integer(string="Filled", readonly=True)
    skipped_count = fields.Integer(string="Skipped", readonly=True)
    can_write = fields.Boolean(compute="_compute_can_write")
    example = fields.Char(string="Example", compute="_compute_example")
    line_ids = fields.One2many("nq.product.check.fill.line", "fill_id", string="Preview")

    def _compute_can_write(self):
        allowed = can_write_products(self.env)
        for fill in self:
            fill.can_write = allowed

    @api.depends("prefix", "start_number", "padding")
    def _compute_example(self):
        for fill in self:
            fill.example = fill._sku(max(fill.start_number, 0))

    def _clean_prefix(self):
        return (self.prefix or "").strip()

    def _sku(self, number):
        return "%s%s" % (self._clean_prefix(), str(number).zfill(max(self.padding or 0, 0)))

    def _signature(self):
        return "|".join(str(v) for v in (
            self.only_sellable, self.category_id.id, self.include_archived,
            self._clean_prefix(), self.start_number, self.padding))

    def _ensure_can_write(self):
        if not can_write_products(self.env):
            raise AccessError(_("You are not allowed to change products, so you cannot fill SKUs."))

    def _used_skus(self):
        """Every SKU in use among the products this user can see, archived ones included."""
        rows = self.env["product.product"].with_context(active_test=False).search_read(
            [("default_code", "!=", False)], ["default_code"])
        return {norm(r["default_code"]) for r in rows} - {""}

    def _reopen(self):
        self.ensure_one()
        return {
            "type": "ir.actions.act_window", "name": _("Fill missing SKUs"),
            "res_model": self._name, "res_id": self.id, "view_mode": "form",
            "views": [(False, "form")], "target": "current",
            "context": {"form_view_initial_mode": "edit"},  # Odoo 14-16: open editable, not read-only
        }

    # ------------------------------------------------------------------
    def action_preview(self):
        self.ensure_one()
        self._ensure_can_write()
        if self.start_number < 0 or not 0 <= self.padding <= 12:
            raise UserError(_("The first number cannot be negative and the digits must be between 0 and 12."))
        self.line_ids.unlink()
        Product = self._products()
        rows = Product.search_read(self._scope_domain(), ["default_code"], order="id")
        empty = Product.browse([r["id"] for r in rows if not norm(r["default_code"])])
        empty = writable_products(empty)  # record rules: only what this user may write
        used = self._used_skus()
        number = self.start_number
        vals = []
        for product in empty:
            sku = self._sku(number)
            while norm(sku) in used:
                number += 1
                sku = self._sku(number)
            used.add(norm(sku))
            number += 1
            vals.append({"fill_id": self.id, "product_id": product.id, "new_sku": sku})
        Line = self.env["nq.product.check.fill.line"]
        for start in range(0, len(vals), CHUNK):
            Line.create(vals[start:start + CHUNK])
        self.write({"state": "preview", "signature": self._signature(), "planned_count": len(vals),
                    "done_count": 0, "skipped_count": 0})
        return self._reopen()

    def action_apply(self):
        self.ensure_one()
        self._ensure_can_write()
        if self.state != "preview" or self.signature != self._signature():
            raise UserError(_("The settings changed after the preview. Click Preview again."))
        used = self._used_skus()
        lines = self.line_ids
        Product = self.env["product.product"].with_context(active_test=False)
        current = {r["id"]: r["default_code"] for r in Product.browse(lines.product_id.ids).read(["default_code"])}
        done, skipped = [], []
        for line in lines:
            key = norm(line.new_sku)
            pid = line.product_id.id
            # re-check at the last moment: still empty, and the number was not taken in the meantime
            if not pid or pid not in current or norm(current[pid]) or key in used:
                skipped.append(line.id)
                continue
            Product.browse(pid).write({"default_code": line.new_sku})  # the user's own rights, no sudo
            used.add(key)
            done.append(line.id)
        Line = self.env["nq.product.check.fill.line"]
        Line.browse(done).write({"status": "done"})
        Line.browse(skipped).write({"status": "skipped"})
        self.write({"state": "done", "done_count": len(done), "skipped_count": len(skipped)})
        return self._reopen()

    def action_check_again(self):
        self.ensure_one()
        check = self.env["nq.product.check"].create({
            "only_sellable": self.only_sellable, "category_id": self.category_id.id,
            "include_archived": self.include_archived,
        })
        return check.action_check()


class ProductCheckFillLine(models.TransientModel):
    _name = "nq.product.check.fill.line"
    _description = "Fill Missing SKUs Line"
    _order = "id"

    fill_id = fields.Many2one("nq.product.check.fill", required=True, ondelete="cascade", index=True)
    product_id = fields.Many2one("product.product", string="Product", ondelete="cascade")
    new_sku = fields.Char(string="New SKU")
    status = fields.Selection(
        [("planned", "Planned"), ("done", "Filled"), ("skipped", "Skipped")], default="planned", string="Status")
