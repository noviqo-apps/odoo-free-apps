import io
import re
from urllib.parse import quote

import xlsxwriter

from odoo import _, api, fields, models, release
from odoo.exceptions import UserError

OPERATIONS = ("read", "write", "create", "unlink")
LIST_TYPE = "list" if release.version_info[0] >= 18 else "tree"


def _user_groups(user):
    """All groups of the user, implied groups included."""
    if "all_group_ids" in user._fields:
        return user.all_group_ids
    return user.groups_id


def _group_label(group):
    return group.display_name or group.name or ""


class AccessReport(models.TransientModel):
    _name = "nq.access.report"
    _description = "Access Rights Report"

    name = fields.Char(default=lambda self: _("Access Rights Report"), readonly=True)
    mode = fields.Selection(
        [("user", "What can a user access?"), ("model", "Who can access a model?")],
        string="Report", required=True, default="user")
    user_id = fields.Many2one("res.users", string="User", domain=[("share", "=", False)])
    model_id = fields.Many2one("ir.model", string="Model", domain=[("transient", "=", False)])
    only_accessible = fields.Boolean(
        string="Hide rows with no access", default=True,
        help="Leave out the models (or users) that have no access at all.")
    generated = fields.Boolean(readonly=True)
    summary = fields.Char(readonly=True)
    group_names = fields.Text(string="Groups of the user", readonly=True)
    # Two views of the same lines: one row per model (user report) or per user (model report).
    model_line_ids = fields.One2many(
        "nq.access.report.line", "report_id", string="Models", domain=[("model_id", "!=", False)])
    user_line_ids = fields.One2many(
        "nq.access.report.line", "report_id", string="Users", domain=[("user_id", "!=", False)])
    menu_ids = fields.One2many("nq.access.report.menu", "report_id", string="Menus")
    detail_ids = fields.One2many("nq.access.report.detail", "report_id", string="Access rules")

    # ------------------------------------------------------------------
    # Access helpers
    # ------------------------------------------------------------------
    @api.model
    def _has_access(self, user, model_name, operation):
        Model = self.env[model_name].with_user(user)
        if hasattr(Model, "has_access"):
            return Model.has_access(operation)
        return Model.check_access_rights(operation, raise_exception=False)

    @api.model
    def _entries(self):
        """{model_id: [entry]}: access lines and record rules, one normalised dict each.

        entry keys: name, groups (res.groups, empty = everyone), read, write, create, unlink,
        domain (str), is_rule (True for a record rule)."""
        index = {}

        def add(model, **entry):
            index.setdefault(model.id, []).append(entry)

        if "ir.access" in self.env:  # Odoo 20+: access lines and record rules are one model
            for acc in self.env["ir.access"].sudo().search([("active", "=", True)]):
                add(acc.model_id, name=acc.name, groups=acc.group_id, read=acc.for_read, write=acc.for_write,
                    create=acc.for_create, unlink=acc.for_unlink, domain=acc.domain or "",
                    is_rule=bool(acc.domain))
        else:
            for acl in self.env["ir.model.access"].sudo().search([("active", "=", True)]):
                add(acl.model_id, name=acl.name, groups=acl.group_id, read=acl.perm_read, write=acl.perm_write,
                    create=acl.perm_create, unlink=acl.perm_unlink, domain="", is_rule=False)
            for rule in self.env["ir.rule"].sudo().search([("active", "=", True)]):
                add(rule.model_id, name=rule.name, groups=rule.groups, read=rule.perm_read,
                    write=rule.perm_write, create=rule.perm_create, unlink=rule.perm_unlink,
                    domain=rule.domain_force or "", is_rule=True)
        return index

    @api.model
    def _entry_ops(self, entry):
        return "".join(
            letter for letter, key in (("R", "read"), ("W", "write"), ("C", "create"), ("D", "unlink"))
            if entry[key]) or "-"

    @api.model
    def _user_row(self, user, model, entries, groups):
        """Access of ``user`` on ``model`` (an ir.model record) or False if the model is unknown."""
        if model.model not in self.env:
            return False
        perms = {op: self._has_access(user, model.model, op) for op in OPERATIONS}
        applied = [e for e in entries if not e["groups"] or e["groups"] & groups]
        granted = [
            _group_label(e["groups"]) if e["groups"] else _("Everyone (no group)")
            for e in applied if not e["is_rule"] and (e["read"] or e["write"] or e["create"] or e["unlink"])
        ]
        rules = [e for e in applied if e["is_rule"]]
        return {
            "can_read": perms["read"], "can_write": perms["write"],
            "can_create": perms["create"], "can_unlink": perms["unlink"],
            "rule_count": len(rules),
            "rule_names": "; ".join("%s (%s)" % (r["name"], self._entry_ops(r)) for r in rules),
            "granted_by": ", ".join(sorted(set(granted))),
        }

    # ------------------------------------------------------------------
    # Generation
    # ------------------------------------------------------------------
    def _generate_user(self):
        user = self.user_id
        if not user:
            raise UserError(_("Choose a user first."))
        groups = _user_groups(user)
        entries = self._entries()
        lines, readable, writable = [], 0, 0
        for model in self.env["ir.model"].sudo().search([("transient", "=", False)], order="name, id"):
            row = self._user_row(user, model, entries.get(model.id, []), groups)
            if not row:
                continue
            if self.only_accessible and not (
                    row["can_read"] or row["can_write"] or row["can_create"] or row["can_unlink"]):
                continue
            readable += row["can_read"]
            writable += row["can_write"]
            row.update(model_id=model.id, model_label=model.name, model_name=model.model, sequence=len(lines))
            lines.append((0, 0, row))
        # same computation as the web client menu: groups, then actions the user may open
        visible = self.env["ir.ui.menu"].with_user(user)._visible_menu_ids()
        menus = self.env["ir.ui.menu"].sudo().browse(list(visible))
        menu_rows = []
        for menu in sorted(menus, key=lambda m: (m.complete_name or "").lower()):
            path = menu.complete_name or menu.name
            menu_rows.append((0, 0, {"menu_id": menu.id, "path": path, "app": path.split("/")[0].strip()}))
        self.write({
            "model_line_ids": lines, "menu_ids": menu_rows,
            "group_names": "\n".join(sorted(_group_label(g) for g in groups)),
            "summary": _("%s models listed, %s readable, %s writable, %s menus visible") % (
                len(lines), readable, writable, len(menu_rows)),
        })

    def _generate_model(self):
        model = self.model_id
        if not model:
            raise UserError(_("Choose a model first."))
        if model.model not in self.env or self.env[model.model]._abstract:
            raise UserError(_("This model has no access rules (abstract or not loaded)."))
        entries = self._entries().get(model.id, [])
        lines, can_read, can_write = [], 0, 0
        for user in self.env["res.users"].sudo().search([("active", "=", True)], order="name, id"):
            row = self._user_row(user, model, entries, _user_groups(user))
            if not row:
                continue
            if self.only_accessible and not (
                    row["can_read"] or row["can_write"] or row["can_create"] or row["can_unlink"]):
                continue
            can_read += row["can_read"]
            can_write += row["can_write"]
            row.update(user_id=user.id, user_type=_("Portal / public") if user.share else _("Internal"),
                       sequence=len(lines))
            lines.append((0, 0, row))
        details = []
        for entry in sorted(entries, key=lambda e: (e["is_rule"], e["name"])):
            details.append((0, 0, {
                "kind": "rule" if entry["is_rule"] else "acl", "name": entry["name"],
                "groups_text": ", ".join(_group_label(g) for g in entry["groups"])
                or (_("Everyone (global rule)") if entry["is_rule"] else _("Everyone (no group)")),
                "domain": entry["domain"],
                "perm_read": entry["read"], "perm_write": entry["write"],
                "perm_create": entry["create"], "perm_unlink": entry["unlink"],
            }))
        self.write({
            "user_line_ids": lines, "detail_ids": details,
            "summary": _("%s users listed, %s can read, %s can write; %s access lines, %s record rules") % (
                len(lines), can_read, can_write,
                sum(1 for e in entries if not e["is_rule"]), sum(1 for e in entries if e["is_rule"])),
        })

    def _reopen(self):
        self.ensure_one()
        return {
            "type": "ir.actions.act_window", "res_model": self._name, "res_id": self.id,
            "view_mode": "form", "target": "current", "name": _("Access Rights Report"),
        }

    def action_generate(self):
        self.ensure_one()
        self.env["nq.access.report.line"].search([("report_id", "=", self.id)]).unlink()
        self.menu_ids.unlink()
        self.detail_ids.unlink()
        self.write({"group_names": False})
        if self.mode == "user":
            self._generate_user()
        else:
            self._generate_model()
        self.generated = True
        return self._reopen()

    def action_open_lines(self):
        self.ensure_one()
        user_mode = self.mode == "user"
        return {
            "type": "ir.actions.act_window", "name": _("Access Rights Report"),
            "res_model": "nq.access.report.line", "view_mode": LIST_TYPE,
            "views": [(self.env.ref("nq_access_report.view_nq_access_report_line_%s_full" %
                                    ("user" if user_mode else "model")).id, LIST_TYPE)],
            "search_view_id": self.env.ref("nq_access_report.view_nq_access_report_line_search").id,
            "domain": [("report_id", "=", self.id)],
            "context": {"create": False, "edit": False, "delete": False},
            "target": "current",
        }

    # ------------------------------------------------------------------
    # XLSX
    # ------------------------------------------------------------------
    def _build_xlsx(self):
        self.ensure_one()
        buf = io.BytesIO()
        wb = xlsxwriter.Workbook(buf, {"in_memory": True})
        head = wb.add_format({"bold": True, "bg_color": "#E8EEF7", "bottom": 1, "valign": "vcenter"})
        text = wb.add_format({"valign": "top"})
        wrap = wb.add_format({"valign": "top", "text_wrap": True})
        yes = wb.add_format({"valign": "top", "align": "center", "font_color": "#15803D", "bold": True})
        no = wb.add_format({"valign": "top", "align": "center", "font_color": "#9CA3AF"})
        bold = wb.add_format({"bold": True})
        yes_t, no_t = _("Yes"), "-"

        def sheet(name, headers, rows, widths, flags=()):
            ws = wb.add_worksheet(re.sub(r"[\[\]:*?/\\]", "", name)[:31])
            for ci, h in enumerate(headers):
                ws.write(0, ci, h, head)
                ws.set_column(ci, ci, widths[ci])
            ws.set_row(0, 22)
            for ri, row in enumerate(rows, start=1):
                for ci, value in enumerate(row):
                    if ci in flags:
                        ws.write(ri, ci, yes_t if value else no_t, yes if value else no)
                    else:
                        ws.write(ri, ci, value if value is not False else "", wrap if ci in (6, 7, 8) else text)
            ws.freeze_panes(1, 0)
            ws.autofilter(0, 0, max(len(rows), 1), len(headers) - 1)
            return ws

        info = wb.add_worksheet(_("Summary"))
        info.set_column(0, 0, 22)
        info.set_column(1, 1, 90)
        info.write(0, 0, _("Access Rights Report"), bold)
        info.write(1, 0, _("Generated"))
        info.write(1, 1, str(fields.Datetime.context_timestamp(self, fields.Datetime.now()))[:16])
        if self.mode == "user":
            info.write(2, 0, _("User"))
            info.write(2, 1, "%s (%s)" % (self.user_id.name, self.user_id.login))
            info.write(3, 0, _("Result"))
            info.write(3, 1, self.summary or "")
            info.write(5, 0, _("Groups"), bold)
            for i, name in enumerate((self.group_names or "").split("\n")):
                info.write(6 + i, 1, name)
            sheet(_("Models"), [_("Model"), _("Technical name"), _("Read"), _("Write"), _("Create"), _("Delete"),
                                _("Record rules"), _("Rule names"), _("Granted by")],
                  [(ln.model_label, ln.model_name, ln.can_read, ln.can_write, ln.can_create, ln.can_unlink,
                    ln.rule_count, ln.rule_names, ln.granted_by) for ln in self.model_line_ids],
                  [34, 34, 8, 8, 8, 8, 14, 50, 50], flags=(2, 3, 4, 5))
            sheet(_("Menus"), [_("Menu"), _("App")],
                  [(m.path, m.app) for m in self.menu_ids], [70, 30])
        else:
            info.write(2, 0, _("Model"))
            info.write(2, 1, "%s (%s)" % (self.model_id.name, self.model_id.model))
            info.write(3, 0, _("Result"))
            info.write(3, 1, self.summary or "")
            sheet(_("Users"), [_("User"), _("Type"), _("Read"), _("Write"), _("Create"), _("Delete"),
                               _("Record rules"), _("Rule names"), _("Granted by")],
                  [(ln.user_id.name, ln.user_type, ln.can_read, ln.can_write, ln.can_create, ln.can_unlink,
                    ln.rule_count, ln.rule_names, ln.granted_by) for ln in self.user_line_ids],
                  [30, 16, 8, 8, 8, 8, 14, 50, 50], flags=(2, 3, 4, 5))
            sheet(_("Access lines and rules"),
                  [_("Kind"), _("Name"), _("Groups"), _("Read"), _("Write"), _("Create"), _("Delete"), _("Domain")],
                  [(_("Access line") if d.kind == "acl" else _("Record rule"), d.name, d.groups_text,
                    d.perm_read, d.perm_write, d.perm_create, d.perm_unlink, d.domain) for d in self.detail_ids],
                  [14, 40, 40, 8, 8, 8, 8, 60], flags=(3, 4, 5, 6))
        wb.close()
        return buf.getvalue()

    def action_export_xlsx(self):
        self.ensure_one()
        if not self.generated:
            self.action_generate()
        base = self.user_id.login if self.mode == "user" else self.model_id.model
        filename = "access_report_%s.xlsx" % re.sub(r"[^\w\-.@]+", "_", base or "report")
        Attachment = self.env["ir.attachment"]
        # keep only the latest file of this administrator
        Attachment.search([("description", "=", "nq_access_report"), ("create_uid", "=", self.env.uid)]).unlink()
        attachment = Attachment.create({
            "name": filename, "raw": self._build_xlsx(), "description": "nq_access_report",
            "mimetype": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        })
        return {
            "type": "ir.actions.act_url", "target": "self",
            "url": "/web/content/%s/%s?download=true" % (attachment.id, quote(filename)),
        }


class AccessReportLine(models.TransientModel):
    _name = "nq.access.report.line"
    _description = "Access Rights Report Line"
    _order = "sequence, id"

    report_id = fields.Many2one("nq.access.report", required=True, ondelete="cascade")
    sequence = fields.Integer()
    user_id = fields.Many2one("res.users", string="User")
    user_type = fields.Char(string="Type")
    model_id = fields.Many2one("ir.model", string="Model record")
    model_label = fields.Char(string="Model")
    model_name = fields.Char(string="Technical name")
    can_read = fields.Boolean(string="Read")
    can_write = fields.Boolean(string="Write")
    can_create = fields.Boolean(string="Create")
    can_unlink = fields.Boolean(string="Delete")
    rule_count = fields.Integer(string="Record rules")
    rule_names = fields.Text(string="Rule names")
    granted_by = fields.Text(string="Granted by")


class AccessReportMenu(models.TransientModel):
    _name = "nq.access.report.menu"
    _description = "Access Rights Report Menu"
    _order = "path, id"

    report_id = fields.Many2one("nq.access.report", required=True, ondelete="cascade")
    menu_id = fields.Many2one("ir.ui.menu", string="Menu record", ondelete="set null")
    path = fields.Char(string="Menu")
    app = fields.Char(string="App")


class AccessReportDetail(models.TransientModel):
    _name = "nq.access.report.detail"
    _description = "Access Rights Report Detail"
    _order = "kind, id"

    report_id = fields.Many2one("nq.access.report", required=True, ondelete="cascade")
    kind = fields.Selection([("acl", "Access line"), ("rule", "Record rule")], string="Kind")
    name = fields.Char(string="Name")
    groups_text = fields.Text(string="Groups")
    domain = fields.Text(string="Domain")
    perm_read = fields.Boolean(string="Read")
    perm_write = fields.Boolean(string="Write")
    perm_create = fields.Boolean(string="Create")
    perm_unlink = fields.Boolean(string="Delete")
