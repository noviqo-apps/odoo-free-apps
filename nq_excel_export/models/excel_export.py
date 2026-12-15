import html
import io
import json
import re
from datetime import date, datetime
from urllib.parse import quote

import xlsxwriter
from lxml import etree

from odoo import _, api, fields, models, release
from odoo.exceptions import AccessError, UserError

VERSION = release.version_info[0]
LIST_TYPE = "list" if VERSION >= 18 else "tree"
MAX_ROWS = 50000
SKIP_TYPES = ("binary", "json", "properties", "properties_definition", "image")
NUMERIC = ("integer", "float", "monetary")
ATTACHMENT_TAG = "nq_excel_export"
TRUE_VALUES = ("1", "True", "true")


def html_to_text(value):
    """Plain text of an HTML field value (line breaks kept)."""
    text = re.sub(r"(?i)<br\s*/?>|</p>|</div>|</li>", "\n", value or "")
    text = re.sub(r"<[^>]+>", "", text)
    return re.sub(r"\n{3,}", "\n\n", html.unescape(text)).strip()


class NqExcelExport(models.AbstractModel):
    _name = "nq.excel.export"
    _description = "Excel Export"

    # ------------------------------------------------------------------
    # Action menu binding
    # ------------------------------------------------------------------
    @api.model
    def _can_read(self, model_name):
        Model = self.env[model_name]
        if hasattr(Model, "has_access"):
            return Model.has_access("read")
        return Model.check_access_rights("read", raise_exception=False)

    @api.model
    def _binding_entry(self, model_name):
        """Dict describing the export action for ``model_name`` or False."""
        if not model_name or model_name not in self.env:
            return False
        Model = self.env[model_name]
        if self.env.user.share or Model._transient or Model._abstract \
                or not self._can_read(model_name):
            return False
        action = self.env.ref("nq_excel_export.action_export_xlsx", raise_if_not_found=False)
        if not action:
            return False
        data = action.sudo().read(["name", "binding_view_types"])[0]
        data["binding_view_types"] = "list"
        data["type"] = "ir.actions.server"
        return data

    # ------------------------------------------------------------------
    # Columns of the list view
    # ------------------------------------------------------------------
    @api.model
    def _node_hidden(self, node):
        for attr in ("column_invisible", "invisible"):
            if (node.get(attr) or "").strip() in TRUE_VALUES:
                return True
        modifiers = node.get("modifiers")
        if modifiers:
            try:
                mods = json.loads(modifiers)
            except ValueError:
                mods = {}
            if mods.get("column_invisible") is True or mods.get("invisible") is True:
                return True
        if node.get("optional") == "hide" or node.get("widget") == "handle":
            return True
        return False

    @api.model
    def _list_arch(self, Model):
        try:
            if VERSION >= 16:  # fields_view_get is deprecated from 16
                return Model.get_view(view_type=LIST_TYPE)["arch"]
            return Model.fields_view_get(view_type="tree")["arch"]
        except Exception:  # model without list view
            return False

    @api.model
    def _get_columns(self, Model):
        """Ordered column definitions taken from the default list view."""
        meta = Model.fields_get()
        wanted = []
        arch = self._list_arch(Model)
        if arch:
            root = etree.fromstring(arch.encode() if isinstance(arch, str) else arch)
            for node in root.xpath("./field"):
                name = node.get("name")
                if name in meta and not self._node_hidden(node) and name not in dict(wanted):
                    wanted.append((name, node.get("string")))
        if not wanted:
            wanted = [("display_name" if "display_name" in meta else "id", None)]
        columns = []
        for name, label in wanted:
            info = meta[name]
            if info["type"] in SKIP_TYPES:
                continue
            field = Model._fields.get(name)
            columns.append({
                "name": name,
                "label": label or info.get("string") or name,
                "type": info["type"],
                "selection": dict(info.get("selection") or []) if info["type"] == "selection" else None,
                "digits": (info.get("digits") or [16, 2])[1] if info["type"] == "float" else None,
                "currency_field": (getattr(field, "currency_field", None) or "currency_id")
                if info["type"] == "monetary" else None,
                "relation": info.get("relation"),
            })
        return columns

    # ------------------------------------------------------------------
    # Rows
    # ------------------------------------------------------------------
    @api.model
    def _currency_info(self, ids):
        info = {}
        for cur in self.env["res.currency"].browse(list(ids)).exists():
            info[cur.id] = {
                "symbol": cur.symbol or cur.name or "",
                "position": cur.position or "after",
                "places": cur.decimal_places if "decimal_places" in cur._fields else 2,
            }
        return info

    @api.model
    def _x2many_names(self, relation, ids_by_row):
        all_ids = {i for ids in ids_by_row for i in ids}
        names = {}
        if all_ids:
            try:
                for rec in self.env[relation].browse(list(all_ids)):
                    names[rec.id] = rec.display_name
            except AccessError:
                names = {}
        return names

    @api.model
    def _get_rows(self, Model, columns, records):
        """List of {column name: value}; values are python scalars, dates, or
        (amount, currency_info) tuples for monetary columns."""
        read_names = [c["name"] for c in columns]
        for c in columns:
            cf = c["currency_field"]
            if cf and cf in Model._fields and cf not in read_names:
                read_names.append(cf)
        data = records.read(read_names)
        cur_ids = {
            row[c["currency_field"]][0]
            for c in columns if c["currency_field"]
            for row in data
            if row.get(c["currency_field"])
        }
        currencies = self._currency_info(cur_ids)
        x2many = {}
        for c in columns:
            if c["type"] in ("one2many", "many2many"):
                x2many[c["name"]] = self._x2many_names(c["relation"], [row[c["name"]] or [] for row in data])
        rows = []
        for raw in data:
            row = {}
            for c in columns:
                name, ctype, value = c["name"], c["type"], raw.get(c["name"])
                if ctype == "many2one":
                    value = value[1] if value else ""
                elif ctype in ("one2many", "many2many"):
                    names = x2many.get(name, {})
                    value = ", ".join(names.get(i, str(i)) for i in value or [])
                elif ctype == "selection":
                    value = c["selection"].get(value, "") if value else ""
                elif ctype == "boolean":
                    value = _("Yes") if value else _("No")
                elif ctype == "html":
                    value = html_to_text(value)
                elif ctype == "datetime":
                    if value:
                        value = fields.Datetime.context_timestamp(self, value).replace(tzinfo=None)
                    else:
                        value = ""
                elif ctype == "date":
                    value = value or ""
                elif ctype == "monetary":
                    cur = raw.get(c["currency_field"])
                    value = (value or 0.0, currencies.get(cur[0]) if cur else None)
                elif ctype in ("integer", "float"):
                    value = value or 0
                else:
                    value = value if value else ""
                    if isinstance(value, str):
                        value = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", value)
                row[name] = value
            rows.append(row)
        return rows

    # ------------------------------------------------------------------
    # XLSX writing
    # ------------------------------------------------------------------
    @api.model
    def _money_format(self, cur):
        if not cur:
            return "#,##0.00"
        number = "#,##0" + ("." + "0" * cur["places"] if cur["places"] else "")
        symbol = '"%s"' % (cur["symbol"] or "").replace('"', "")
        if cur["position"] == "before":
            return "%s%s" % (symbol, number)
        return "%s %s" % (number, symbol)

    @api.model
    def _build_xlsx(self, sheet_name, columns, rows, rtl=False):
        """Return the bytes of the workbook. ``rows`` come from ``_get_rows``."""
        buf = io.BytesIO()
        wb = xlsxwriter.Workbook(buf, {"in_memory": True})
        wb.set_properties({"title": sheet_name, "comments": "Created with NOVIQO Excel Export"})
        ws = wb.add_worksheet(re.sub(r"[\[\]:*?/\\]", "", sheet_name)[:31] or "Export")
        if rtl:
            ws.right_to_left()
        base = {"font_size": 11, "valign": "top"}
        head_fmt = wb.add_format(dict(base, bold=True, bg_color="#E8EEF7", bottom=1, valign="vcenter"))
        text_fmt = wb.add_format(base)
        date_fmt = wb.add_format(dict(base, num_format="yyyy-mm-dd", align="left"))
        dt_fmt = wb.add_format(dict(base, num_format="yyyy-mm-dd hh:mm", align="left"))
        total_label = wb.add_format(dict(base, bold=True, top=1))
        cache = {}

        def fmt(num_format, total=False):
            key = (num_format, total)
            if key not in cache:
                props = dict(base, num_format=num_format)
                if total:
                    props.update(bold=True, top=1)
                cache[key] = wb.add_format(props)
            return cache[key]

        widths = [len(c["label"]) + 4 for c in columns]
        for ci, col in enumerate(columns):
            ws.write(0, ci, col["label"], head_fmt)
        ws.set_row(0, 22)
        sums = {c["name"]: 0.0 for c in columns if c["type"] in NUMERIC and c["name"] not in ("id", "sequence")}
        sum_cur = {c["name"]: set() for c in columns if c["type"] == "monetary"}
        sum_fmt = {}
        for ri, row in enumerate(rows, start=1):
            for ci, col in enumerate(columns):
                name, ctype, value = col["name"], col["type"], row[col["name"]]
                if ctype == "monetary":
                    amount, cur = value
                    nf = self._money_format(cur)
                    sum_cur[name].add(nf)
                    sum_fmt[name] = nf
                    ws.write_number(ri, ci, amount, fmt(nf))
                    shown = len("{:,.2f}".format(amount)) + len((cur or {}).get("symbol", "")) + 2
                elif ctype == "float":
                    nf = "#,##0" + ("." + "0" * col["digits"] if col["digits"] else "")
                    ws.write_number(ri, ci, value, fmt(nf))
                    shown = len("{:,.{p}f}".format(value, p=col["digits"] or 0))
                elif ctype == "integer":
                    nf = "0" if name in ("id", "sequence") else "#,##0"
                    ws.write_number(ri, ci, value, fmt(nf))
                    shown = len(str(value)) + 1
                elif ctype == "date" and value:
                    ws.write_datetime(ri, ci, value if isinstance(value, date) else datetime.combine(value, datetime.min.time()), date_fmt)
                    shown = 10
                elif ctype == "datetime" and value:
                    ws.write_datetime(ri, ci, value, dt_fmt)
                    shown = 16
                else:
                    text = str(value) if value != "" else ""
                    ws.write_string(ri, ci, text, text_fmt)
                    shown = max((len(line) for line in text.split("\n")), default=0)
                widths[ci] = max(widths[ci], min(shown + 2, 60))
                if name in sums:
                    sums[name] += value[0] if ctype == "monetary" else value
        for ci, col in enumerate(columns):
            ws.set_column(ci, ci, max(widths[ci], 10))
        last = len(rows)
        ws.freeze_panes(1, 0)
        ws.autofilter(0, 0, last, max(len(columns) - 1, 0))
        if rows and sums:
            total_row = last + 2
            label_done = False
            for ci, col in enumerate(columns):
                name = col["name"]
                if name in sums:
                    letter = xlsxwriter.utility.xl_col_to_name(ci)
                    if col["type"] == "monetary":
                        nf = sum_fmt.get(name) if len(sum_cur[name]) == 1 else "#,##0.00"
                    elif col["type"] == "float":
                        nf = "#,##0" + ("." + "0" * col["digits"] if col["digits"] else "")
                    else:
                        nf = "#,##0"
                    ws.write_formula(total_row, ci, "=SUBTOTAL(109,%s2:%s%d)" % (letter, letter, last + 1),
                                     fmt(nf, True), round(sums[name], 6))
                elif not label_done:
                    ws.write_string(total_row, ci, _("Total"), total_label)
                    label_done = True
        wb.close()
        return buf.getvalue()

    # ------------------------------------------------------------------
    # Entry point used by the server action
    # ------------------------------------------------------------------
    @api.model
    def _export_records(self, model_name, ids=None, domain=None):
        if not model_name or model_name not in self.env:
            raise UserError(_("Select the records to export from a list view."))
        Model = self.env[model_name]
        if not self._can_read(model_name):
            raise AccessError(_("You are not allowed to read %s.") % Model._description)
        if domain:
            records = Model.search(domain, limit=MAX_ROWS + 1)
        else:
            # search() applies the record rules of the current user
            records = Model.search([("id", "in", list(ids or []))], limit=MAX_ROWS + 1)
        if len(records) > MAX_ROWS:
            raise UserError(_("You can export at most %s records at once.") % MAX_ROWS)
        columns = self._get_columns(Model)
        rows = self._get_rows(Model, columns, records)
        lang = self.env["res.lang"]._lang_get(self.env.lang or "en_US")
        rtl = bool(lang and lang.direction == "rtl")
        return self._build_xlsx(Model._description or model_name, columns, rows, rtl), Model

    @api.model
    def export_action(self, model_name, ids=None, domain=None):
        """Build the file for the selected records and return a download action."""
        content, Model = self._export_records(model_name, ids, domain)
        stamp = fields.Datetime.context_timestamp(self, fields.Datetime.now()).strftime("%Y%m%d_%H%M")
        clean = re.sub(r"[^\w\-]+", "_", Model._description or model_name, flags=re.UNICODE).strip("_")
        filename = "%s_%s.xlsx" % (clean or "export", stamp)
        Attachment = self.env["ir.attachment"]
        # keep only the latest file of each user
        Attachment.search([("description", "=", ATTACHMENT_TAG), ("create_uid", "=", self.env.uid)]).unlink()
        attachment = Attachment.create({
            "name": filename,
            "raw": content,
            "description": ATTACHMENT_TAG,
            "mimetype": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        })
        return {
            "type": "ir.actions.act_url",
            "url": "/web/content/%d/%s?download=true" % (attachment.id, quote(filename)),
            "target": "self",
        }
