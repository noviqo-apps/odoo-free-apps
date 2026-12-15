from collections import defaultdict

from odoo import api, models


class IrActionsActions(models.Model):
    _inherit = "ir.actions.actions"

    @api.model
    def get_bindings(self, model_name):
        """Add "Export to Excel" to the Action menu of every list view."""
        result = super().get_bindings(model_name)
        entry = self.env["nq.excel.export"]._binding_entry(model_name)
        if not entry:
            return result
        # a defaultdict: Odoo 14/15 read result["report"] without checking that the key exists
        result = defaultdict(list, {key: list(value) for key, value in result.items()})
        actions = result["action"]
        if not any(a.get("id") == entry["id"] for a in actions):
            actions.append(entry)
        return result
