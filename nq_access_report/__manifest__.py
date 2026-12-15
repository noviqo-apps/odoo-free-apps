{
    "name": "Access Rights Report - Who Can See and Edit What (Free)",
    "summary": "Pick a user and see every model they can read, write, create and delete, the record "
               "rules that apply and the menus they see. Pick a model and see who can access it. "
               "Export to Excel. Read-only. Keywords: access rights report, user permissions, "
               "security audit, who can access, access report, record rules, user access.",
    "version": "15.0.1.0.1",
    "category": "Extra Tools",
    "author": "NOVIQO",
    "website": "https://apps.odoo.com/apps/modules/browse?search=NOVIQO",
    "support": "noviqo.studiotech@gmail.com",
    "license": "LGPL-3",
    "depends": ["base"],
    "data": [
        "security/ir.model.access.csv",
        "views/access_report_views.xml",
    ],
    "images": ["static/description/banner.png"],
    "installable": True,
    "application": False,
}
