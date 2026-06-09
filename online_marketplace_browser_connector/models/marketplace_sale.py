from odoo import fields, models


class OnlineMarketplaceSale(models.Model):
    _name = "online.marketplace.sale"
    _description = "Online Marketplace Sale"
    _order = "order_date desc, id desc"

    account_id = fields.Many2one(
        "online.marketplace.account",
        required=True,
        ondelete="cascade",
        index=True,
    )
    company_id = fields.Many2one(
        related="account_id.company_id",
        store=True,
        index=True,
    )
    marketplace = fields.Selection(
        related="account_id.marketplace",
        store=True,
        index=True,
    )
    shop_name = fields.Char(related="account_id.name", store=True)
    order_ref = fields.Char(string="Nomor Pesanan", required=True, index=True)
    source_key = fields.Char(required=True, index=True)
    order_date = fields.Datetime(string="Tanggal Pesanan", index=True)
    buyer_name = fields.Char(string="Pembeli")
    product_name = fields.Char(string="Produk")
    sku = fields.Char(string="SKU")
    quantity = fields.Float(string="Qty", default=1)
    gross_amount = fields.Monetary(string="Penjualan Bruto")
    discount_amount = fields.Monetary(string="Diskon")
    fee_amount = fields.Monetary(string="Biaya Marketplace")
    net_amount = fields.Monetary(string="Penjualan Neto")
    currency_id = fields.Many2one(
        "res.currency",
        related="company_id.currency_id",
        store=True,
    )
    status = fields.Char()
    source = fields.Selection(
        [("export", "Export Seller Center"), ("screen", "Tampilan Seller Center")],
        required=True,
        default="export",
    )
    raw_data = fields.Text(string="Data Asli", groups="base.group_system")
    synced_at = fields.Datetime(default=fields.Datetime.now, required=True)

    _sql_constraints = [
        (
            "account_source_key_unique",
            "unique(account_id, source_key)",
            "Baris transaksi marketplace ini sudah pernah diimpor.",
        )
    ]
