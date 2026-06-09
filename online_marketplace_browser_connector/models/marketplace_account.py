import base64
import csv
import hashlib
import io
import json
import logging
import os
import re
import tempfile
import time
from datetime import datetime
from pathlib import Path

from cryptography.fernet import Fernet, InvalidToken
from dateutil import parser as date_parser
from openpyxl import load_workbook
from selenium import webdriver
from selenium.common.exceptions import (
    ElementNotInteractableException,
    StaleElementReferenceException,
    TimeoutException,
    WebDriverException,
)
from selenium.webdriver.common.by import By
from selenium.webdriver.edge.options import Options
from selenium.webdriver.edge.service import Service
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

from odoo import _, api, fields, models
from odoo.exceptions import UserError, ValidationError


_logger = logging.getLogger(__name__)


LOGIN_URLS = {
    "shopee": "https://accounts.shopee.co.id/seller/login",
    "tokopedia": "https://seller-id.tokopedia.com/account/login",
}
REPORT_URLS = {
    "shopee": "https://seller.shopee.co.id/portal/sale/order",
    "tokopedia": "https://seller-id.tokopedia.com/order",
}

HEADER_ALIASES = {
    "order_ref": [
        "no. pesanan",
        "nomor pesanan",
        "order id",
        "order no",
        "order number",
        "id pesanan",
    ],
    "order_date": [
        "waktu pesanan dibuat",
        "tanggal pesanan",
        "order creation date",
        "created time",
        "order date",
    ],
    "buyer_name": ["username pembeli", "nama pembeli", "buyer username", "buyer name"],
    "product_name": ["nama produk", "product name", "product"],
    "sku": ["nomor referensi sku", "sku induk", "seller sku", "sku"],
    "quantity": ["jumlah", "quantity", "qty"],
    "gross_amount": [
        "total harga produk",
        "subtotal produk",
        "gross sales",
        "gross amount",
        "order amount",
    ],
    "discount_amount": [
        "diskon",
        "seller discount",
        "discount amount",
        "total discount",
    ],
    "fee_amount": [
        "biaya administrasi",
        "biaya layanan",
        "marketplace fee",
        "service fee",
        "commission fee",
    ],
    "net_amount": [
        "total pembayaran",
        "penghasilan pesanan",
        "net sales",
        "net amount",
        "settlement amount",
    ],
    "status": ["status pesanan", "order status", "status"],
}


class OnlineMarketplaceAccount(models.Model):
    _name = "online.marketplace.account"
    _description = "Online Marketplace Account"
    _inherit = ["mail.thread", "mail.activity.mixin"]
    _order = "marketplace, name"

    name = fields.Char(string="Nama Toko", required=True, tracking=True)
    active = fields.Boolean(default=True)
    company_id = fields.Many2one(
        "res.company",
        required=True,
        default=lambda self: self.env.company,
        index=True,
    )
    marketplace = fields.Selection(
        [("shopee", "Shopee"), ("tokopedia", "Tokopedia")],
        required=True,
        tracking=True,
    )
    username = fields.Char(string="Email / Nomor HP / Username", required=True)
    password = fields.Char(
        string="Password Baru",
        store=False,
        groups="online_marketplace_browser_connector.group_marketplace_connector_manager",
    )
    password_encrypted = fields.Text(
        copy=False,
        groups="base.group_system",
    )
    otp_code = fields.Char(
        string="Kode OTP",
        copy=False,
        groups="online_marketplace_browser_connector.group_marketplace_connector_manager",
    )
    session_encrypted = fields.Text(copy=False, groups="base.group_system")
    login_url = fields.Char(required=True)
    report_url = fields.Char(required=True)
    sync_days = fields.Integer(string="Ambil Data Beberapa Hari", default=30, required=True)
    auto_sync = fields.Boolean(string="Sinkronisasi Otomatis", default=False)
    state = fields.Selection(
        [
            ("draft", "Belum Diuji"),
            ("connected", "Terhubung"),
            ("verification", "Perlu OTP / Verifikasi"),
            ("captcha", "Perlu CAPTCHA"),
            ("error", "Error"),
        ],
        default="draft",
        readonly=True,
        tracking=True,
    )
    last_sync = fields.Datetime(readonly=True)
    last_message = fields.Text(readonly=True)
    sale_count = fields.Integer(compute="_compute_sale_count")

    @api.onchange("marketplace")
    def _onchange_marketplace(self):
        for account in self:
            if account.marketplace:
                account.login_url = LOGIN_URLS[account.marketplace]
                account.report_url = REPORT_URLS[account.marketplace]

    @api.constrains("sync_days")
    def _check_sync_days(self):
        for account in self:
            if account.sync_days < 1 or account.sync_days > 365:
                raise ValidationError(_("Rentang sinkronisasi harus antara 1 dan 365 hari."))

    @api.model_create_multi
    def create(self, vals_list):
        for values in vals_list:
            marketplace = values.get("marketplace")
            if marketplace:
                values.setdefault("login_url", LOGIN_URLS[marketplace])
                values.setdefault("report_url", REPORT_URLS[marketplace])
            password = values.pop("password", False)
            if password:
                values["password_encrypted"] = self._encrypt_secret(password)
        return super().create(vals_list)

    def write(self, values):
        values = dict(values)
        password = values.pop("password", False)
        if password:
            values["password_encrypted"] = self._encrypt_secret(password)
            values["session_encrypted"] = False
            values["state"] = "draft"
        return super().write(values)

    def _compute_sale_count(self):
        grouped = self.env["online.marketplace.sale"].read_group(
            [("account_id", "in", self.ids)],
            ["account_id"],
            ["account_id"],
        )
        counts = {item["account_id"][0]: item["account_id_count"] for item in grouped}
        for account in self:
            account.sale_count = counts.get(account.id, 0)

    @api.model
    def _fernet(self):
        params = self.env["ir.config_parameter"].sudo()
        key = params.get_param("online_marketplace_browser_connector.fernet_key")
        if not key:
            key = Fernet.generate_key().decode()
            params.set_param("online_marketplace_browser_connector.fernet_key", key)
        return Fernet(key.encode())

    @api.model
    def _encrypt_secret(self, value):
        return self._fernet().encrypt((value or "").encode()).decode()

    @api.model
    def _decrypt_secret(self, value):
        if not value:
            return ""
        try:
            return self._fernet().decrypt(value.encode()).decode()
        except InvalidToken as exc:
            raise UserError(_("Data rahasia marketplace tidak dapat didekripsi.")) from exc

    def action_test_login(self):
        self.ensure_one()
        result = self._run_browser_sync(test_only=True)
        return self._notification(result)

    def action_sync_now(self):
        self.ensure_one()
        result = self._run_browser_sync(test_only=False)
        return self._notification(result)

    def action_view_sales(self):
        self.ensure_one()
        action = self.env["ir.actions.actions"]._for_xml_id(
            "online_marketplace_browser_connector.action_marketplace_sales"
        )
        action["domain"] = [("account_id", "=", self.id)]
        action["context"] = {"default_account_id": self.id}
        return action

    def _notification(self, message):
        return {
            "type": "ir.actions.client",
            "tag": "display_notification",
            "params": {
                "title": _("Connector Online Shop"),
                "message": message,
                "type": "success" if self.state == "connected" else "warning",
                "sticky": self.state != "connected",
            },
        }

    @api.model
    def _cron_sync_accounts(self):
        for account in self.search([("active", "=", True), ("auto_sync", "=", True)]):
            try:
                account._run_browser_sync(test_only=False)
            except Exception:
                _logger.exception("Marketplace sync failed for account %s", account.display_name)

    def _run_browser_sync(self, test_only=False):
        self.ensure_one()
        if not self.password_encrypted and not self.session_encrypted:
            raise UserError(_("Isi password marketplace terlebih dahulu."))

        download_dir = tempfile.mkdtemp(prefix="odoo_marketplace_")
        driver = False
        try:
            driver = self._create_driver(download_dir)
            self._restore_session(driver)
            self._ensure_logged_in(driver)
            if test_only:
                message = _("Login berhasil dan sesi marketplace telah disimpan.")
                self.write(
                    {
                        "state": "connected",
                        "last_message": message,
                        "otp_code": False,
                    }
                )
                return message

            rows = self._download_or_scrape_sales(driver, download_dir)
            imported = self._upsert_sales(rows)
            message = _(
                "%(count)s baris penjualan diproses dari %(marketplace)s.",
                count=imported,
                marketplace=dict(self._fields["marketplace"].selection)[self.marketplace],
            )
            self.write(
                {
                    "state": "connected",
                    "last_sync": fields.Datetime.now(),
                    "last_message": message,
                    "otp_code": False,
                }
            )
            return message
        except UserError as exc:
            if self.state not in ("verification", "captcha"):
                self.write({"state": "error", "last_message": str(exc)})
            raise
        except Exception as exc:
            _logger.exception("Marketplace browser error for %s", self.display_name)
            message = _("Sinkronisasi gagal: %s") % str(exc)
            self.write({"state": "error", "last_message": message})
            raise UserError(message) from exc
        finally:
            if driver:
                try:
                    driver.quit()
                except Exception:
                    pass
            self._cleanup_directory(download_dir)

    def _create_driver(self, download_dir):
        options = Options()
        options.binary_location = (
            r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
        )
        options.add_argument("--headless=new")
        options.add_argument("--disable-gpu")
        options.add_argument("--no-sandbox")
        options.add_argument("--disable-dev-shm-usage")
        options.add_argument("--window-size=1920,1080")
        options.add_argument("--lang=id-ID")
        options.add_experimental_option(
            "prefs",
            {
                "download.default_directory": download_dir,
                "download.prompt_for_download": False,
                "safebrowsing.enabled": True,
            },
        )
        driver_path = (
            Path(__file__).resolve().parents[1]
            / "static"
            / "bin"
            / "msedgedriver.exe"
        )
        try:
            driver = webdriver.Edge(
                service=Service(executable_path=str(driver_path)),
                options=options,
            )
        except WebDriverException as exc:
            _logger.warning("Bundled EdgeDriver failed, trying Selenium Manager")
            try:
                driver = webdriver.Edge(options=options)
            except WebDriverException as fallback_exc:
                raise UserError(
                    _(
                        "Microsoft Edge WebDriver tidak dapat dijalankan. "
                        "Perbarui driver connector agar sesuai dengan versi Edge server."
                    )
                ) from fallback_exc
        driver.set_page_load_timeout(90)
        return driver

    def _restore_session(self, driver):
        driver.get(self.login_url)
        if not self.session_encrypted:
            return
        try:
            cookies = json.loads(self._decrypt_secret(self.session_encrypted))
            for cookie in cookies:
                cookie.pop("sameSite", None)
                try:
                    driver.add_cookie(cookie)
                except WebDriverException:
                    continue
            driver.get(self.report_url)
        except (ValueError, TypeError):
            self.session_encrypted = False

    def _ensure_logged_in(self, driver):
        if not self._is_login_page(driver):
            self._save_session(driver)
            return

        password = self._decrypt_secret(self.password_encrypted)
        submitted = False
        for _attempt in range(3):
            try:
                self._prepare_login_page(driver)
                username_input, password_input = self._find_login_fields(driver)
                if not username_input or not password_input:
                    self._raise_verification_state(driver)
                    raise UserError(_("Form login marketplace tidak ditemukan."))

                self._replace_input_value(driver, username_input, self.username)
                self._replace_input_value(driver, password_input, password)
                submit = self._find_login_submit(driver, password_input)
                if not submit:
                    raise UserError(_("Tombol login marketplace tidak ditemukan."))
                driver.execute_script("arguments[0].click();", submit)
                submitted = True
                break
            except (StaleElementReferenceException, ElementNotInteractableException):
                time.sleep(1)
        if not submitted:
            raise UserError(_("Form login berubah saat diisi. Silakan coba Test Login lagi."))
        time.sleep(5)

        if self.otp_code:
            otp_input = self._find_first(
                driver,
                [
                    "input[autocomplete='one-time-code']",
                    "input[name*='otp']",
                    "input[placeholder*='verification']",
                    "input[placeholder*='verifikasi']",
                ],
            )
            if otp_input:
                otp_input.send_keys(self.otp_code)
                otp_submit = self._find_first(driver, ["button[type='submit']"])
                if otp_submit:
                    otp_submit.click()
                    time.sleep(5)

        if self._is_login_page(driver):
            self._raise_verification_state(driver)
        self._save_session(driver)

    def _raise_verification_state(self, driver):
        captcha = self._find_visible(
            driver,
            [
                "iframe[src*='captcha']",
                "[class*='captcha']",
                "[id*='captcha']",
                "[class*='slide-verify']",
            ],
            timeout=2,
        )
        if captcha:
            message = _("Marketplace meminta CAPTCHA. Login manual diperlukan.")
            self.write({"state": "captcha", "last_message": message})
            raise UserError(message)
        otp_input = self._find_visible(
            driver,
            [
                "input[autocomplete='one-time-code']",
                "input[name*='otp']",
                "input[name='code']",
                "input[placeholder*='verification']",
                "input[placeholder*='verifikasi']",
                "input[placeholder*='kode']",
            ],
            timeout=2,
        )
        if otp_input:
            message = _("Marketplace meminta OTP. Isi Kode OTP lalu jalankan Test Login lagi.")
            self.write({"state": "verification", "last_message": message})
            raise UserError(message)
        message = _("Login gagal. Periksa ID/password atau verifikasi keamanan marketplace.")
        self.write({"state": "error", "last_message": message})
        raise UserError(message)

    def _is_login_page(self, driver):
        url = (driver.current_url or "").lower()
        if any(part in url for part in ("account/signin", "account/login", "/login")):
            return True
        return bool(
            self._find_visible(
                driver,
                ["input[type='password']", "input[autocomplete='current-password']"],
                timeout=2,
            )
        )

    def _prepare_login_page(self, driver):
        if self.marketplace == "shopee":
            language_buttons = driver.find_elements(
                By.XPATH,
                (
                    "//*[self::button or @role='button']"
                    "[normalize-space(.)='Bahasa Indonesia' or "
                    "normalize-space(.)='English']"
                ),
            )
            for button in language_buttons:
                if button.is_displayed() and button.is_enabled():
                    driver.execute_script("arguments[0].click();", button)
                    deadline = time.time() + 5
                    while time.time() < deadline:
                        try:
                            is_displayed = button.is_displayed()
                        except StaleElementReferenceException:
                            break
                        if not is_displayed:
                            break
                        time.sleep(0.25)
                    break
        elif self.marketplace == "tokopedia" and "@" in (self.username or ""):
            email_input = self._find_visible(driver, ["input[name='email']"], timeout=1)
            if email_input:
                return
            switches = driver.find_elements(
                By.XPATH,
                (
                    "//*[@id='TikTok_Ads_SSO_Login_Email_Panel_Button' or "
                    "normalize-space(.)='Masuk dengan email']"
                ),
            )
            for switch in switches:
                if switch.is_displayed() and switch.is_enabled():
                    driver.execute_script("arguments[0].click();", switch)
                    self._find_visible(driver, ["input[name='email']"], timeout=5)
                    break

    def _save_session(self, driver):
        self.session_encrypted = self._encrypt_secret(json.dumps(driver.get_cookies()))

    def _download_or_scrape_sales(self, driver, download_dir):
        driver.get(self.report_url)
        time.sleep(5)
        if self._is_login_page(driver):
            self._ensure_logged_in(driver)
            driver.get(self.report_url)
            time.sleep(5)

        self._click_export(driver)
        report_file = self._wait_for_download(download_dir)
        if report_file:
            return self._parse_report_file(report_file)
        return self._scrape_visible_sales(driver)

    def _click_export(self, driver):
        labels = ("Export", "Ekspor", "Download", "Unduh")
        for label in labels:
            elements = driver.find_elements(
                By.XPATH,
                (
                    "//*[self::button or self::a or @role='button']"
                    f"[contains(normalize-space(.), '{label}')]"
                ),
            )
            for element in elements:
                if element.is_displayed() and element.is_enabled():
                    try:
                        driver.execute_script("arguments[0].click();", element)
                        time.sleep(3)
                        self._click_export_confirmation(driver)
                        return True
                    except WebDriverException:
                        continue
        return False

    def _click_export_confirmation(self, driver):
        for label in ("Export", "Ekspor", "Download", "Unduh", "Confirm", "Konfirmasi"):
            elements = driver.find_elements(
                By.XPATH,
                (
                    "//*[@role='dialog']//*[self::button or @role='button']"
                    f"[contains(normalize-space(.), '{label}')]"
                ),
            )
            for element in elements:
                if element.is_displayed() and element.is_enabled():
                    try:
                        driver.execute_script("arguments[0].click();", element)
                        time.sleep(2)
                        return
                    except WebDriverException:
                        continue

    def _wait_for_download(self, download_dir, timeout=45):
        deadline = time.time() + timeout
        while time.time() < deadline:
            files = [
                path
                for path in Path(download_dir).glob("*")
                if path.suffix.lower() in (".csv", ".xlsx", ".xls")
                and not path.name.endswith((".crdownload", ".tmp"))
            ]
            if files:
                return max(files, key=lambda item: item.stat().st_mtime)
            time.sleep(1)
        return False

    def _parse_report_file(self, path):
        suffix = path.suffix.lower()
        if suffix == ".csv":
            raw = path.read_bytes()
            text = self._decode_csv(raw)
            sample = text[:4096]
            try:
                dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
            except csv.Error:
                dialect = csv.excel
            rows = list(csv.reader(io.StringIO(text), dialect))
        elif suffix == ".xlsx":
            workbook = load_workbook(path, read_only=True, data_only=True)
            rows = [list(row) for row in workbook.active.iter_rows(values_only=True)]
            workbook.close()
        else:
            raise UserError(_("Format laporan .xls lama belum didukung. Gunakan CSV/XLSX."))
        return self._rows_to_sales(rows, source="export")

    @api.model
    def _decode_csv(self, raw):
        for encoding in ("utf-8-sig", "utf-16", "cp1252", "latin-1"):
            try:
                return raw.decode(encoding)
            except UnicodeDecodeError:
                continue
        return raw.decode("utf-8", errors="replace")

    def _rows_to_sales(self, rows, source):
        header_index = self._find_header_row(rows)
        if header_index is None:
            raise UserError(_("Header laporan penjualan tidak dikenali."))
        headers = [self._normalize_header(value) for value in rows[header_index]]
        mapping = self._map_headers(headers)
        if "order_ref" not in mapping:
            raise UserError(_("Kolom nomor pesanan tidak ditemukan pada laporan."))

        result = []
        for values in rows[header_index + 1 :]:
            if not any(value not in (None, "") for value in values):
                continue
            row = {
                field_name: values[index] if index < len(values) else False
                for field_name, index in mapping.items()
            }
            parsed = self._normalize_sale_row(row, source=source)
            if parsed:
                result.append(parsed)
        return result

    @api.model
    def _find_header_row(self, rows):
        aliases = {
            alias
            for field_aliases in HEADER_ALIASES.values()
            for alias in field_aliases
        }
        best = (None, 0)
        for index, row in enumerate(rows[:30]):
            normalized = {self._normalize_header(value) for value in row}
            score = len(normalized.intersection(aliases))
            if score > best[1]:
                best = (index, score)
        return best[0] if best[1] >= 2 else None

    @api.model
    def _map_headers(self, headers):
        mapping = {}
        for field_name, aliases in HEADER_ALIASES.items():
            for index, header in enumerate(headers):
                if header in aliases or any(alias in header for alias in aliases):
                    mapping[field_name] = index
                    break
        return mapping

    def _scrape_visible_sales(self, driver):
        selectors = [
            "table tbody tr",
            "[data-testid*='order']",
            "[class*='order-card']",
            "[class*='OrderCard']",
        ]
        texts = []
        for selector in selectors:
            elements = driver.find_elements(By.CSS_SELECTOR, selector)
            texts = [element.text.strip() for element in elements if element.text.strip()]
            if texts:
                break
        result = []
        for index, text in enumerate(texts):
            order_match = re.search(
                r"(?:order|pesanan|invoice)\s*(?:id|no|#|:)?\s*([A-Z0-9-]{6,})",
                text,
                re.I,
            )
            amount_matches = re.findall(r"Rp\s*[\d.,]+", text, re.I)
            order_ref = order_match.group(1) if order_match else "SCREEN-%s" % hashlib.sha1(
                text.encode()
            ).hexdigest()[:16]
            result.append(
                self._normalize_sale_row(
                    {
                        "order_ref": order_ref,
                        "product_name": text.splitlines()[0][:200],
                        "net_amount": amount_matches[-1] if amount_matches else 0,
                        "status": text.splitlines()[-1][:100],
                        "raw_data": text,
                        "screen_index": index,
                    },
                    source="screen",
                )
            )
        if not result:
            raise UserError(
                _(
                    "Tidak ada file export atau baris pesanan yang dapat dibaca. "
                    "Periksa URL laporan dan status login."
                )
            )
        return result

    def _normalize_sale_row(self, row, source):
        order_ref = str(row.get("order_ref") or "").strip()
        if not order_ref:
            return False
        product = str(row.get("product_name") or "").strip()
        sku = str(row.get("sku") or "").strip()
        source_key = hashlib.sha256(
            "|".join([order_ref, product, sku, str(row.get("screen_index", ""))]).encode()
        ).hexdigest()
        gross = self._parse_amount(row.get("gross_amount"))
        discount = abs(self._parse_amount(row.get("discount_amount")))
        fee = abs(self._parse_amount(row.get("fee_amount")))
        net = self._parse_amount(row.get("net_amount"))
        if not net:
            net = gross - discount - fee
        return {
            "order_ref": order_ref,
            "source_key": source_key,
            "order_date": self._parse_datetime(row.get("order_date")),
            "buyer_name": str(row.get("buyer_name") or "").strip(),
            "product_name": product,
            "sku": sku,
            "quantity": self._parse_amount(row.get("quantity")) or 1,
            "gross_amount": gross,
            "discount_amount": discount,
            "fee_amount": fee,
            "net_amount": net,
            "status": str(row.get("status") or "").strip(),
            "source": source,
            "raw_data": row.get("raw_data") or json.dumps(row, default=str, ensure_ascii=True),
            "synced_at": fields.Datetime.now(),
        }

    @api.model
    def _parse_amount(self, value):
        if value in (None, False, ""):
            return 0.0
        if isinstance(value, (int, float)):
            return float(value)
        text = re.sub(r"[^\d,.\-()]", "", str(value))
        negative = text.startswith("(") and text.endswith(")")
        text = text.strip("()")
        if "," in text and "." in text:
            if text.rfind(",") > text.rfind("."):
                text = text.replace(".", "").replace(",", ".")
            else:
                text = text.replace(",", "")
        elif "," in text:
            parts = text.split(",")
            text = "".join(parts) if len(parts[-1]) == 3 else text.replace(",", ".")
        elif text.count(".") > 1:
            text = text.replace(".", "")
        elif "." in text and len(text.split(".")[-1]) == 3:
            text = text.replace(".", "")
        try:
            amount = float(text or 0)
        except ValueError:
            return 0.0
        return -amount if negative else amount

    @api.model
    def _parse_datetime(self, value):
        if not value:
            return False
        if isinstance(value, datetime):
            return fields.Datetime.to_string(value)
        try:
            parsed = date_parser.parse(str(value), dayfirst=True, fuzzy=True)
            return fields.Datetime.to_string(parsed.replace(tzinfo=None))
        except (ValueError, TypeError, OverflowError):
            return False

    @api.model
    def _normalize_header(self, value):
        return re.sub(r"\s+", " ", str(value or "").strip().lower())

    def _upsert_sales(self, rows):
        sale_model = self.env["online.marketplace.sale"].sudo()
        count = 0
        for values in rows:
            existing = sale_model.search(
                [
                    ("account_id", "=", self.id),
                    ("source_key", "=", values["source_key"]),
                ],
                limit=1,
            )
            values["account_id"] = self.id
            if existing:
                existing.write(values)
            else:
                sale_model.create(values)
            count += 1
        return count

    @api.model
    def _find_login_fields(self, driver):
        username_selectors = (
            ["input[name='loginKey']"]
            if self.marketplace == "shopee"
            else ["input[name='email']", "input[name='mobile']"]
        )
        username_selectors += [
            "input[name='username']",
            "input[type='email']",
            "input[type='tel']",
            "input[autocomplete='username']",
        ]
        username_input = self._find_visible(driver, username_selectors)
        if not username_input:
            return False, False

        try:
            form = username_input.find_element(By.XPATH, "./ancestor::form[1]")
            passwords = form.find_elements(By.CSS_SELECTOR, "input[type='password']")
            password_input = next(
                (
                    element
                    for element in passwords
                    if element.is_displayed() and element.is_enabled()
                ),
                False,
            )
        except (WebDriverException, StaleElementReferenceException):
            password_input = False
        if not password_input:
            password_input = self._find_visible(
                driver,
                ["input[name='password']", "input[name='pwd']", "input[type='password']"],
            )
        return username_input, password_input

    @api.model
    def _replace_input_value(self, driver, element, value):
        driver.execute_script("arguments[0].focus();", element)
        element.send_keys(Keys.CONTROL, "a")
        element.send_keys(Keys.BACKSPACE)
        element.send_keys(value)

    @api.model
    def _find_login_submit(self, driver, password_input):
        try:
            form = password_input.find_element(By.XPATH, "./ancestor::form[1]")
            buttons = form.find_elements(
                By.CSS_SELECTOR,
                "button, input[type='submit'], [role='button']",
            )
            submit = next(
                (
                    element
                    for element in buttons
                    if element.is_displayed()
                    and element.is_enabled()
                    and (
                        (element.get_attribute("type") or "").lower() == "submit"
                        or (element.text or element.get_attribute("value") or "")
                        .strip()
                        .lower()
                        in ("log in", "login", "masuk")
                    )
                ),
                False,
            )
            if submit:
                return submit
        except (WebDriverException, StaleElementReferenceException):
            pass
        submit = self._find_visible(
            driver,
            [
                "button[type='submit']",
                "input[type='submit']",
                "[data-testid*='login'] button",
                "button[class*='login']",
            ],
            timeout=3,
        )
        if submit:
            return submit
        buttons = driver.find_elements(
            By.XPATH,
            (
                "//*[self::button or self::input or @role='button']"
                "[normalize-space(.)='Log In' or normalize-space(.)='Login' or "
                "normalize-space(.)='Masuk' or @value='Log In' or "
                "@value='Login' or @value='Masuk']"
            ),
        )
        return next(
            (
                element
                for element in buttons
                if element.is_displayed() and element.is_enabled()
            ),
            False,
        )

    @api.model
    def _find_visible(self, driver, selectors, timeout=10):
        deadline = time.time() + timeout
        while time.time() < deadline:
            for selector in selectors:
                try:
                    elements = driver.find_elements(By.CSS_SELECTOR, selector)
                    for element in elements:
                        if element.is_displayed() and element.is_enabled():
                            return element
                except (WebDriverException, StaleElementReferenceException):
                    continue
            time.sleep(0.25)
        return False

    @api.model
    def _find_first(self, driver, selectors, timeout=10):
        return self._find_visible(driver, selectors, timeout=timeout)

    @api.model
    def _cleanup_directory(self, directory):
        try:
            for path in Path(directory).glob("*"):
                if path.is_file():
                    path.unlink()
            os.rmdir(directory)
        except OSError:
            _logger.debug("Unable to remove marketplace temp directory %s", directory)
