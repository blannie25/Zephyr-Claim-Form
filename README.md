# Zephyr-Claim-Form
Zephyr Claim form generator to enter number of bottles wanting to file claim with Zephyr on 
import os
import sys
import tempfile
import textwrap
from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP

import pandas as pd
from PIL import Image, ImageOps
from reportlab.lib.pagesizes import letter
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas
from tkinter import Tk, StringVar, Text, END, filedialog, messagebox
from tkinter import ttk


# =========================
# CONFIGURATION
# =========================
PRODUCT_FILE = "Items (10).xlsx"
LOGO_FILE = "zephyr_logo.png"      # optional
SIGNATURE_FILE = "signature.jpg"   # optional

OUTPUT_FOLDER = os.path.join(os.path.expanduser("~"), "Documents", "Zephyr Claims")

DEFAULTS = {
    "company_name": "Grand Cru Selections LLC",
    "customer_code": "JREI",
    "contact_person": "James Carroll",
    "contact_email": "jcarroll@grandcruselections.com",
    "phone_number": "917-261-6628",
}

FOOTER_TEXT = """
Please direct any questions to our Customer Service Team at (707) 226-2314 or CustomerService@zephyrexpress.net

Limitation of Liability for Damages: Claims for merchandise lost, broken or damaged by Zephyr Express must be made in writing to Zephyr within 30 days of the date of purported loss. Except for "Breakage or Unexplained Shortages", as discussed below, Zephyr Express shall not be responsible in any way for any alleged defect in or damage to the Customer's cased goods, while in the possession of Zephyr Express, or the consequences thereof. "Breakage" shall not include any stained or torn labels, damaged foil or packaging. The maximum liability to be reimbursed to the Customer for "Breakage or Unexplained Shortages" shall be limited to the wholesale value per case, pro-rated for any partial cases, not to exceed $300.00 per case. Zephyr Express shall have no liability for breakage caused by common carriers, Customer's employees, or earthquakes. Reimbursement for approved breakage or unexplained shortages shall be in the form of an accounts receivable credit memo and immediately applied to open invoices with any remaining credit balance left on account. Please contact our Accounts Receivable department for information on which invoice(s) a particular credit memo is applied to. All of Zephyr's rates and charges are based on this formula for liability. If you require additional coverage, we suggest you contact your insurance provider.
"""


# =========================
# HELPERS
# =========================
def money(value) -> str:
    value = Decimal(str(value)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    return f"${value:,.2f}"


def decimal_two(value) -> Decimal:
    return Decimal(str(value)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def sanitize_filename(text: str) -> str:
    bad = '<>:"/\\|?*'
    for ch in bad:
        text = text.replace(ch, " ")
    return " ".join(text.split())


def prepare_signature_image(src_path: str) -> str:
    """
    Converts photographed signature into a cleaner black/white image for PDF use.
    """
    img = Image.open(src_path).convert("L")
    img = ImageOps.autocontrast(img)

    threshold = 190
    bw = img.point(lambda p: 255 if p > threshold else 0, mode="1")

    temp_path = os.path.join(tempfile.gettempdir(), "zephyr_signature_clean.png")
    bw.save(temp_path)
    return temp_path


def locate_required_files() -> tuple[str, str | None, str | None]:
    base_dir = os.path.dirname(os.path.abspath(sys.argv[0]))

    product_path = os.path.join(base_dir, PRODUCT_FILE)
    signature_path = os.path.join(base_dir, SIGNATURE_FILE) if os.path.exists(os.path.join(base_dir, SIGNATURE_FILE)) else None
    logo_path = os.path.join(base_dir, LOGO_FILE) if os.path.exists(os.path.join(base_dir, LOGO_FILE)) else None

    if not os.path.exists(product_path):
        raise FileNotFoundError(
            "Missing required file: " + PRODUCT_FILE + "\n\n"
            "Place the Excel product file in the same folder as this app/script."
        )

    return product_path, signature_path, logo_path


# =========================
# PRODUCT MASTER
# =========================
class ProductMaster:
    def __init__(self, xlsx_path: str):
        self.xlsx_path = xlsx_path
        self.df = self._load()
        self.code_map = {
            str(row["product_code"]).strip().upper(): row
            for _, row in self.df.iterrows()
            if pd.notna(row["product_code"])
        }

    def _load(self) -> pd.DataFrame:
        raw = pd.read_excel(self.xlsx_path)

        # User mapping:
        # Column A = Product Code
        # Column C = Description
        # Column L = Bottles per Case
        # Wholesale Case Price = Column S * Column L
        df = pd.DataFrame()
        df["product_code"] = raw.iloc[:, 0]
        df["description"] = raw.iloc[:, 2]
        df["bottles_per_case"] = pd.to_numeric(raw.iloc[:, 11], errors="coerce")
        df["unit_cost"] = pd.to_numeric(raw.iloc[:, 18], errors="coerce")
        df["wholesale_case_price"] = df["unit_cost"] * df["bottles_per_case"]

        df = df.dropna(subset=["product_code", "description", "bottles_per_case", "wholesale_case_price"])
        df = df[df["bottles_per_case"] > 0]
        df = df.reset_index(drop=True)
        return df

    def get(self, code: str):
        if not code:
            return None
        return self.code_map.get(code.strip().upper())

    def search_list(self):
        items = []
        for code, row in self.code_map.items():
            items.append(f"{code} - {str(row['description'])}")
        return sorted(items)

    def find_code(self, search_text: str):
        term = search_text.strip().upper()
        if not term:
            return None

        if " - " in search_text:
            code = search_text.split(" - ", 1)[0].strip().upper()
            if code in self.code_map:
                return code

        if term in self.code_map:
            return term

        for code, row in self.code_map.items():
            desc = str(row["description"]).upper()
            if term in code or term in desc:
                return code

        return None


# =========================
# PDF GENERATOR
# =========================
class ZephyrPDFGenerator:
    def __init__(self, signature_path: str | None, logo_path: str | None):
        self.signature_path = signature_path
        self.logo_path = logo_path

    def build_pdf(self, payload: dict, output_path: str):
        os.makedirs(os.path.dirname(output_path), exist_ok=True)

        c = canvas.Canvas(output_path, pagesize=letter)
        width, height = letter

        # Header
        if self.logo_path and os.path.exists(self.logo_path):
            try:
                logo_reader = ImageReader(self.logo_path)
                c.drawImage(
                    logo_reader,
                    40,
                    height - 120,
                    width=145,
                    height=80,
                    preserveAspectRatio=True,
                    mask="auto"
                )
            except Exception:
                pass

        c.setFont("Helvetica-Bold", 18)
        c.drawString(195, height - 55, "Zephyr Express")

        c.setFont("Helvetica", 11)
        c.drawString(195, height - 78, "Damaged Missing Product Claim")

        # Company / claim section
        c.setFont("Helvetica", 10)
        y = height - 145
        gap = 16

        c.drawString(55, y, f"Company Name: {payload['company_name']}")
        y -= gap
        c.drawString(55, y, f"Customer Code: {payload['customer_code']}")
        y -= gap
        c.drawString(55, y, f"Contact Person: {payload['contact_person']}")
        y -= gap
        c.drawString(55, y, f"Email: {payload['contact_email']}")
        y -= gap
        c.drawString(55, y, f"Phone Number: {payload['phone_number']}")
        y -= 28

        c.setFont("Helvetica-Bold", 11)
        c.drawString(55, y, "Claim Details")
        y -= 18

        c.setFont("Helvetica", 10)
        details = [
            ("Date", payload["claim_date"]),
            ("Product Code", payload["product_code"]),
            ("Product Description", payload["description"]),
            ("Bottles per Case", str(payload["bottles_per_case"])),
            ("Wholesale Value per Case", money(payload["wholesale_case_price"])),
            ("Bottle Price", money(payload["bottle_price"])),
            ("Damaged / Missing Bottles", str(payload["damaged_bottles"])),
            ("Partial Case Quantity", str(payload["partial_case_quantity"])),
            ("Claim Amount", money(payload["claim_amount"])),
        ]

        label_x = 55
        value_x = 220

        for label, value in details:
            c.drawString(label_x, y, f"{label}:")
            c.drawString(value_x, y, str(value))
            y -= 16

        y -= 10
        c.setFont("Helvetica-Bold", 11)
        c.drawString(55, y, "Additional Details")
        y -= 18
        c.setFont("Helvetica", 10)

        details_text = payload["additional_details"].strip()
        wrapped_details = []
        for paragraph in details_text.splitlines():
            lines = textwrap.wrap(paragraph, width=90)
            if lines:
                wrapped_details.extend(lines)
            else:
                wrapped_details.append("")

        text_obj = c.beginText(55, y)
        text_obj.setLeading(14)
        for line in wrapped_details:
            text_obj.textLine(line)
        c.drawText(text_obj)

        details_height = max(60, len(wrapped_details) * 14)
        y -= details_height + 20

        # Signature and date
        c.setFont("Helvetica", 10)
        c.drawString(55, y, "Authorized Signature:")

        if self.signature_path and os.path.exists(self.signature_path):
            try:
                clean_sig = prepare_signature_image(self.signature_path)
                sig_reader = ImageReader(clean_sig)
                c.drawImage(sig_reader, 170, y - 10, width=180, height=55, mask="auto")
            except Exception:
                pass

        c.line(170, y - 15, 360, y - 15)

        c.drawString(380, y, "Date:")
        c.drawString(415, y, payload["claim_date"])

        # Footer
        footer_y = 110
        footer_obj = c.beginText(55, footer_y)
        footer_obj.setFont("Helvetica", 7)
        footer_obj.setLeading(9)

        for paragraph in FOOTER_TEXT.strip().split("\n"):
            lines = textwrap.wrap(paragraph, width=110)
            if not lines:
                footer_obj.textLine("")
            else:
                for line in lines:
                    footer_obj.textLine(line)

        c.drawText(footer_obj)
        c.save()


# =========================
# TKINTER APP
# =========================
class ClaimApp:
    def __init__(self, root: Tk, product_master: ProductMaster, signature_path: str | None, logo_path: str | None):
        self.root = root
        self.root.title("Zephyr Express Claim Generator")
        self.root.geometry("820x650")

        self.master = product_master
        self.pdf_gen = ZephyrPDFGenerator(signature_path, logo_path)

        self.product_code = StringVar()
        self.description = StringVar()
        self.bottles_per_case = StringVar()
        self.wholesale_case_price = StringVar()
        self.bottle_price = StringVar()
        self.damaged_bottles = StringVar()
        self.partial_case_quantity = StringVar()
        self.claim_amount = StringVar()
        self.claim_date = StringVar(value=datetime.today().strftime("%m/%d/%Y"))
        self.save_folder = StringVar(value=OUTPUT_FOLDER)

        self._build_ui()
        self._bind_events()

    def _build_ui(self):
        pad = {"padx": 10, "pady": 6}

        frm = ttk.Frame(self.root)
        frm.pack(fill="both", expand=True, padx=14, pady=14)

        title = ttk.Label(frm, text="Zephyr Express Claim Generator", font=("Segoe UI", 16, "bold"))
        title.grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 14))

        ttk.Label(frm, text="Product Search").grid(row=1, column=0, sticky="w", **pad)
        self.code_box = ttk.Combobox(frm, textvariable=self.product_code, values=self.master.search_list(), width=52)
        self.code_box.grid(row=1, column=1, sticky="w", **pad)
        ttk.Button(frm, text="Load Product", command=self.load_product).grid(row=1, column=2, sticky="w", **pad)

        ttk.Label(frm, text="Selected Product Code").grid(row=2, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=self.product_code, width=28).grid(row=2, column=1, sticky="w", **pad)

        ttk.Label(frm, text="Description").grid(row=3, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=self.description, width=62, state="readonly").grid(row=3, column=1, columnspan=2, sticky="we", **pad)

        ttk.Label(frm, text="Bottles per Case").grid(row=4, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=self.bottles_per_case, width=20, state="readonly").grid(row=4, column=1, sticky="w", **pad)

        ttk.Label(frm, text="Wholesale Case Price").grid(row=5, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=self.wholesale_case_price, width=20, state="readonly").grid(row=5, column=1, sticky="w", **pad)

        ttk.Label(frm, text="Bottle Price").grid(row=6, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=self.bottle_price, width=20, state="readonly").grid(row=6, column=1, sticky="w", **pad)

        ttk.Label(frm, text="Damaged / Missing Bottles").grid(row=7, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=self.damaged_bottles, width=20).grid(row=7, column=1, sticky="w", **pad)

        ttk.Label(frm, text="Partial Case Quantity").grid(row=8, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=self.partial_case_quantity, width=20, state="readonly").grid(row=8, column=1, sticky="w", **pad)

        ttk.Label(frm, text="Claim Amount").grid(row=9, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=self.claim_amount, width=20, state="readonly").grid(row=9, column=1, sticky="w", **pad)

        ttk.Label(frm, text="Claim Date").grid(row=10, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=self.claim_date, width=20).grid(row=10, column=1, sticky="w", **pad)

        ttk.Label(frm, text="Additional Details").grid(row=11, column=0, sticky="nw", **pad)
        self.details_box = Text(frm, width=64, height=8)
        self.details_box.grid(row=11, column=1, columnspan=2, sticky="we", **pad)
        self.details_box.insert("1.0", "Enter shipment damage or missing item details here.")

        ttk.Label(frm, text="Save Folder").grid(row=12, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=self.save_folder, width=54).grid(row=12, column=1, sticky="we", **pad)
        ttk.Button(frm, text="Browse", command=self.choose_folder).grid(row=12, column=2, sticky="w", **pad)

        btn_row = ttk.Frame(frm)
        btn_row.grid(row=13, column=0, columnspan=3, sticky="w", padx=10, pady=20)
        ttk.Button(btn_row, text="Generate Claim PDF", command=self.generate_pdf).pack(side="left", padx=(0, 10))
        ttk.Button(btn_row, text="Clear Form", command=self.clear_form).pack(side="left")

        frm.columnconfigure(1, weight=1)

    def _bind_events(self):
        self.code_box.bind("<<ComboboxSelected>>", lambda event: self.load_product())
        self.code_box.bind("<Return>", lambda event: self.load_product())
        self.code_box.bind("<KeyRelease>", self.filter_products)
        self.damaged_bottles.trace_add("write", self.recalculate)

    def filter_products(self, event=None):
        typed = self.code_box.get().strip().upper()
        options = self.master.search_list()

        if not typed:
            self.code_box["values"] = options
            return

        filtered = [item for item in options if typed in item.upper()]
        self.code_box["values"] = filtered if filtered else options

    def choose_folder(self):
        chosen = filedialog.askdirectory(initialdir=self.save_folder.get() or os.path.expanduser("~"))
        if chosen:
            self.save_folder.set(chosen)

    def load_product(self):
        search_text = self.code_box.get().strip()
        code = self.master.find_code(search_text)
        product = self.master.get(code) if code else None

        if product is None:
            messagebox.showerror("Product Not Found", f"Product '{search_text}' was not found in {PRODUCT_FILE}.")
            return

        bottles = int(product["bottles_per_case"])
        case_price = decimal_two(product["wholesale_case_price"])
        bottle_price = decimal_two(case_price / Decimal(str(bottles)))

        self.product_code.set(code)
        self.code_box.set(f"{code} - {product['description']}")
        self.description.set(str(product["description"]))
        self.bottles_per_case.set(str(bottles))
        self.wholesale_case_price.set(money(case_price))
        self.bottle_price.set(money(bottle_price))

        current_text = self.details_box.get("1.0", END).strip()
        if current_text == "Enter shipment damage or missing item details here." or not current_text:
            self.details_box.delete("1.0", END)
            self.details_box.insert(
                "1.0",
                f"Product {code} - {product['description']} reported as damaged or missing in transit."
            )

        self.recalculate()

    def recalculate(self, *args):
        try:
            bottles_per_case = Decimal(self.bottles_per_case.get())
            bottle_price = Decimal(self.bottle_price.get().replace("$", "").replace(",", ""))
            damaged = Decimal(self.damaged_bottles.get() or "0")

            partial_cases = (damaged / bottles_per_case).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            claim_amount = (damaged * bottle_price).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

            self.partial_case_quantity.set(str(partial_cases))
            self.claim_amount.set(money(claim_amount))
        except Exception:
            self.partial_case_quantity.set("")
            self.claim_amount.set("")

    def clear_form(self):
        self.product_code.set("")
        self.description.set("")
        self.bottles_per_case.set("")
        self.wholesale_case_price.set("")
        self.bottle_price.set("")
        self.damaged_bottles.set("")
        self.partial_case_quantity.set("")
        self.claim_amount.set("")
        self.claim_date.set(datetime.today().strftime("%m/%d/%Y"))
        self.details_box.delete("1.0", END)
        self.details_box.insert("1.0", "Enter shipment damage or missing item details here.")
        self.code_box["values"] = self.master.search_list()

    def generate_pdf(self):
        try:
            code = self.product_code.get().strip()
            desc = self.description.get().strip()

            if not code or not desc:
                messagebox.showerror("Missing Data", "Load a product before generating the PDF.")
                return

            damaged = Decimal(self.damaged_bottles.get() or "0")
            if damaged <= 0:
                messagebox.showerror("Missing Data", "Enter a damaged / missing bottle quantity greater than 0.")
                return

            output_dir = self.save_folder.get().strip() or OUTPUT_FOLDER
            os.makedirs(output_dir, exist_ok=True)

            filename = sanitize_filename(f"Zephyr Claim - {code} - {desc}.pdf")
            output_path = os.path.join(output_dir, filename)

            payload = {
                **DEFAULTS,
                "claim_date": self.claim_date.get().strip(),
                "product_code": code,
                "description": desc,
                "bottles_per_case": self.bottles_per_case.get().strip(),
                "wholesale_case_price": Decimal(self.wholesale_case_price.get().replace("$", "").replace(",", "")),
                "bottle_price": Decimal(self.bottle_price.get().replace("$", "").replace(",", "")),
                "damaged_bottles": self.damaged_bottles.get().strip(),
                "partial_case_quantity": self.partial_case_quantity.get().strip(),
                "claim_amount": Decimal(self.claim_amount.get().replace("$", "").replace(",", "")),
                "additional_details": self.details_box.get("1.0", END).strip(),
            }

            self.pdf_gen.build_pdf(payload, output_path)
            messagebox.showinfo("Success", f"Claim PDF created:\n\n{output_path}")

            try:
                os.startfile(output_path)
            except Exception:
                pass

        except Exception as e:
            messagebox.showerror("Error", str(e))


def main():
    try:
        product_path, signature_path, logo_path = locate_required_files()
        master = ProductMaster(product_path)
    except Exception as e:
        root = Tk()
        root.withdraw()
        messagebox.showerror("Startup Error", str(e))
        return

    root = Tk()
    style = ttk.Style()
    try:
        style.theme_use("clam")
    except Exception:
        pass

    app = ClaimApp(root, master, signature_path, logo_path)
    root.mainloop()


if __name__ == "__main__":
    main()
