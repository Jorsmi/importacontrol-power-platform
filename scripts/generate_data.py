"""
Genera los datos de prueba de ImportaControl en un Excel con 3 tablas:
Products (60), Customers (300) y Orders (3 000).

Uso:
    pip install openpyxl
    python scripts/generate_data.py

Salida: data/importacontrol-data.xlsx
Cada hoja tiene los datos con formato de TABLA de Excel, que es lo que
SharePoint y Power Automate necesitan para leerlos.
"""

import random
import unicodedata
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.worksheet.table import Table, TableStyleInfo

# Semilla fija: cada vez que ejecutes el script saldrán EXACTAMENTE los mismos datos.
# Así tus resultados son reproducibles (cualquiera que clone el repo obtiene lo mismo).
random.seed(42)

EXCHANGE_RATE = 3.75   # Tipo de cambio USD → PEN usado para calcular precios
MARGIN = 1.6           # Margen: se vende a 1.6 veces el costo en soles

OUTPUT = Path(__file__).resolve().parent.parent / "data" / "importacontrol-data.xlsx"


# ---------------------------------------------------------------------------
# 1. PRODUCTS
# ---------------------------------------------------------------------------
# (nombre, categoría, costo aproximado en USD)
CATALOG = [
    # Tecnología
    ("JBL Tune 510BT Headphones", "Technology", 25), ("JBL Flip 6 Speaker", "Technology", 90),
    ("JBL Go 4 Speaker", "Technology", 35), ("Apple AirPods 4", "Technology", 120),
    ("Apple AirPods Pro 2", "Technology", 190), ("Apple Watch SE", "Technology", 220),
    ("Apple 20W USB-C Charger", "Technology", 15), ("Samsung Galaxy Buds FE", "Technology", 60),
    ("Samsung 25W Charger", "Technology", 14), ("Xiaomi Redmi Buds 6", "Technology", 22),
    ("Xiaomi Smart Band 9", "Technology", 35), ("Xiaomi Power Bank 20000mAh", "Technology", 28),
    ("Anker 737 Power Bank", "Technology", 80), ("Anker USB-C Hub 7-in-1", "Technology", 35),
    ("Logitech MX Master 3S Mouse", "Technology", 85), ("Logitech M185 Mouse", "Technology", 12),
    ("Logitech K380 Keyboard", "Technology", 30), ("Kindle Paperwhite", "Technology", 140),
    ("Fire TV Stick 4K", "Technology", 40), ("Echo Dot 5th Gen", "Technology", 35),
    ("SanDisk 128GB microSD", "Technology", 13), ("SanDisk 1TB Portable SSD", "Technology", 85),
    ("Seagate 2TB External Drive", "Technology", 65), ("GoPro HERO12", "Technology", 300),
    ("Nintendo Switch Pro Controller", "Technology", 55), ("PlayStation DualSense Controller", "Technology", 60),
    ("Ring Light 10in", "Technology", 18), ("Tripod Phone Stand", "Technology", 15),
    ("USB-C Cable 2m (pack x3)", "Technology", 10), ("Smart Plug WiFi (pack x2)", "Technology", 20),
    # Ropa
    ("Nike Air Force 1", "Clothing", 95), ("Nike Dri-FIT T-Shirt", "Clothing", 25),
    ("Nike Club Fleece Hoodie", "Clothing", 50), ("Nike Brasilia Backpack", "Clothing", 35),
    ("Adidas Samba OG", "Clothing", 90), ("Adidas Ultraboost 1.0", "Clothing", 130),
    ("Adidas Essentials Joggers", "Clothing", 40), ("Adidas Trefoil Cap", "Clothing", 20),
    ("Puma Suede Classic", "Clothing", 60), ("Puma Essentials Tee", "Clothing", 20),
    ("Levi's 501 Original Jeans", "Clothing", 55), ("Levi's Trucker Jacket", "Clothing", 80),
    ("Levi's Logo T-Shirt", "Clothing", 22), ("Tommy Hilfiger Polo", "Clothing", 45),
    ("Tommy Hilfiger Cap", "Clothing", 25), ("Calvin Klein Boxer (pack x3)", "Clothing", 35),
    ("Calvin Klein Logo Hoodie", "Clothing", 60), ("Ralph Lauren Oxford Shirt", "Clothing", 70),
    ("Champion Reverse Weave Hoodie", "Clothing", 50), ("The North Face Nuptse Jacket", "Clothing", 250),
    ("The North Face Borealis Backpack", "Clothing", 90), ("Columbia Fleece Jacket", "Clothing", 55),
    ("Under Armour Tech Tee", "Clothing", 22), ("New Balance 530", "Clothing", 85),
    ("Converse Chuck Taylor All Star", "Clothing", 55), ("Vans Old Skool", "Clothing", 60),
    ("Crocs Classic Clog", "Clothing", 40), ("Carhartt Beanie", "Clothing", 18),
    ("Guess Logo Crossbody Bag", "Clothing", 65), ("Michael Kors Jet Set Wallet", "Clothing", 75),
]


def build_products():
    products = []
    counters = {"Technology": 0, "Clothing": 0}
    for name, category, base_cost in CATALOG:
        counters[category] += 1
        prefix = "TEC" if category == "Technology" else "CLO"
        cost = round(base_cost * random.uniform(0.9, 1.1), 2)           # costo con algo de variación
        price = round(cost * EXCHANGE_RATE * MARGIN / 5) * 5 - 0.10      # precio "comercial": 159.90, 249.90…
        min_stock = random.choice([3, 5, 5, 8, 10])
        # ~15 % de productos quedan con stock bajo, para probar la alerta de stock (Fase 5)
        stock = random.randint(0, min_stock - 1) if random.random() < 0.15 else random.randint(min_stock, 60)
        products.append({
            "Title": name,
            "SKU": f"{prefix}-{counters[category]:04d}",
            "Category": category,
            "UnitCostUSD": cost,
            "SalePricePEN": price,
            "Stock": stock,
            "MinStock": min_stock,
        })
    return products


# ---------------------------------------------------------------------------
# 2. CUSTOMERS
# ---------------------------------------------------------------------------
FIRST_NAMES = [
    "María", "José", "Luis", "Ana", "Carlos", "Rosa", "Jorge", "Lucía", "Miguel", "Carmen",
    "Diego", "Valeria", "Andrés", "Camila", "Fernando", "Daniela", "Ricardo", "Sofía", "Alonso", "Fiorella",
    "Renzo", "Andrea", "Piero", "Milagros", "Bruno", "Ximena", "Sebastián", "Gabriela", "Mateo", "Alejandra",
]
LAST_NAMES = [
    "García", "Rodríguez", "Flores", "Quispe", "Sánchez", "Torres", "Ramírez", "Castillo", "Mendoza", "Chávez",
    "Vásquez", "Rojas", "Díaz", "Gutiérrez", "Paredes", "Salazar", "Vargas", "Cruz", "Romero", "Huamán",
    "Morales", "Ortiz", "Cabrera", "Gallardo", "Palomino", "Reyes", "Silva", "Medina", "Aguilar", "Campos",
]
# (ciudad, peso): Trujillo pesa más porque es la base del negocio
CITIES = [("Trujillo", 45), ("Lima", 25), ("Chiclayo", 10), ("Piura", 8), ("Cajamarca", 6), ("Arequipa", 6)]


def strip_accents(text):
    """'María Huamán' -> 'maria huaman' (para armar correos válidos)."""
    return unicodedata.normalize("NFKD", text).encode("ascii", "ignore").decode().lower()


def build_customers(n=300):
    customers, used_emails = [], set()
    city_names, city_weights = zip(*CITIES)
    while len(customers) < n:
        first, last = random.choice(FIRST_NAMES), random.choice(LAST_NAMES)
        email = f"{strip_accents(first)}.{strip_accents(last)}@example.com"
        suffix = 2
        while email in used_emails:  # evita correos repetidos: maria.torres2@...
            email = f"{strip_accents(first)}.{strip_accents(last)}{suffix}@example.com"
            suffix += 1
        used_emails.add(email)
        customers.append({
            "Title": f"{first} {last}",
            "Email": email,
            "Phone": "9" + "".join(random.choices("0123456789", k=8)),
            "City": random.choices(city_names, weights=city_weights)[0],
        })
    return customers


# ---------------------------------------------------------------------------
# 3. ORDERS
# ---------------------------------------------------------------------------
START, END = date(2025, 1, 1), date(2026, 11, 30)
CHANNELS = [("WhatsApp", 50), ("Instagram", 35), ("Store", 15)]
# Meses con más ventas (diciembre, julio por gratificaciones, mayo por el Día de la Madre)
MONTH_WEIGHT = {1: 0.8, 2: 0.7, 3: 0.8, 4: 0.9, 5: 1.3, 6: 1.0, 7: 1.4, 8: 0.9, 9: 0.9, 10: 1.0, 11: 1.2, 12: 1.8}


def random_order_date():
    days = [START + timedelta(days=i) for i in range((END - START).days + 1)]
    weights = [MONTH_WEIGHT[d.month] for d in days]
    return random.choices(days, weights=weights)[0]


def status_for(order_date):
    """Pedidos antiguos casi siempre están entregados; los recientes siguen en proceso."""
    age = (END - order_date).days
    if age > 30:
        return random.choices(["Delivered", "Cancelled"], weights=[93, 7])[0]
    if age > 10:
        return random.choices(["Delivered", "Shipped", "Cancelled"], weights=[60, 32, 8])[0]
    return random.choices(["Pending", "Paid", "Shipped", "Cancelled"], weights=[35, 35, 22, 8])[0]


def build_orders(products, customers, n=3000):
    # Algunos clientes compran mucho más que otros (clientes frecuentes)
    customer_weights = [random.paretovariate(1.5) for _ in customers]
    channel_names, channel_weights = zip(*CHANNELS)
    dates = sorted(random_order_date() for _ in range(n))  # ordenados: ORD-00001 es el más antiguo

    orders = []
    for i, order_date in enumerate(dates, start=1):
        product = random.choice(products)
        customer = random.choices(customers, weights=customer_weights)[0]
        quantity = random.choices([1, 2, 3, 4], weights=[70, 20, 7, 3])[0]
        orders.append({
            "Title": f"ORD-{i:05d}",
            "CustomerEmail": customer["Email"],
            "SKU": product["SKU"],
            "Quantity": quantity,
            "UnitPrice": product["SalePricePEN"],
            "Total": round(product["SalePricePEN"] * quantity, 2),
            "OrderDate": order_date,
            "Status": status_for(order_date),
            "Channel": random.choices(channel_names, weights=channel_weights)[0],
        })
    return orders


# ---------------------------------------------------------------------------
# 4. EXCEL
# ---------------------------------------------------------------------------
def add_table_sheet(workbook, name, rows):
    """Crea una hoja con los datos y los convierte en una Tabla de Excel con nombre."""
    sheet = workbook.create_sheet(name)
    headers = list(rows[0].keys())
    sheet.append(headers)
    for row in rows:
        sheet.append([row[h] for h in headers])

    # Formato de fecha legible para la columna OrderDate
    if "OrderDate" in headers:
        col = headers.index("OrderDate") + 1
        for cell in sheet.iter_cols(min_col=col, max_col=col, min_row=2):
            for c in cell:
                c.number_format = "yyyy-mm-dd"

    last_col = sheet.cell(row=1, column=len(headers)).column_letter
    table = Table(displayName=name, ref=f"A1:{last_col}{len(rows) + 1}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    sheet.add_table(table)

    for i, header in enumerate(headers, start=1):  # ancho de columnas
        sheet.column_dimensions[sheet.cell(row=1, column=i).column_letter].width = max(14, len(header) + 4)
    sheet.freeze_panes = "A2"


def main():
    products = build_products()
    customers = build_customers()
    orders = build_orders(products, customers)

    workbook = Workbook()
    workbook.remove(workbook.active)  # quita la hoja vacía por defecto
    add_table_sheet(workbook, "Products", products)
    add_table_sheet(workbook, "Customers", customers)
    add_table_sheet(workbook, "Orders", orders)

    OUTPUT.parent.mkdir(exist_ok=True)
    workbook.save(OUTPUT)

    print(f"Archivo creado: {OUTPUT}")
    print(f"  Products : {len(products):>5} filas")
    print(f"  Customers: {len(customers):>5} filas")
    print(f"  Orders   : {len(orders):>5} filas")


if __name__ == "__main__":
    main()
